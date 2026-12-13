using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace System.Web.Compilation {
    partial class Precompiler {
        private sealed class Job {
            internal string Input;
            internal string Output;
            internal long Bytes;
            internal List<string> Views = new List<string>();
        }
        private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;

        private static void Require(bool condition, string reason) {
            if (!condition) throw new InvalidOperationException(reason);
        }

        private static IEnumerable<string> Files(string directory) {
            foreach (string path in Directory.EnumerateFileSystemEntries(directory)) {
                FileAttributes attributes = File.GetAttributes(path);
                Require((attributes & FileAttributes.ReparsePoint) == 0, "Linked paths require a serial build.");
                if ((attributes & FileAttributes.Directory) == 0)
                    yield return path;
                else
                    foreach (string child in Files(path)) yield return child;
            }
        }

        private static void Copy(string src, string dest, string relative) {
            string target = Path.Combine(dest, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(target));
            File.Copy(Path.Combine(src, relative), target, false);
        }

        private static string ViewScope(string file) {
            string dir = Path.GetDirectoryName(file);
            while (!String.IsNullOrEmpty(dir)) {
                if (Names.Equals(Path.GetFileName(dir), "Views")) return dir;
                dir = Path.GetDirectoryName(dir);
            }
            return null;
        }

        private static void PrepareWorker(string root) {
            var file = Path.Combine(root, "Web.config");
            var config = XDocument.Load(file, LoadOptions.PreserveWhitespace);
            var compilation = config.Root.Element("system.web").Element("compilation");
            Require(compilation != null && compilation.Attribute("configSource") == null &&
                config.Root.Element("system.codedom") == null && !config.Root.Elements("location").Any(),
                "Expected an inline compilation section with the default compiler and no location overrides.");
            compilation.SetAttributeValue("maxBatchSize", 1000);
            compilation.SetAttributeValue("maxBatchGeneratedFileSize", 16384);
            config.Save(file, SaveOptions.DisableFormatting);
            string bin = Path.Combine(root, "bin");
            Directory.CreateDirectory(bin);
            File.Copy(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "MvcScope.dll"),
                Path.Combine(bin, "MvcScope.dll"), false);
        }

        private static int ParallelBuild() {
            Require(_precompilationFlags == PrecompilationFlags.Clean && _targetPhysicalDir != null &&
                _sourcePhysicalDir != null && _sourceVirtualDir == "/" && _keyFile == null &&
                _keyContainer == null && _excludedVirtualPaths.Count == 0,
                "Parallel mode accepts only -c -v / -p <staged-site> <fresh-output>.");
            string source = _sourcePhysicalDir.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            string output = _targetPhysicalDir.TrimEnd(Path.DirectorySeparatorChar);
            Require(!File.Exists(output) && !Directory.Exists(output) && !output.StartsWith(source, StringComparison.OrdinalIgnoreCase),
                "Use a new destination outside the source.");
            string[] special = { "App_Code", "App_GlobalResources", "App_WebReferences", "App_Themes" };
            Require(!special.Any(x => Directory.Exists(Path.Combine(source, x))) &&
                !File.Exists(Path.Combine(source,"PrecompiledApp.config")), "Expected a compiled MVC application with ordinary Razor content.");
            string[] paths = Files(source).Select(f => f.Substring(source.Length)).ToArray();
            string[] mixed = { ".aspx", ".ascx", ".ashx", ".asmx", ".master", ".vbhtml", ".resx", ".compiled", ".svc" };
            Require(!paths.Any(f => mixed.Contains(Path.GetExtension(f), Names)), "Mixed build providers require a serial build.");
            var pathSet = new HashSet<string>(paths, Names);
            foreach (var file in paths) {
                string scope = ViewScope(file);
                if (Names.Equals(Path.GetExtension(file), ".cshtml")) {
                    Require(scope != null && pathSet.Contains(Path.Combine(scope,"Web.config")),
                        "Missing Views/Web.config for " + file);
                }
                else if (scope != null) {
                    Require(Names.Equals(file, Path.Combine(scope,"Web.config")),
                        "Unsupported file or configuration boundary " + file);
                }
            }
            var folders = paths.Where(f => Names.Equals(Path.GetExtension(f), ".cshtml"))
                .GroupBy(f => ViewScope(f), Names)
                .Select(g => new { Path = g.Key, Files = g.ToArray(), Size = g.Sum(f => new FileInfo(System.IO.Path.Combine(source,f)).Length) })
                .OrderByDescending(g => g.Size).ThenBy(g => g.Path, Names).ToArray();
            Require(folders.Length > 0, "No Razor views found.");
            string temp = Path.Combine(Path.GetDirectoryName(output), "m" + Guid.NewGuid().ToString("N").Substring(0,12));
            Directory.CreateDirectory(temp);
            try {
                int n = Math.Min(_jobs, folders.Length);
                Job[] jobs = Enumerable.Range(0,n).Select(i => new Job {
                    Input=Path.Combine(temp, "i" + i), Output=Path.Combine(temp,"o" + i)
                }).ToArray();
                foreach (var folder in folders) {
                    Job job = jobs.OrderBy(j => j.Bytes).ThenBy(j => j.Views.Count).First();
                    job.Views.AddRange(folder.Files);
                    job.Bytes += folder.Size;
                }
                Parallel.For(0,n,new ParallelOptions { MaxDegreeOfParallelism=n }, i => {
                    var j = jobs[i];
                    foreach (string f in paths) {
                        if (Names.Equals(Path.GetExtension(f),".cshtml")) continue;
                        if (i == 0 || f.StartsWith(@"bin\",StringComparison.OrdinalIgnoreCase) ||
                            Names.Equals(Path.GetFileName(f),"Web.config") || Names.Equals(f,"Global.asax"))
                            Copy(source,j.Input,f);
                    }
                    foreach (string view in j.Views) Copy(source,j.Input,view);
                    PrepareWorker(j.Input);
                    var sw = Stopwatch.StartNew();
                    var launch = new ProcessStartInfo {
                        FileName = Assembly.GetExecutingAssembly().Location,
                        Arguments = "-nologo -c -v / -p \"" + j.Input + "\" \"" + j.Output + "\"",
                        UseShellExecute = false,
                        RedirectStandardOutput = true,
                        CreateNoWindow = true
                    };
                    using (var worker = Process.Start(launch)) {
                        string message = worker.StandardOutput.ReadToEnd();
                        worker.WaitForExit();
                        if (message.Length != 0) Console.WriteLine(message);
                        Require(worker.ExitCode == 0, "Failed compilation in worker " + i);
                    }
                    Console.WriteLine("Worker {0} compiled {1} views in {2} ms", i,j.Views.Count,sw.ElapsedMilliseconds);
                });
                string result = jobs[0].Output;
                foreach (var job in jobs) {
                    Require((string)XElement.Load(Path.Combine(job.Output,"PrecompiledApp.config")).Attribute("updatable")=="false",
                        "Expected non-updatable output.");
                    var expected = new HashSet<string>(job.Views.Select(f => "/" + f.Replace(Path.DirectorySeparatorChar,'/')),Names);
                    var names = new HashSet<string>(Names);
                    string bin = Path.Combine(job.Output,"bin");
                    foreach (string file in Directory.GetFiles(bin,"*.compiled")) {
                        XElement rule = XElement.Load(file);
                        string path = (string)rule.Attribute("virtualPath") ?? "";
                        if (!path.EndsWith(".cshtml",StringComparison.OrdinalIgnoreCase)) continue;
                        Require(expected.Remove(path), "Duplicate or unexpected view " + path);
                        string assembly = (string)rule.Attribute("assembly");
                        Require(!String.IsNullOrEmpty(assembly) && assembly.StartsWith("App_Web_",StringComparison.OrdinalIgnoreCase)
                            && Path.GetFileName(assembly)==assembly && !String.IsNullOrEmpty((string)rule.Attribute("type")),
                            "Invalid mapping " + path);
                        names.Add(assembly + ".dll");
                        if (job.Output != result) File.Move(file,Path.Combine(result,"bin",Path.GetFileName(file)));
                    }
                    Require(expected.Count==0,"Missing compiled views.");
                    Require(names.SetEquals(Directory.GetFiles(bin,"App_Web_*.dll").Select(f => Path.GetFileName(f))),
                        "Missing or unreferenced view DLL.");
                    if (job.Output == result) continue;
                    foreach (string name in names)
                        File.Move(Path.Combine(bin,name),Path.Combine(result,"bin",name));
                    foreach (string view in job.Views)
                        if (File.Exists(Path.Combine(job.Output,view))) Copy(job.Output,result,view);
                }
                File.Copy(Path.Combine(source,"Web.config"), Path.Combine(result,"Web.config"), true);
                File.Delete(Path.Combine(result,"bin","MvcScope.dll"));
                Directory.Move(result,output);
                return 0;
            }
            finally {
                Directory.Delete(temp,true);
            }
        }
    }
}
