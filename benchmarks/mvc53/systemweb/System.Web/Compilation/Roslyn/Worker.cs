using System;
using System.CodeDom.Compiler;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Text;

namespace BatchCompiler {
    public static class Worker {
        private static readonly ConcurrentDictionary<string, PortableExecutableReference> Cache =
            new ConcurrentDictionary<string, PortableExecutableReference>(StringComparer.OrdinalIgnoreCase);

        private static string Resolve(string path) {
            if (Path.IsPathRooted(path)) return Path.GetFullPath(path);
            return Assembly.Load(new AssemblyName(Path.GetFileNameWithoutExtension(path))).Location;
        }

        public static CompilerResults Run(CompilerParameters p, string[] files) {
            var watch = Stopwatch.StartNew();
            if (p.GenerateExecutable || p.GenerateInMemory || p.IncludeDebugInformation ||
                p.EmbeddedResources.Count != 0 || p.LinkedResources.Count != 0 ||
                !String.IsNullOrEmpty(p.Win32Resource) || !String.IsNullOrWhiteSpace(p.CompilerOptions))
                throw new NotSupportedException("Unsupported compiler settings for release views " + p.CompilerOptions);

            var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            paths.Add(String.IsNullOrEmpty(p.CoreAssemblyFileName) ? typeof(object).Assembly.Location : Resolve(p.CoreAssemblyFileName));
            foreach (string reference in p.ReferencedAssemblies) {
                if (!String.Equals(Path.GetFileName(reference), "BatchHost.dll", StringComparison.OrdinalIgnoreCase))
                    paths.Add(Resolve(reference));
            }
            var references = paths.Select(path => Cache.GetOrAdd(path, value => MetadataReference.CreateFromFile(value))).ToArray();
            var parseOptions = CSharpParseOptions.Default.WithLanguageVersion(LanguageVersion.CSharp5);
            var trees = new SyntaxTree[files.Length];
            System.Threading.Tasks.Parallel.For(0, files.Length, i => {
                var text = SourceText.From(File.ReadAllText(files[i]), Encoding.UTF8);
                trees[i] = CSharpSyntaxTree.ParseText(text, parseOptions, files[i]);
            });
            var options = new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary,
                optimizationLevel: OptimizationLevel.Release,
                assemblyIdentityComparer: DesktopAssemblyIdentityComparer.Default,
                generalDiagnosticOption: p.TreatWarningsAsErrors ? ReportDiagnostic.Error : ReportDiagnostic.Default,
                warningLevel: p.WarningLevel < 0 ? 4 : p.WarningLevel,
                concurrentBuild: true, deterministic: true);
            var name = Path.GetFileNameWithoutExtension(p.OutputAssembly);
            var compilation = CSharpCompilation.Create(name, trees, references, options);
            var r = new CompilerResults(p.TempFiles);
            Microsoft.CodeAnalysis.Emit.EmitResult emitted;
            using (var stream = new FileStream(p.OutputAssembly, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                emitted = compilation.Emit(stream);
            foreach (var d in emitted.Diagnostics) {
                if (d.Severity != DiagnosticSeverity.Error && d.Severity != DiagnosticSeverity.Warning) continue;
                var span = d.Location.GetMappedLineSpan();
                r.Errors.Add(new CompilerError(span.Path ?? "", span.StartLinePosition.Line + 1,
                    span.StartLinePosition.Character + 1, d.Id, d.GetMessage()) { IsWarning = d.Severity == DiagnosticSeverity.Warning });
                r.Output.Add(d.ToString());
            }
            if (emitted.Success) r.PathToAssembly = p.OutputAssembly;
            else {
                File.Delete(p.OutputAssembly);
                r.NativeCompilerReturnValue = 1;
            }
            File.AppendAllText(Environment.GetEnvironmentVariable("MVC53_METRICS"),
                String.Join(",", name, files.Length, watch.ElapsedTicks, Stopwatch.Frequency, Cache.Count, emitted.Success) + Environment.NewLine);
            return r;
        }
    }
}
