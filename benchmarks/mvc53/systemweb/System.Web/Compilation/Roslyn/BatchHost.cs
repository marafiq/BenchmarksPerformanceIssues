using System;
using System.CodeDom.Compiler;
using System.IO;
using System.Reflection;
using System.Web.Hosting;

[assembly: System.Web.PreApplicationStartMethod(typeof(BatchHost.Startup), "Start")]

namespace BatchHost {
    public static class Startup {
        public static void Start() {
            if (Environment.GetEnvironmentVariable("MVC53_GROUP") == "1")
                HostingEnvironment.RegisterVirtualPathProvider(new MapPathBasedVirtualPathProvider());
        }
    }

    public sealed class Provider : Microsoft.CSharp.CSharpCodeProvider {
        private delegate CompilerResults Compile(CompilerParameters options, string[] files);
        private static readonly Lazy<Compile> Engine = new Lazy<Compile>(() => {
            string path = Environment.GetEnvironmentVariable("MVC53_ENGINE");
            if (String.IsNullOrEmpty(path) || !Path.IsPathRooted(path))
                throw new InvalidOperationException("Missing build-only Roslyn engine");
            AppDomain.CurrentDomain.AssemblyResolve += (sender, args) => {
                var requested = new AssemblyName(args.Name);
                switch (requested.Name) {
                    case "System.Runtime.CompilerServices.Unsafe":
                    case "System.Collections.Immutable":
                    case "System.Reflection.Metadata":
                    case "System.Memory":
                    case "System.Buffers":
                    case "System.Numerics.Vectors":
                    case "System.Threading.Tasks.Extensions":
                        var file = Path.Combine(Path.GetDirectoryName(path), requested.Name + ".dll");
                        if (!File.Exists(file)) return null;
                        var candidate = AssemblyName.GetAssemblyName(file);
                        if (candidate.Version < requested.Version ||
                            !String.Equals(BitConverter.ToString(candidate.GetPublicKeyToken()),
                                BitConverter.ToString(requested.GetPublicKeyToken()), StringComparison.Ordinal))
                            return null;
                        return Assembly.LoadFrom(file);
                    default: return null;
                }
            };
            var method = Assembly.LoadFrom(path).GetType("BatchCompiler.Worker", true).GetMethod("Run");
            return (Compile)Delegate.CreateDelegate(typeof(Compile), method);
        });

        public override CompilerResults CompileAssemblyFromFile(CompilerParameters options, params string[] files) {
            return Engine.Value(options, files);
        }
    }
}
