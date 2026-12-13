# Four-worker clean MVC build

This experiment compares the previously measured parallel x64 compiler (A) with a parallel x64 compiler that groups Razor views within each Views configuration (C). It uses the installed .NET Framework C# compiler for both. Both run under the same verification program. The MVC application source and every view are regenerated from the same fixture as the earlier serial tests.

On Windows with Visual Studio 2022 MSBuild, the .NET Framework 4.8 targeting pack, Python 3.12 and NuGet access, run the following command from this folder.

```powershell
py -3.12 benchmark.py
```

The default is one pair, C first. The command prints the fresh temporary folder containing reports, JSON timing records, ZIPs, extracted copies and per-route response hashes. The --quick option reduces the fixture to 80 routes. Use preflight.py for a separate local check of the fixture inventory and mapping validation with artificial data. Only benchmark.py runs real builds and System.Web.

## Measurement

C schedules 66 complete Views trees across four clean worker processes. Their System.Web virtual directory provider exposes original virtual files together for compilation. The provider is installed in temporary worker inputs only. The original Web.config is restored and the provider is removed before publishing the output. A schedules the original 640 directories across four workers. Each worker also compiles Global.asax. The final layout of the generated view assemblies differs.

Each timer includes staging a fresh input with local dependencies, an MSBuild Release rebuild without the compiler server, x64 non-updatable precompilation, collection of generated files, compression and SHA-256 hashing. The verified total adds extraction, checking each mapping, checking the deployed configuration and dependencies, resolving all types in System.Web, rendering all routes, validating the output and hashing it. The tools, fixture and package downloads are prepared before the timers. Fault injection and cross-build comparisons are outside the timers.

The same validator runs the first request once, then allows up to four concurrent requests for the remaining routes. Each route retains its original model ID, URL, status, MIME type, HTML checks and output position. The full response digest must match the previous serial benchmark. Timings from older serial validators are not direct comparisons. The test also compares static output files, staged inputs, complete CLR type maps and exact assembly membership under each grouping rule. A missing mapping, invalid typed member and unsupported nested Web.config must be detected.

## Build the experimental tools

From Developer PowerShell run the following command with a new directory.

```powershell
py -3.12 build.py .\tools
```

The scoped tool is tools\scopes\bin\Release\MvcCleanCompiler.exe. Keep MvcScope.dll next to it. Use the following command on an isolated staging copy of the fixture with a fresh destination.

```powershell
.\tools\scopes\bin\Release\MvcCleanCompiler.exe -nologo -jobs 4 -c -v / -p C:\stage\web C:\stage\compiled
```

This is a benchmark-only build. It assumes a compiled MVC app with independent Razor views, an inline compilation section, default C# provider and no extra configuration boundaries under Views. It rejects mixed providers and nested Web.config files in that tree. It does not certify custom hosting, arbitrary providers, initialization side effects, assembly identity dependencies, signing, post-processing or production deployment. Only the synthetic application is tested.
