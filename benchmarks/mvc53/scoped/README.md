# Four-worker clean MVC build

This experiment compares the previously measured parallel x64 compiler (A) with a parallel x64 compiler that groups Razor views within each Views configuration (C). It uses the installed .NET Framework C# compiler for both. Both run under the same verification program. The MVC application source and every view are regenerated from the same fixture as the earlier serial tests.

On Windows with Visual Studio 2022 MSBuild, the .NET Framework 4.8 targeting pack, Python 3.12 and NuGet access, run the following command from this folder.

```powershell
py -3.12 benchmark.py
```

The default is one pair, C first. The command prints the fresh temporary folder containing reports, JSON timing records, ZIPs, extracted copies and per-route response hashes. The --quick option reduces the fixture to 80 routes. Use preflight.py for a separate local check of the fixture inventory and mapping validation with artificial data. Only benchmark.py runs real builds and System.Web.

## Sharing repeated writes during a clean build

Run `py -3.12 benchmark.py --shared` for the single-assembly experiment. Both sides compile the same 66 groups, invoke the same SDK merger and verify the same 10,573 paths and 5,200 HTTP responses. A is the previous scoped compiler. C adds shared write methods and overlaps preparation of the additional mapping files with the SDK process. The comparison includes both changes. The workflow runs C first and reports the SDK process separately from the complete merge and the full elapsed times.

In C, the temporary provider listens to Razor 3.3 code generation. After Razor parses each file, the pass considers a trailing sequence of at least 32 simple output calls on strongly typed MVC pages. It keys sharing on the complete sequence, base type and imports within the current System.Web AssemblyBuilder. A static method on a view accepts the invoking page. Each invocation still reads the current model and uses MVC Write and WriteLiteral in the original order. The pass leaves unsupported statements in place. No template input, compiled code or rendered output is reused across builds.

C keeps the XML parsed during the pre-merge checks for this build only. While the SDK links the DLLs, a separate staging directory receives additional mappings. The adapter verifies the returned SDK names, paths and types before combining the files. If an assembly name includes a qualifier, the adapter discards the speculative directory and regenerates those mappings with the returned identity. Both branches count toward elapsed time. The local structural tests exercise each path.

The test counts the emitted helpers, checks grouping equivalence and requires both compilers to reject an invalid model member inside a long run of writes. This is an experiment for a repetitive synthetic corpus. Its recognizer handles a limited subset of generated C# and cannot prove lexical bindings for arbitrary Razor. Shared code can change diagnostic locations and stack traces. Custom hosts, extensions, dynamic model behavior and application-specific side effects require independent coverage before deployment. A passing run compares observed output on this fixture only.

## Single merged assembly

Run `py -3.12 benchmark.py --merge` from this folder for the full paired benchmark including the SDK merge. The separate merged workflow uses this mode. Both builds call `aspnet_merge.exe <site> -o BenchmarkViews -nologo`. The final generated assembly is BenchmarkViews.dll. The input application assembly and MVC dependencies must retain their original bytes.

The SDK rejects duplicate assembly inputs when an assembly appears under multiple view directories. Both builds save the original bin directory, copy every assembly and give the SDK one .compiled entry per view DLL plus Global.asax. The SDK performs the actual IL merge. The adapter reads each merged entry back, checks its type and path, and applies the returned assembly reference to that DLL's remaining original entries. It checks the complete set of mapping filenames. These operations count toward merge time. SDK process time is recorded separately in the log. The original `--merge` mode uses this sequential adapter for both builds.

Before packaging, the timer includes the original view DLL and mapping checks, the SDK merge and the creation and hashing of a ZIP. After extraction, the checks require exactly one additional DLL and validate every merged mapping against its pre-merge CLR type. Both copies must resolve all views and Global.asax from BenchmarkViews.dll and reproduce the original response digest. Both must fail a fresh lookup after removal of a partial mapping. The cross-build comparison and intentional faults run after both timers.

The tool selector prefers an x64 SDK executable. For a 32-bit SDK binary without the large-address flag, setup uses Visual Studio EDITBIN /LARGEADDRESSAWARE on a temporary copy. This requires the Visual Studio C++ tools. The SDK installation stays unchanged. The job records the installed and selected hashes, runtime process bitness and peak working set. The same selected binary must serve both builds. The tool stays outside both deployed ZIPs. No signing or deployment is part of this test.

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
