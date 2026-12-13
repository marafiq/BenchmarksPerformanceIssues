# Clean MVC 5.3 precompilation

This source fork adds an opt-in `-jobs` option to Microsoft's `aspnet_compiler` front end. It targets x64 .NET Framework 4.8. The installed System.Web, MVC, Razor, runtime view engine and C# compiler stay in place. No prior build output is reused.

## Results

**The 100× goal was missed.** With all checks, the fork reduced mean elapsed time from 308.99 to 226.40 seconds (1.36×). The 100× budget was 3.09 seconds. The unchanged validation work alone averaged 144.88 seconds after packaging. A compiler-only change cannot meet that budget with this validator and hardware.

Each row uses a fresh Windows runner with four logical CPUs. Both methods ran on the same machine within a row, using opposite execution orders across rows. A is the control and B is the source fork. All measurements are seconds. Ratios use the mean times. Two pairs are too few to establish repeatability.

### Against the installed x64 compiler

|Run order|A to ZIP|Fork to ZIP|A verified|Fork verified|
|---|---:|---:|---:|---:|
|[BA](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49068223230/job/150935455909)|186.72|101.08|345.77|266.11|
|[AB](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49068223230/job/150935456213)|152.67|61.97|272.21|186.69|
|Mean|169.70|81.52|308.99|226.40|

The precompile stage including partitioning and collecting output went from 160.06 to 71.74 seconds. The build through ZIP improved by 2.08×. All 10,573 compiled views and 5,200 responses matched. The benchmark retained all 640 view DLLs. Every verified run matched the original response digest.

### Against the previous parallel build

This [separate comparison](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49068706549) uses the earlier four-process Python driver as A. It splits 13 groups round-robin. B schedules complete view directories by estimated source size. The same fixture, ZIP, verification and negative controls run in both orders.

|Run order|A to ZIP|Fork to ZIP|A verified|Fork verified|
|---|---:|---:|---:|---:|
|[AB](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49068706549/job/150936990159)|109.13|94.24|280.67|260.90|
|[BA](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49068706549/job/150936990277)|77.25|84.02|202.83|215.48|
|Mean|93.19|89.13|241.75|238.19|

The fork saved an average of 3.56 seconds (1.5%) on the verified build. It won one pair and lost the other. That result does not justify maintaining the fork for speed. The comparison with one compiler includes the earlier benefit of parallelism. Use this second table to assess the additional change.

The [full data](results.json) includes both pairs, per-worker times, ZIP digests and the profile. The [standalone check](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49068449005) also ran from a path containing spaces and verified that incompatible switches failed without a published result.

## Reproduce

With Windows, Visual Studio 2022 MSBuild, the .NET Framework 4.8 targeting pack, Python 3.11 or later and access to NuGet, run the following from `benchmarks/mvc53` in this branch.

```powershell
py -3.12 benchmark_fork.py
```

The script builds the compiler from the adjacent source directory. It runs A then B and B then A. Use `--quick` to check the harness on 80 routes. Use `--keep` to retain the synthetic sites, generated DLLs and ZIP files. The full benchmark creates a new results directory containing `results.md` and both pairs of JSON measurements.

For a compiler-only build in a Visual Studio Developer PowerShell session, use the following command.

```powershell
MSBuild.exe .\aspnet_compiler\Release.csproj /t:Rebuild /p:Configuration=Release
```

For an isolated MVC staging experiment, use a trusted staged web application with its application DLLs already built, its configuration in place, and a fresh output path outside the source.

```powershell
.\aspnet_compiler\bin\Release\MvcCleanCompiler.exe -nologo -jobs 4 -c -v / -p C:\ci\stage C:\ci\trial01
```

The default is one worker. With multiple workers the fork orders view directories by source size and assigns each complete directory to the worker with the least assigned source data. Each worker receives the binaries, Web.config files, Global.asax and its assigned Razor directories. Other static content goes to the first worker. Every worker runs the Microsoft precompilation path in an isolated process. The coordinator verifies the expected path set, mapped types and assembly files, rejects collisions, and moves the combined site into place only after all workers succeed.

## What the profile measured

A [separate instrumented run](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49067678516/job/150933742385) timed the default C# provider through a delegating subclass and listened to Razor compilation events. It is excluded from the build comparison.

|Stage|Elapsed seconds|
|---|---:|
|641 calls to CompileAssemblyFromFile, including compilation and process overhead|107.02|
|10,573 Razor generation intervals|26.22|
|11,215 CodeDOM source emission calls|3.46|
|Unattributed remainder|35.18|
|Total native precompilation|171.88|

The 107.02 seconds include the compiler's work. The profile does not isolate process startup. The fork overlaps independent directory batches and retains the 640 view assemblies. It does not remove 640 calls or change the generated C# language.

## Source and design

The upstream revision is [Microsoft Reference Source ec9fa9a](https://github.com/microsoft/referencesource/tree/ec9fa9ae770d522a5b5f0607898044b7478574a3/aspnet_compiler). The imported source retains the [Microsoft MIT license](aspnet_compiler/LICENSE.txt). The [patch](0001-clean-mvc53.patch) also applies directly at the root of the upstream checkout. The standalone Release project replaces internal build-system imports. The executable has a distinct name.

- [Precompiler.Main](https://github.com/microsoft/referencesource/blob/ec9fa9ae770d522a5b5f0607898044b7478574a3/aspnet_compiler/aspnet_compiler.cs#L65-L80) passes the application and the compilation parameters to ClientBuildManager.
- [BuildManager](https://github.com/microsoft/referencesource/blob/ec9fa9ae770d522a5b5f0607898044b7478574a3/System.Web/Compilation/BuildManager.cs#L2818-L2863) recursively visits each directory before compiling the parent.
- [WebDirectoryBatchCompiler](https://github.com/microsoft/referencesource/blob/ec9fa9ae770d522a5b5f0607898044b7478574a3/System.Web/Compilation/BuildProvidersCompiler.cs#L258-L350) enumerates one directory at a time. Its [parallelism](https://github.com/microsoft/referencesource/blob/ec9fa9ae770d522a5b5f0607898044b7478574a3/System.Web/Compilation/BuildProvidersCompiler.cs#L751-L780) is limited by the number of assembly builders in the current batch.
- [AssemblyBuilder](https://github.com/microsoft/referencesource/blob/ec9fa9ae770d522a5b5f0607898044b7478574a3/System.Web/Compilation/AssemblyBuilder.cs#L970-L984) invokes the CodeDOM provider. [Microsoft's C# provider](https://github.com/microsoft/referencesource/blob/ec9fa9ae770d522a5b5f0607898044b7478574a3/System/compmod/microsoft/csharp/csharpcodeprovider.cs#L3622-L3642) waits for the compiler process to finish.

## Correctness and scope

The synthetic site has 13 groups, 52 Areas, 520 controllers, 5,200 distinct routes and 10,573 Razor files. It uses nested layouts and sections, strongly typed models, partials, editor and display templates, AJAX forms, HTML encoding and conditional output. It targets .NET Framework 4.8 on a Windows Server 2022 runner with runtime release 533509 (.NET Framework 4.8.1).

The clock includes staging from local dependencies, a fresh Release MSBuild compilation with shared compilation disabled, clean view precompilation, any worker staging and assembly collection, compressed ZIP creation and SHA-256. The verified time also includes extraction, metadata and configuration checks, all System.Web type resolutions and every rendered route. An external test host is added to the extracted validation copy only. The initial downloads, benchmark generation, tool build and failure-injection tests are outside both timings. No post-build merge, signing, deployment or production database is involved.

Both builds must have identical staged inputs, view paths and type names, equal view assembly counts, and matching status, content type and HTML for every route. Both must reproduce the [original benchmark](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49066367738) response digest. A missing mapping must break lookup. A bad model member must break both compilers. Binary identity is not required.

[An initial concurrent AppDomain attempt](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49067983938) failed while creating ASP.NET hosts. The version tested above isolates each compiler in a separate process.

The multi-worker mode is experimental. Keep it out of live deployments. It assumes ordinary MVC Razor views under a root virtual application with no build-time dependency on view source in another directory. It rejects several unsupported input types and switches. It cannot detect every custom build provider, external configuration dependency, startup side effect or file read. Use the normal serial build for these cases, custom virtual paths, signing, fixed names or updateable output. Pre-application startup can execute once per worker. The tests establish behavior on the fixture only.

