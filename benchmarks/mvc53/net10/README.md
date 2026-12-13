# Independent MVC 5.3 page compilation

This benchmark builds a non-updatable .NET Framework 4.8 application with System.Web, MVC 5.3 and Web Pages 3.3. The compiler runs on .NET 10. The supported inputs are the synthetic application's conventions below. This is experimental software.

**The former 3.242-second implementation failed a caller identity test and rejected ordinary CSS. Its timing does not apply to this implementation.** [Measurements and scope](RESULTS.md)

## Compiler behavior

The compiler reads each view with System.Web.Razor 3.3, uses the MVC model directive parser and emits the complete CodeDOM for that page, including Razor's source mappings. It passes the full physical input filename to Razor. Each CLR type declares its own Execute method. There is no shared rendering base class, replacement of strings from another page, or IL generation from a representative page. The build rejects missing page types or missing declared public virtual Execute methods before publishing.

The driver starts Razor processing alongside a clean Release MSBuild rebuild. It rejects a source bin directory in split-input mode and waits for the new application assemblies. One Roslyn compilation emits the view types and inherited Global.asax in BenchmarkViews.dll. One ZIP writer compresses the mappings, marker pages, static assets and input binaries during compilation. The compiler adds the final assembly and closes the temporary package before renaming it. No previous application or view output is reused.

## Run the paired Windows benchmark

Use a Windows x64 computer with Visual Studio 2022 MSBuild, the Framework 4.8 targeting pack and SDK, x64 C++ build tools for the SDK merge control, Python 3.12, a .NET 10 SDK and access to NuGet. From benchmarks/mvc53/scoped run

    py -3.12 benchmark.py --net10

The default application has 52 areas, 5,200 registered routes and 10,573 Razor files. Add --quick to exercise 80 routes. A is the previous four-worker compiler using shared writes and the SDK IL merger. C is the independent-page compiler. Both build one generated assembly. The installed x64 aspnet_compiler is also used directly in a separate regression test.

The benchmark starts the zipReady clock before staging and application compilation. It stops when the deployment ZIP closes and the candidate process exits. The control reads and checks mapping metadata before the merge adapter runs. All of this work counts toward its build. The historical toZIP measurement adds any archive checks and SHA-256. The verified total also includes extraction, inspection and execution under System.Web. Concurrent intervals overlap and cannot be added. Tool installation, fixture generation, preflight, comparison of outputs and deliberate faults run outside the build timers.

## Correctness requirements

The first regression uses 40 identical views that call a helper annotated with CallerMemberName. It checks the compiled calls in all 40 views, then directly compares two complete System.Web responses from the installed x64 compiler and the candidate. CSS, JavaScript and binary content must survive byte for byte.

The second regression also uses CallerFilePath and CallerLineNumber. The installed Release compiler supplied a generated C# filename and line number in the [original failing comparison](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49083890537/job/150984794867). Independent CodeDOM compilation supplied Razor locations. The compiler now scans parameter attributes in its input references and emitted assembly. Any declaration of either location attribute routes the entire Windows driver build to x64 aspnet_compiler and the SDK merger. This includes unused declarations. The standalone compiler returns 42 and publishes nothing in that case.

For the fallback test, the harness copies the unmerged output from the same original compilation, then compares it with the merged deployment. This retains the exact temporary filename supplied by the compiler, which can differ across independent compilations. The test requires two identical responses with generated App_Web filenames and positive line numbers. There is no substitution of the returned values. The full timed fixture requires the independent compiler path and fails if the fallback was used.

The full test compares application inputs, view keys, CLR names, dependencies, static files and all response hashes. Both hosts must resolve every precompiled type and render every route. Status, content type and HTML must match the recorded full-scale SHA-256. Each build must detect missing mappings, invalid members and unsupported nested view configuration. A successful run only establishes these properties for the tested inputs.

## Run local compiler tests

With a previously built fixture including bin, use the following commands from this directory. The reference directory is the .NET Framework 4.8 targeting pack. The two Python tests also work with the same targeting assemblies on Linux.

    dotnet build BatchCompiler.csproj -c Release -p:RazorLibs=C:\fixtures\libs
    set COMPILER=bin\Release\net10.0\BatchCompiler.dll
    set REFS=C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8
    py -3.12 check.py %COMPILER% "%REFS%" C:\fixtures\web
    py -3.12 parity.py %COMPILER% "%REFS%" C:\fixtures\web
    dotnet %COMPILER% C:\fixtures\web C:\fixtures\release.zip "%REFS%"

The output path must be new and outside the source directory. A directory path produces a loose site. The --check-callers and --compare commands are test helpers. Mono.Cecil reads test assemblies only. It performs no rewriting and is absent from the deployment archive.

## Scope

The compiler expects C# 5, UTF-8 input, a Release .NET 4.8 root configuration, the standard MVC Razor host and WebViewPage configuration in each Views directory, an inherited C# Global.asax and DLLs in bin. Recognized static assets include CSS, JavaScript, common image types and fonts. Unrecognized files, App_* directories, links, additional nested configuration files, certain compiler overrides and class or cache key collisions cause an error before publication.

The port cannot guarantee equivalence for custom hosts, Web.config inheritance or transforms, additional namespace registrations, localization, App_Code, resource compilation, signing or arbitrary package content. The precompiled mappings omit source dependency data. Application startup and the HTTP checks cover only the synthetic sites. The production compiler should remain in use for other sites until the required behavior has independent coverage.

## Microsoft source

The model parser adapts [ASP.NET MVC's C# parser](https://github.com/aspnet/AspNetWebStack/blob/1231b77d79956152831b75ad7f094f844251b97f/src/System.Web.Mvc/Razor/MvcCSharpRazorCodeParser.cs) for use without loading System.Web on .NET 10. The host and ApplicationInstance property follow [WebPageRazorHost](https://github.com/aspnet/AspNetWebStack/blob/1231b77d79956152831b75ad7f094f844251b97f/src/System.Web.WebPages.Razor/WebPageRazorHost.cs). See LICENSE.txt and Apache-2.0.txt.

The deployment keys implement [BuildManager](https://github.com/microsoft/referencesource/blob/d45f35aac2d3fb16f9f3774667500eb6ab24eaca/System.Web/Compilation/BuildManager.cs) and [StringUtil](https://github.com/microsoft/referencesource/blob/d45f35aac2d3fb16f9f3774667500eb6ab24eaca/System.Web/Util/StringUtil.cs) from .NET Reference Source. See LICENSE-ReferenceSource.txt.
