# .NET 10 build tool for MVC 5.3 views

This experiment builds a non-updatable .NET Framework 4.8 site from the synthetic application in the adjacent scoped benchmark. The compiler runs on .NET 10. The deployed site uses the existing System.Web, MVC 5.3 and Web Pages 3.3 runtime.

[Windows measurements and correctness results](RESULTS.md)

## Reproduce on Windows

Use Windows x64 with VS 2022 MSBuild, the Framework 4.8 targeting pack and SDK, the C++ build tools for the control merger, Python 3.12, .NET 10 SDK and access to NuGet. From benchmarks/mvc53/scoped run

    py -3.12 benchmark.py --net10

Add --quick to exercise 80 routes. The full benchmark has 52 areas, 5,200 registered routes and 10,573 views. The printed temporary path contains both ZIPs, reports and extracted sites. Tool setup downloads the pinned MVC, Web Pages, Razor and infrastructure packages used by the benchmark. The standalone compiler takes a staged site, a new output ZIP or directory and the .NET Framework 4.8 reference directory. For example, from this folder with the benchmark's application and dependencies staged

    dotnet build BatchCompiler.csproj -c Release -p:RazorLibs=C:\fixtures\libs
    dotnet bin\Release\net10.0\BatchCompiler.dll C:\fixtures\web C:\fixtures\release.zip "C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8"

To run the additional rejection tests, use the previously rebuilt synthetic application web directory including its bin folder. These tests also work with the .NET 10 SDK and extracted .NET Framework 4.8 targeting pack on Linux.

    py -3.12 check.py bin\Release\net10.0\BatchCompiler.dll "C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8" C:\fixtures\web

## Comparison

A is the previous shared-write compiler, with four workers and the SDK IL merger. C reads every input and uses Microsoft's System.Web.Razor 3.3 library with the MVC model directive port. It combines C# before emitting one BenchmarkViews.dll for all pages and the inherited Global.asax. C has no intermediate view DLLs. It streams each mapping, marker, static file and assembly into the deployment ZIP. Both runs start with fresh output directories, the same input hashes, an MSBuild Release rebuild, no shared compiler and no outputs carried over from another build.

The control copies the web tree into its staging directory for System.Web. The candidate reads every Razor source and configuration directly from the same immutable inputs. The driver starts preparation of Razor and framework references alongside the same MSBuild command. The compiler waits for the fresh application binaries before binding and emitting. A failed rebuild stops the compiler. The driver rejects any existing bin in split-input mode. While Roslyn and the forwarder writer run, one ZIP writer compresses the configuration, mappings, page markers and input DLLs. The compiler checks all page types, appends the generated assembly and closes the archive before renaming it to its final name. A standalone invocation still supports a staged tree with bin.

C first looks for equal-length files with identical imports and identical punctuation, spacing, line breaks and letter or digit positions. For groups of three or more, it parses a representative, restricts variations to plain string or markup text and reparses a marked version. Each varying character must map exactly once into a generated string literal. Any change to the generated code structure or ambiguous mapping sends the group through individual parsing. Each file still supplies its own values and page class. Nothing is reused from a previous build. A group may contain one representative and many other inputs. The coverage count includes the representative.

Use MVC53_PARSE_EACH=1 to force independent Razor parsing of every view. The differential test below runs both modes, compares uncompressed entries including the DLL, and tests changes to identifiers, expressions, escaped strings, markup and syntax. Add --full to compare the entire supplied fixture.

    py -3.12 parity.py bin\Release\net10.0\BatchCompiler.dll "C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8" C:\fixtures\web --full

C compares generated C# bodies, base types and namespace imports within the current build. The optimizer extracts different string values only at selected method calls and ViewBag assignments. It uses the Roslyn syntax tree of the representative body to check these positions. The extracted strings stay in the individual page class and MVC still executes the common body with the current model. Other code differences create distinct groups. Every generated page has its own CLR name. This test deliberately has many structurally similar views. The speedup depends on the application's actual mix of views.

For eligible groups of at least 32 page classes, Roslyn compiles the shared body and one concrete page. The compiler checks the representative constructor and Execute method, including every opcode, call target, parameter type and literal. It uses Mono.Cecil 0.11.6 in the build process to emit equivalent methods with each remaining page's own strings. Cecil is absent from the deployment package. Set MVC53_ROSLYN_WRAPPERS=1 for the all-Roslyn path. The differential test compares both modes using --compare. It checks the file inventory, non-generated bytes, assembly references, type and method signatures, base types, decoded instructions and branch targets. Assembly metadata order and module IDs may differ.

If emission fails, the diagnostic path regenerates the affected pages with Razor line directives. It reports a source location only when the same diagnostic can be reproduced. Unmatched errors are labeled as generated C#.

The primary timer zipReady starts before either path stages or compiles any inputs. It ends with the completed deployment ZIP. For the control this includes reading and checking the mappings used by the SDK merge adapter. For the candidate it includes the worker process exit. The toZIP measure keeps the historical endpoint after additional archive checks and ZIP hashing. The verified total also includes extraction, deployed static and dependency checks, type resolution, HTTP requests and response hashing. The release interval ends when the application rebuild and dependency checks finish. Candidate Razor processing may overlap it. The remaining time through zipReady excludes the overlap. The contentConcurrent diagnostic overlaps assembly generation and should not be added to the phase times. Both outputs must pass the same System.Web host. The test also compares every mapping filename, virtual path, CLR type, static file and response, and requires the original full-scale SHA-256. Setup, a separate two-page check, comparison across both outputs and deliberate fault injection are outside both timers. A successful workflow means the correctness checks passed. The summary records whether each speed target was met separately.

## Scope and limitations

This is benchmark code. It assumes the fixture's root hosting configuration, standard C# MVC view settings and imports, UTF-8 source, an inherited C# Global.asax and a bin directory containing only application DLLs. It rejects additional configuration boundaries or unsupported files. It does not implement every Web.config option, custom providers, signing, App_Code, resource compilation, arbitrary application initialization or deployment. Precompiled mappings contain the fields needed for lookup in non-updatable mode. They omit source dependency data.

The forwarder path assumes views do not reference the generated CLR names of other views. Sharing introduces generated base classes and can affect base-type reflection, method ownership, stack traces, compiler diagnostics and code that depends on the caller. The synthetic application's checks cannot prove equivalence on unrelated sites. No production application data or production deployment is involved.

## Microsoft source

The model parser adapts [ASP.NET MVC's C# parser](https://github.com/aspnet/AspNetWebStack/blob/1231b77d79956152831b75ad7f094f844251b97f/src/System.Web.Mvc/Razor/MvcCSharpRazorCodeParser.cs) for use without loading System.Web on .NET 10. The generator uses [WebPageRazorHost](https://github.com/aspnet/AspNetWebStack/blob/1231b77d79956152831b75ad7f094f844251b97f/src/System.Web.WebPages.Razor/WebPageRazorHost.cs) as its reference for generated names and method bindings. See LICENSE.txt and Apache-2.0.txt.

The deployment keys implement [BuildManager](https://github.com/microsoft/referencesource/blob/d45f35aac2d3fb16f9f3774667500eb6ab24eaca/System.Web/Compilation/BuildManager.cs) and [StringUtil](https://github.com/microsoft/referencesource/blob/d45f35aac2d3fb16f9f3774667500eb6ab24eaca/System.Web/Util/StringUtil.cs) from .NET Reference Source. See LICENSE-ReferenceSource.txt.
