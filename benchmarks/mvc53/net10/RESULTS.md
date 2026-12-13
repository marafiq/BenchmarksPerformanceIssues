# Independent MVC 5.3 views on Windows

**Keep the existing production build.** The independent-page compiler passed the synthetic correctness tests and took 20.1% longer to create the deployment ZIP. The earlier 22.55× result came from a version that changed caller identity. It fails the behavior requirement.

[Passing Windows run](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49084319287/job/150986155681) · [Tested code](https://github.com/marafiq/BenchmarksPerformanceIssues/tree/db21134c660b6fffb8aedbf64037ba68418ca802/benchmarks/mvc53/net10) · [Recorded measurements](results-independent.json)

## Measured times

The candidate ran first on the same four-logical-CPU Windows Server 2022 runner as the control. Both used fresh Release MSBuild outputs and packaged one generated assembly for all views and Global.asax. The control is the previous four-worker compiler with shared writes and the SDK merger. The candidate had one independently generated Execute method per view, one Roslyn compilation and no fallback on the timed site.

| Elapsed from clean start | Control | Candidate |
| --- | ---: | ---: |
| **Deployment ZIP ready** | **66.416 s** | **79.743 s** |
| After archive checks and hashing | 66.423 s | 81.413 s |
| After extraction and inspection | 79.970 s | 95.118 s |
| With runtime verification | 114.761 s | 169.775 s |

The candidate took 13.326 seconds longer through ZIP. The 100× goal was 0.664 seconds. The largest candidate costs were 59.713 seconds in Roslyn emission and 19.488 seconds in Razor generation and C# parsing. The application rebuild and dependency checks finished at 4.381 seconds, overlapping Razor processing. The control included 3.809 seconds preparing and checking its mappings and 9.566 seconds in its merge adapter including the SDK process.

The HTTP render checks took 70.298 seconds for the candidate and 30.519 seconds for the control. These times include first use and validation. They do not establish steady-state latency. The independent DLL was 36,764,672 bytes and the control DLL was 10,457,088 bytes. These observations come from one paired run.

## Correctness evidence

Both hosts resolved all 10,573 paths. All 5,200 registered routes across 52 areas matched on status, content type and HTML. Input hashes, static bytes, dependencies, mapping filenames, virtual paths and CLR names matched. The two builds rejected a missing mapping, two invalid model member cases and an unsupported nested configuration. The response-list SHA-256 was `df998d686b56380be751e53d76783a98f897af84a3b1d9b13b9db27da74f1d17`.

The Windows preflight compiled 40 duplicate views independently, inspected each declared Execute method and compared two complete rendered responses against the installed x64 aspnet_compiler. Each view reported Execute to the caller helper and retained its MVC base type. CSS, JavaScript and binary content matched their source bytes.

The [first Windows preflight](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49083890537/job/150984794867) exposed a separate difference. The installed compiler reported a temporary generated filename and line 63 where independent compilation reported the Razor file and line 4. The Windows driver now falls back to the original compiler and SDK merge for assemblies declaring these location attributes. The standalone compiler refuses the build with exit 42. In the passing fallback test, two complete responses matched before and after merging the same Microsoft-compiled output, including its generated filename and line number. This comparison avoids comparing random filenames across unrelated compiler invocations.

The 5,200-route test used the existing optimized control. Direct comparison against the installed Microsoft compiler covered the focused regression fixture. These tests cannot guarantee every MVC application or hosting configuration. See [scope and test commands](README.md).

## Retired experiments

The timing records below describe retired prototypes. The shared body optimization changed CallerMemberName when a second identical page was added. It also generated different base classes and the packager refused Content/site.css. The previous numbers cannot be applied to independent page compilation.

## Historical run with shared page bodies

**The deployment ZIP was ready in 3.242 seconds, down from 73.123 seconds on the same runner.** The speedup was **22.55×**. The 100× goal required 0.731 seconds. The candidate reached the end of the application rebuild and dependency checks at 2.037 seconds. Completing the generated assembly and closing the ZIP took another 1.205 seconds. Removing that entire remaining interval would still miss the target.

[Windows run and logs](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49080780062/job/150975089069) · [Measured source](https://github.com/marafiq/BenchmarksPerformanceIssues/tree/15ec978a1f352462d053bbc6bcaaf59805a5d258/benchmarks/mvc53/net10) · [Timing records](results-pipeline.json)

The synthetic site has 52 areas, 5,200 registered routes and 10,573 Razor files. The .NET 10 candidate ran first. The control used the same four-worker compiler with shared writes and the SDK IL merger as the previous comparison. Both ran on a single Windows Server 2022 runner with four logical CPUs, .NET Framework release 533509, target framework 4.8, MVC 5.3 and Web Pages 3.3. The build tool used .NET SDK 10.0.405. This is one paired observation.

| Elapsed time from clean start | Control | Candidate |
| --- | ---: | ---: |
| Application rebuild and dependency checks complete | 4.764 s | 2.037 s |
| **Deployment ZIP ready** | **73.123 s** | **3.242 s** |
| After archive checks and SHA-256 | 73.130 s | 4.930 s |
| After extraction and inspection | 86.974 s | 20.119 s |
| After System.Web resolution and HTTP verification | 123.196 s | 61.403 s |

Both clocks start before staging and compilation. Both include a fresh Release MSBuild rebuild with compiler sharing disabled, all Razor processing, combining the views into one assembly and compressing the complete deployment ZIP. Tool installation, fixture generation and a two-page smoke test precede both builds. Cross-build comparisons and deliberate fault injection follow both builds.

## Where the time went

The control staged the site and rebuilt the application, spent 43.306 seconds compiling views into 66 groups, 3.976 seconds checking and reading mappings for the merge adapter, 14.418 seconds combining assemblies and 6.659 seconds creating the ZIP. The SDK merger itself was a 32-bit process and took 13.727 seconds inside the merge interval. The 3.976 seconds include pre-merge checks that also populate the adapter's mapping cache. Even subtracting that entire interval from the control gives a ratio of 21.33×. That ratio is a sensitivity calculation.

The candidate read the immutable source directly during the MSBuild rebuild. In the compiler process, scanning took 0.148 seconds, Razor processing 0.607 and combining and preparing inputs 0.477. The compiler then waited 0.730 seconds for the freshly built application. Reference binding setup took 0.015 seconds, Roslyn emission took 0.734, checked forwarder generation took 0.380 and final publication took 0.054. Packaging the other content took 0.800 seconds concurrently with compilation. These internal times exclude the process launch and exit overhead that the outer timer includes.

The ZIP-ready measurement excludes the candidate's 1.682 seconds of separate archive checks and both ZIP hashes. The older endpoint including those operations shows 14.83×. With extraction, type resolution and HTTP checks included, the measured ratio was 2.01×. The HTTP render checks alone took 36.869 seconds for the candidate and 31.839 seconds for the control. This includes first execution and validation. The observed increase of 5.030 seconds warrants investigation before deployment. A single run does not measure steady-state request latency.

## Correctness and scope

Both packages had one generated BenchmarkViews.dll with Global.asax, all page types and the original eight input assemblies alongside it. Both System.Web hosts resolved all 10,573 views. All 5,200 responses matched the original status, MIME and HTML digest. Input hashes, configuration, dependencies, static output, mapping filenames, virtual paths and CLR names matched. Each path rejected a missing mapping, both invalid member cases and nested configuration. The response-list SHA-256 was `df998d686b56380be751e53d76783a98f897af84a3b1d9b13b9db27da74f1d17`.

The candidate used 60 groups of generated bodies and emitted 10,449 page forwarders using checked Roslyn examples. A local comparison against the all-Roslyn path matched the decoded IL and method definitions for 21,348 methods, assembly references and the other 21,223 uncompressed files. Independently parsing every Razor file and enabling literal sharing produced identical bytes for all 21,224 entries. The resulting DLL SHA-256 matched the Windows candidate at `c2913bb2cf0f2ea533289d6b9d047567a148f2902a813e6e92b057befcd52c90`.

This is an experimental compiler for a repetitive synthetic site. Its generated inheritance structure differs from the control. Reflection, caller-dependent code, other Web.config features, custom providers and behavior on a production application remain outside this evidence. See [scope and reproduction](README.md).

## Earlier Windows run with literal sharing and Roslyn-generated page classes

The figures below use the earlier endpoint including ZIP validation and hashing. The candidate's ZIP was complete at 8.616 seconds in that run.

The .NET 10 build with within-build Razor sharing took **10.135 seconds through ZIP** and **55.354 seconds including verification**. The same-run control took 63.494 and 106.585 seconds. The measured ratios were 6.265× and 1.926×. Both missed 100×.

[Windows run](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49079164807/job/150970001581) · [Measured code](https://github.com/marafiq/BenchmarksPerformanceIssues/tree/d2241bef6f3950d58e25e484cdccdb9ac78a44fb/benchmarks/mvc53/net10) · [Differential test](https://github.com/marafiq/BenchmarksPerformanceIssues/blob/d2241bef6f3950d58e25e484cdccdb9ac78a44fb/benchmarks/mvc53/net10/parity.py)

The candidate ran first. The control used the previous four-worker shared-write compiler and the SDK IL merger. Both ran on the same four-logical-CPU Windows runner and targeted MVC 5.3 on .NET Framework 4.8. The candidate used .NET SDK 10.0.405. Each path used fresh staging, an MSBuild Release rebuild and its own output directory.

| Work | Previous (s) | .NET 10 (s) |
| --- | ---: | ---: |
| Staging and C# application rebuild | 4.100 | 4.293 |
| Precompile, combine, check mappings, package and hash | 59.394 | 5.843 |
| **Through ZIP** | **63.494** | **10.135** |
| Extraction and package inspection | 10.322 | 10.766 |
| System.Web host, type resolution and render checks | 32.769 | 34.453 |
| **Total with verification** | **106.585** | **55.354** |

The control's 100× budgets are 0.635 seconds through ZIP and 1.066 seconds with verification. The candidate's staging and C# rebuild alone took 4.293 seconds. Extraction and runtime checks added 45.219 seconds. The HTTP portion took 30.978 seconds for the candidate and 29.164 seconds for the control. The difference includes first execution, model and markup checks and hashing. One pair does not establish a steady-state latency difference.

## How the compiler spent its time

The candidate used 0.128 seconds to scan the input, 0.475 seconds on Razor processing, 0.235 seconds combining sources and preparing compilation, 2.799 seconds emitting with Roslyn, and 0.593 seconds publishing the ZIP. These internal timings are included in the totals above. Archive validation and hashing ran independently of the compiler. Setup, two-page preflight, cross-build comparisons and deliberate fault injection ran outside both timers.

The compiler read all 10,573 views. Groups covering 10,517 inputs passed the literal substitution checks. The remaining 56 inputs took the individual parsing path. No artifacts from an earlier build were inputs. This synthetic site has many structurally similar views, so the observed speedup should not be applied to a different site without testing.

## Correctness evidence

Both ZIPs contained one generated BenchmarkViews.dll with Global.asax and all view types. All mapping filenames, virtual paths, CLR names, input hashes, static files and dependencies matched. Both System.Web hosts resolved every view and rendered all 5,200 routes. HTTP status, MIME and HTML matched the original response digest. Each path rejected the missing mapping, two invalid model-member cases and a nested configuration boundary.

The Windows .NET 10 DLL is byte-identical to the DLL from the earlier Windows run that parsed each input separately. The local differential test also compared all 21,224 uncompressed ZIP entries across two clean builds, with sharing enabled and disabled. The test for a changed identifier of identical length rejected the invalid member in both modes. The SHA-256 of the combined .NET 10 assembly was `608088a23ee34261678ee47ac1245629da39066738d51e826f31f7d57a667498`.

The original response-list SHA-256 was `df998d686b56380be751e53d76783a98f897af84a3b1d9b13b9db27da74f1d17`.

The .NET 10 compiler changes the generated base class hierarchy relative to the SDK control. This benchmark establishes equivalence for the tested HTTP responses. It does not establish full reflection, diagnostic, custom hosting or deployment compatibility on other sites. See [the documented limitations](README.md).

## Earlier Windows run with independent Razor parsing

The results below belong to a different Windows run. Each reported ratio uses only the control from the same run.

The .NET 10 rewrite reduced clean time through the deployment ZIP from 66.60 to 14.77 seconds. Including extraction and runtime verification, elapsed time fell from 102.47 to 53.08 seconds. The 100× goal was missed in both measurements.

[Windows log and full checks](https://github.com/marafiq/BenchmarksPerformanceIssues/actions/runs/49077997161/job/150966345189) · [Measured source](https://github.com/marafiq/BenchmarksPerformanceIssues/tree/2636f8d8a5af592dd98df88c7d5abefc6b44c67e/benchmarks/mvc53/net10)

The test used one Windows Server 2022 runner with four logical CPUs, .NET SDK 10.0.405 and .NET Framework release key 533509. Both builds targeted .NET Framework 4.8 and MVC 5.3. The .NET 10 candidate ran first. The control used the previous four-worker compiler with shared writes and the .NET Framework SDK merger. This is one paired run. There is no estimate of run-to-run variability.

| Measured work | Previous (s) | Rewrite (s) |
| --- | ---: | ---: |
| Input staging and MSBuild Release rebuild | 3.571 | 3.768 |
| View compilation, combining, mapping checks, compression and SHA-256 | 63.030 | 11.005 |
| **Clean build through ZIP** | **66.601** | **14.773** |
| Extraction and deployed-file checks | 9.523 | 9.768 |
| System.Web host, type resolution and HTTP checks | 26.344 | 28.539 |
| **Total with verification** | **102.468** | **53.080** |

Through ZIP the observed speedup was 4.508×. Including verification it was 1.930×. The 100× thresholds were 0.666 and 1.025 seconds respectively. Staging and rebuilding the application alone exceeded both thresholds.

### Where the time went

The candidate spent 7.062 seconds generating Razor code, 0.172 seconds combining sources, 2.064 seconds in the Roslyn emit and 0.410 seconds publishing the ZIP. These are internal phase timings. The end-to-end figures above also include input scans, process startup and the independent archive checks. The candidate streamed the deployment ZIP directly and emitted one 3,302,912-byte assembly. The control's merged DLL was 10,457,088 bytes.

The HTTP render test itself took 25.327 seconds with the rewrite and 22.915 seconds with the control. That 2.412-second difference includes first execution and all response checks. It cannot establish a steady-state latency change or its cause.

### What was verified

Both builds produced one generated BenchmarkViews.dll with Global.asax and 10,573 mapped views spanning 52 areas. The test matched input hashes, static output, configuration and dependency bytes, mapping filenames, virtual paths and CLR names. A fresh System.Web host resolved every view and rendered all 5,200 registered routes. Status, MIME type and HTML matched the original digest.

The response-list SHA-256 was `df998d686b56380be751e53d76783a98f897af84a3b1d9b13b9db27da74f1d17`.

Both paths detected a missing partial mapping, a bad model member, a bad member in a long sequence of writes and an unsupported nested configuration. Setup, the independent two-page preflight, the comparison across builds and those deliberately failing tests ran outside the individual timers.

### Limits

The generated fixture condensed into 60 groups of related C# bodies. Different input repetition can change the gain. Shared code introduces additional base types. The result demonstrates HTTP equivalence for this fixture. It does not certify unrelated MVC applications, reflection behavior, custom providers, startup side effects, signing or production deployment.

The Windows job exposed a wrong line number in a compiler error. A subsequent diagnostics-only change uses Razor source locations when reproducing a failed compilation. That correction was tested locally and is outside the timed Windows commit.

The follow-up local build used Windows line endings. All 21,224 uncompressed ZIP entries matched the corresponding local build before the diagnostic change. The generated assembly SHA-256 also matched the Windows candidate exactly at `608088a23ee34261678ee47ac1245629da39066738d51e826f31f7d57a667498`.
