# Windows clean-build results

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
