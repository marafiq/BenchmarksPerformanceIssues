# Windows clean-build results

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

## Where the time went

The candidate spent 7.062 seconds generating Razor code, 0.172 seconds combining sources, 2.064 seconds in the Roslyn emit and 0.410 seconds publishing the ZIP. These are internal phase timings. The end-to-end figures above also include input scans, process startup and the independent archive checks. The candidate streamed the deployment ZIP directly and emitted one 3,302,912-byte assembly. The control's merged DLL was 10,457,088 bytes.

The HTTP render test itself took 25.327 seconds with the rewrite and 22.915 seconds with the control. That 2.412-second difference includes first execution and all response checks. It cannot establish a steady-state latency change or its cause.

## What was verified

Both builds produced one generated BenchmarkViews.dll with Global.asax and 10,573 mapped views spanning 52 areas. The test matched input hashes, static output, configuration and dependency bytes, mapping filenames, virtual paths and CLR names. A fresh System.Web host resolved every view and rendered all 5,200 registered routes. Status, MIME type and HTML matched the original digest.

The response-list SHA-256 was `df998d686b56380be751e53d76783a98f897af84a3b1d9b13b9db27da74f1d17`.

Both paths detected a missing partial mapping, a bad model member, a bad member in a long sequence of writes and an unsupported nested configuration. Setup, the independent two-page preflight, the comparison across builds and those deliberately failing tests ran outside the individual timers.

## Limits

The generated fixture condensed into 60 groups of related C# bodies. Different input repetition can change the gain. Shared code introduces additional base types. The result demonstrates HTTP equivalence for this fixture. It does not certify unrelated MVC applications, reflection behavior, custom providers, startup side effects, signing or production deployment.

The Windows job exposed a wrong line number in a compiler error. A subsequent diagnostics-only change uses Razor source locations when reproducing a failed compilation. That correction was tested locally and is outside the timed Windows commit.

The follow-up local build used Windows line endings. All 21,224 uncompressed ZIP entries matched the corresponding local build before the diagnostic change. The generated assembly SHA-256 also matched the Windows candidate exactly at `608088a23ee34261678ee47ac1245629da39066738d51e826f31f7d57a667498`.
