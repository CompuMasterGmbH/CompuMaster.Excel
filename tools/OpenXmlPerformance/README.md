# Open XML performance benchmarks

This .NET 8 console tool measures synthetic workbook operations for [issue #69](https://github.com/CompuMasterGmbH/CompuMaster.Excel/issues/69). Run a Release build outside the debugger. The tool writes JSON to standard output and progress messages to standard error. Use a local disk for scratch workbooks and keep competing workloads off the measurement machine.

```sh
dotnet build tools/OpenXmlPerformance/OpenXmlPerformance.csproj -c Release
dotnet tools/OpenXmlPerformance/bin/Release/net8.0/OpenXmlPerformance.dll workbook --full --scratch artifacts --cold 10 --warmups 3 --samples 30 > workbook.json
dotnet tools/OpenXmlPerformance/bin/Release/net8.0/OpenXmlPerformance.dll workbook --full --filter depth-16/fanout-64/session-edit --scratch artifacts --cold 2 --warmups 3 --samples 9 > index.json
dotnet tools/OpenXmlPerformance/bin/Release/net8.0/OpenXmlPerformance.dll io-profile --full --filter default/1000000 --scratch artifacts --cold 2 --warmups 1 --samples 5 > io-parts.json
dotnet tools/OpenXmlPerformance/bin/Release/net8.0/OpenXmlPerformance.dll matrix --gpu --scratch artifacts --cold 10 --warmups 6 --samples 30 > matrix.json
dotnet tools/OpenXmlPerformance/bin/Release/net8.0/OpenXmlPerformance.dll matrix --simulate-gpu-failure --filter matrix/64 --cold 1 --warmups 1 --samples 3 > fallback.json
dotnet tools/OpenXmlPerformance/bin/Release/net8.0/OpenXmlPerformance.dll matrix --simulate-gpu-crash --filter matrix/64 --cold 1 --warmups 1 --samples 3 > crash-fallback.json
```

Omit `--full` for the smaller suite. Use `--filter` with a case name or substring, for example `--filter depth-4/fanout-64/session-edit`. By default the scratch directory is the OS temporary directory. The tool generates the same workbook contents on each run and deletes its own scratch directory on completion. Each sample opens the original fixture and writes a separate copy. If the environment restricts file renames in its temporary directory, select a writable local directory with `--scratch`.

## Workbook cases

- Dense numeric and sparse styled XLSX files have 100,000 or 1,000,000 stored cells. Each shape has a prefixed-only XML variant and a `-default` variant with SpreadsheetML declared as the default XML namespace. Measurements cover open, first cell access, saving an untouched copy, changing a cell and saving a modified copy. Sentinel values are checked after reopening the copies.
- The external-link fixture uses 48 independent rows per layer across XLSX files. The full suite crosses dependency depth 1, 4 and 16 with fan-out 1, 8 and 64. One branch per row leads to the next layer and sibling branches provide fan-out at each layer. The timed operations are full recalculation with source files already open, full recalculation with on-demand local file loading and automatic recalculation after an edit in a prepopulated session. The prepared-index case times the optional background preparation separately. Expected cached values are checked outside the timer.
- The numeric workbook computes a genuine array `MMULT` formula from the same deterministic inputs as the matrix comparison. It measures open, full calculation and save separately and verifies sampled saved results. The workbook fixture uses 64×64 and 256×256 matrices within the engine's materialization limit. The isolated matrix benchmark also covers larger sizes.

A fresh-process sample runs in a new .NET worker. Generated files may already be in the OS file cache. Each workbook operation has a defined preparation step. For example, an edit sample first builds a dependency graph and a save sample first opens a workbook. Warm samples run after the configured warmup cycles. Peak working set is a process high-water mark. Process CPU time is coarse for very short operations. Raw samples are included so that results can be regrouped and spread or percentiles recomputed.

### Worksheet I/O profile

The `io-profile` suite opens a synthetic worksheet part directly and measures a forward-only read of its known numeric cell A1, the same read with XML parsing through the end of the part, Open XML SDK root materialization, access to the first row and cell value, and SDK serialization into a discard stream. These timings isolate phases below the production workbook API. The numeric probe assumes the synthetic fixture layout. The workbook suite measures package validation, production lookup and actual ZIP writes separately.

### Private workbook corpus

Pass `corpus --manifest FILE` with a local text file containing one XLSX path per line, absolute or relative to the manifest. Empty lines and lines beginning with `#` are ignored. Give this run a local scratch directory and keep the manifest, JSON and input files outside Git. Cases are identified by their position in the manifest. The tool opens each original read-only, writes separate copies, uses cached external-link values for recalculation and records unsupported or failed phases by exception type. Successful output packages are reopened. Formula parity for the private corpus requires a value-level comparison with independently calculated outputs.

### Desktop Excel reference

On Windows with Excel installed, replace `workbook` with `excel` to run equivalent synthetic cases in a separate Excel instance. The report includes Excel's version and measures CPU and memory in the Excel process. Excel starts outside the phase timers. Excel's full calculation covers all the open source workbooks, while Open XML calculates the target and the source formulas it reaches. Interpret the results as application-level timings for their respective calculation modes. The on-demand file-loading case is specific to Open XML.

## Numeric comparison and fallback

The matrix comparison starts with dense host arrays and ends with a complete result on the host. It compares scalar CPU, vectorized CPU, parallel vectorized CPU and an optional tiled OpenCL FP64 kernel. Inputs, results and the numeric tolerance are the same for all variants. The OpenCL measurement includes dispatch, synchronization, upload and readback. The first call also includes device and program setup. Device-event timings for uploads, kernel and readback are reported separately. Use the actual backend field and the recorded fallback reason when reading the summary.

The CPU cases have no graphics dependency. The optional GPU path uses the platform's OpenCL loader and requires an installed driver that exposes FP64. Windows and Linux can use a vendor OpenCL driver. macOS still exposes OpenCL on supported hardware, and Apple recommends Metal for new work. Set `COMPUMASTER_EXCEL_BENCH_GPU` to a device-name substring to choose among compatible GPUs. An unavailable loader or GPU, missing FP64 and reported native runtime errors fall back to the parallel CPU implementation. If the isolated worker exits unsuccessfully or times out, the supervisor repeats the case in a CPU-only worker. The fallback samples show the CPU work time. Timeout and restart are outside those timings. Both simulated failure commands exercise the recovery paths.

## Decision criteria

1. Use the workbook profile to choose CPU work. Combine open and first access when comparing time to usable data, since the engines can load worksheets at different points. Profile XML materialization and serialization of dirty sheets before replacing compression. For edit latency, profile the dependency walk and measure any reverse index against both deep fan-out graphs and light edits.
2. Consider a production GPU experiment only when a GPU-suitable calculation accounts for at least 30% of the elapsed time in a representative workflow. Compare against the fastest workload-appropriate CPU implementation. Include data conversion, setup, transfers and result commit in a full-workbook measurement.
3. Use a 20% full-workflow time reduction as an initial adoption threshold. Require numerical parity, normal calculation on CPU-only machines and a measured size threshold that includes initialization costs for one-shot workloads. Test missing FP64, allocation errors and worker failures. A second GPU candidate is a batched or device-resident version of the same kernel when a real workbook workflow can reuse inputs across multiple operations. Keep its transfer policy explicit in the comparison.

## Example Windows measurements

These are synthetic warm medians from an Intel Core i7-13700 and RTX 4060 on .NET 8.0.34. Read them as a local starting point for comparison.

| Workload | Result |
|---|---:|
| Dense XLSX with one million cells, open / first cell access / save after an edit | 31 ms / 1.66 s / 1.73 s |
| 256×256 `MMULT` workbook, open + recalculate + save, before / after ordered spill insertion | 5.04 s / 0.97 s |
| Adjusting one source cell in the depth-16, fan-out-64 graph, before / after reverse dependency indexing | 2.30 s / 29 ms |
| 256×256 host-array multiplication, fastest tested CPU / warm OpenCL including transfers | 1.50 ms / 0.85 ms |
| 512×512 host-array multiplication, fastest tested CPU / warm OpenCL including transfers | 7.31 ms / 4.35 ms |

There were three warm samples per XLSX I/O case, seven per workbook A/B case and thirty per matrix variant. The first OpenCL call took roughly 0.8 seconds per fresh process in this run. The GPU measurements start with host arrays. The workbook timings use the CPU library implementation and include materialization and result storage.

For the depth-16, fan-out-64 case, the shared prepared index took 2.5 ms to build after formula dependencies were recorded. The warm median edit took 25.1 ms with on-demand indexing and 20.8 ms with the prepared index, with nine samples per case. The single fresh-process preparation took 11.6 ms and its edit was slower than the on-demand edit. This comparison measures the optional preparation and the first edit separately.

The separate worksheet-part profile below uses the default SpreadsheetML namespace, one million cells and five warm samples. XML validation here means reading the entire worksheet with an XML reader. The package checks and the production cell conversion are outside that probe.

| Worksheet shape | SDK root load | Numeric read with XML parsing to end | Allocations for SDK root / XML reader |
|---|---:|---:|---:|
| Dense numeric | 1.63 s | 120 ms | 529 MB / 146 kB |
| Sparse styled | 3.09 s | 205 ms | 693 MB / 410 kB |

Direct serialization of simple changed worksheets reduced the following warm save medians. These A/B runs used the same generated input in both builds and three warm samples per case after one warmup. The figures cover saving a complete modified copy, including the ZIP update. Allocations are managed bytes allocated during the phase, expressed in MiB.

| Worksheet shape (one million cells) | Save time before / after | Allocations before / after |
|---|---:|---:|
| Dense numeric with default namespace | 1.44 s / 1.16 s | 318 / 184 MiB |
| Sparse styled with default namespace | 2.08 s / 1.36 s | 500 / 239 MiB |

The direct writer predeclares the SpreadsheetML default namespace on the worksheet root. Worksheets with extension or namespace-sensitive markup, and operations that write back to the currently loaded part, use the buffered serializer.

[Khronos OpenCL event timings](https://registry.khronos.org/OpenCL/specs/unified/refpages/man/html/clGetEventProfilingInfo.html) · [Apple OpenCL guidance](https://developer.apple.com/opencl/)
