# Benchmarks

On 15 December 2026 we measured **Cellwright 0.2.0** at [release tag `v0.2.0`](https://github.com/WrightDocumentSuite/cellwright/tree/914d2697bfbe3fc0ba2080f105c02e68ded54931) (commit `914d2697bfbe3fc0ba2080f105c02e68ded54931`).

The shared machine ran Ubuntu 24.04.4 LTS (kernel 6.8.0-142-generic) on a 12th Gen Intel Core i3-12100F with 4 cores, 8 threads and 31.2 GiB RAM. We used .NET SDK 10.0.404, .NET 10.0.15 (10.0.15, 10.0.1526.53008) and BenchmarkDotNet 0.15.8. Benchmark classes ran one at a time with the original warmups and iteration counts. BenchmarkDotNet reported Concurrent Server GC. The account could not raise process priority, so measurements ran at normal priority. The Linux host had DejaVu Sans, Serif and Sans Mono installed. The snapshot lists the font file hashes.

Compare methods within the same workload. The November run used a Xeon Gold 5412U with Windows Server 2025, a different runtime and different fonts. Changes between the two runs cannot be attributed to library code alone.

## Reading the tables

The tables use pass 1 throughout. Each row gives the elapsed time and managed allocation per operation. KiB and MiB are binary units. Error is the confidence margin around the mean reported by BenchmarkDotNet. N counts retained iterations. CV is the standard deviation divided by the mean. A large margin or a high CV limits the precision of comparisons.

In the first pass, 15 of 40 rows had CV above 20%.

The [snapshot](benchmark-results/2026-12-15.json) includes the source commit, assembly hashes and every row. The [raw reports](benchmark-results/2026-12-15/) include individual iterations and GC counters.

## Measured assemblies

| Assembly | Product version |
| --- | --- |
| `BenchmarkDotNet.Annotations.dll` | `0.15.8+1e8238ef6c08e18821edae83ac8d6b0a2bb1bb98` |
| `BenchmarkDotNet.dll` | `0.15.8+1e8238ef6c08e18821edae83ac8d6b0a2bb1bb98` |
| `Cellwright.Benchmarks.dll` | `0.2.0+914d2697bfbe3fc0ba2080f105c02e68ded54931` |
| `Cellwright.Formulas.dll` | `0.2.0+914d2697bfbe3fc0ba2080f105c02e68ded54931` |
| `Cellwright.Pdf.dll` | `0.2.0+914d2697bfbe3fc0ba2080f105c02e68ded54931` |
| `Cellwright.Xls.dll` | `0.2.0+914d2697bfbe3fc0ba2080f105c02e68ded54931` |
| `Cellwright.dll` | `0.2.0+914d2697bfbe3fc0ba2080f105c02e68ded54931` |
| `ClosedXML.Parser.dll` | `1.0.0+658973aeedc2fe289e0ccba2bb9959f67692ded5` |
| `ClosedXML.dll` | `0.105.0+d15f6690886801980c0d83b7eb1d1b5d2171ad31` |
| `DocumentFormat.OpenXml.Framework.dll` | `3.1.1+Branch.main.Sha.f9e6ad7524e22b6b1f932deabc9055201b7870c0.f9e6ad7524e22b6b1f932deabc9055201b7870c0` |
| `DocumentFormat.OpenXml.dll` | `3.1.1+Branch.main.Sha.f9e6ad7524e22b6b1f932deabc9055201b7870c0.f9e6ad7524e22b6b1f932deabc9055201b7870c0` |
| `EPPlus.Interfaces.dll` | `8.6.2+d8416ee1c78423f478a891b0b2112da6e0919e48` |
| `EPPlus.dll` | `8.6.3+21b0af6b3d004bcfe8cbfd5c03893fb9915bcb9f` |
| `ExcelDataReader.dll` | `3.7.0+840007736467bb66be083764021a3a6b9afad5c2` |
| `Inkwright.dll` | `0.2.0+9533264f8a737a936986b4986b4670b4c4df90d7` |

## Unavailable allocations

The exporter reported zero bytes for the rows below despite observed garbage collections. We excluded those allocation values from comparisons and retained the timings and raw counters.

| Method | Parameters | Pass | Gen 0 | Gen 1 | Gen 2 |
| --- | --- | ---: | ---: | ---: | ---: |
| FormulaParseBenchmarks.Distinct | Count=10000 | 1 | 222 | 2 | 2 |
| WriteBenchmarks.ClosedXml | Rows=100000 | 1 | 26 | 7 | 5 |

## Workloads

The XLSX read and write tests use 100,000 rows of 20 mixed-type cells. The full recalculation test opens the same workbook in each engine and recalculates two formula columns across 50,000 rows plus two totals. Several jobs have only three measured iterations. Check the margins before quoting a ratio.

## AggregateBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| SumOneMillionCells | Cells=1000000 | 22.268 ms | 16.604 ms | 24.139 ms | 200 B | 5 | 19.4% |

## AutoFitBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Columns | Rows=20000 | 120.463 ms | 687.122 ms | 119.353 ms | 22.773 MiB | 3 | 31.3% |
| ColumnsSampled | Rows=20000 | 16.124 ms | 45.920 ms | 16.995 ms | 1.652 MiB | 3 | 15.6% |
| ColumnsAndRows | Rows=20000 | 157.474 ms | 1.818 s | 123.954 ms | 46.305 MiB | 3 | 63.3% |

## CopiedFormulaBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| RelativeExpression | Rows=100000 | 14.670 ms | 3.231 ms | 14.577 ms | 5.341 MiB | 3 | 1.2% |

## CopiedRangeCacheBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| SlidingVlookup | Rows=70000 | 98.709 ms | 1.138 s | 65.322 ms | 130.844 MiB | 3 | 63.2% |

## FormulaCalcBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Cellwright | Rows=50000 | 822.463 ms | 1.408 s | 778.803 ms | 418.202 MiB | 3 | 9.4% |
| ClosedXml | Rows=50000 | 56.093 s | 5.697 s | 55.922 s | 1,068.054 MiB | 3 | 0.6% |
| EpPlus | Rows=50000 | 1.164 s | 247.496 ms | 1.161 s | 1,606.084 MiB | 3 | 1.2% |

## FormulaParseBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Distinct | Count=10000 | 6.902 ms | 76.548 µs | 6.904 ms | unavailable | 5 | 0.3% |
| Cached | Count=10000 | 104.709 µs | 608.472 ns | 104.674 µs | 12.922 KiB | 4 | 0.1% |
| Render | Count=10000 | 10.568 ms | 218.607 µs | 10.590 ms | 21.703 MiB | 5 | 0.5% |

## FormulaRecalcBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| SeparateSheet | Rows=50000 | 45.180 ms | 30.534 ms | 42.998 ms | 16.022 MiB | 5 | 17.6% |
| SameSheet | Rows=50000 | 42.325 ms | 25.935 ms | 39.125 ms | 16.022 MiB | 5 | 15.9% |

## IncrementalCalcBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Chain |  | 8.215 ms | 13.815 ms | 5.897 ms | 1.124 MiB | 5 | 43.7% |
| Independent |  | 69.282 µs | 99.149 µs | 67.329 µs | 520 B | 5 | 37.2% |
| Forced |  | 26.260 ms | 58.091 ms | 34.559 ms | 2.670 MiB | 5 | 57.4% |

## PdfBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Plain | Rows=20000 | 303.904 ms | 3.293 s | 233.419 ms | 108.757 MiB | 3 | 59.4% |
| Sparse | Rows=20000 | 11.603 ms | 122.236 ms | 7.769 ms | 5.741 MiB | 3 | 57.7% |
| Styled | Rows=20000 | 323.464 ms | 2.745 s | 237.815 ms | 147.366 MiB | 3 | 46.5% |
| Tagged | Rows=20000 | 597.033 ms | 4.271 s | 474.352 ms | 467.059 MiB | 3 | 39.2% |
| Conditional | Rows=20000 | 345.021 ms | 3.068 s | 256.776 ms | 207.993 MiB | 3 | 48.7% |
| Graded | Rows=20000 | 364.406 ms | 2.375 s | 301.981 ms | 218.145 MiB | 3 | 35.7% |

## RangeEditBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| EditOutsideRanges | Formulas=50000 | 54.534 µs | 84.634 µs | 43.908 µs | 160 B | 5 | 40.3% |
| EditInsideSharedTable | Formulas=50000 | 38.061 ms | 46.006 ms | 43.085 ms | 12.420 MiB | 5 | 31.4% |
| EditAmongDistinctRanges | Formulas=50000 | 356.983 µs | 200.099 µs | 347.430 µs | 520 B | 5 | 14.6% |

## ReadBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| CellwrightStreaming | Rows=100000 | 1.327 s | 203.401 ms | 1.326 s | 626.789 MiB | 3 | 0.8% |
| CellwrightDom | Rows=100000 | 1.531 s | 129.540 ms | 1.527 s | 674.465 MiB | 3 | 0.5% |
| ClosedXml | Rows=100000 | 3.740 s | 4.206 s | 3.625 s | 2,601.666 MiB | 3 | 6.2% |
| EpPlus | Rows=100000 | 1.816 s | 175.188 ms | 1.819 s | 2,875.613 MiB | 3 | 0.5% |

## SubscriptionLookupBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Indexed | Subscriptions=50000 | 17.879 ns | 1.675 ns | 18.023 ns | 0 B | 5 | 2.4% |
| Linear | Subscriptions=50000 | 32.454 µs | 448.962 ns | 32.470 µs | 0 B | 4 | 0.2% |

## WriteBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| CellwrightStreaming | Rows=100000 | 796.719 ms | 188.486 ms | 800.142 ms | 32.299 MiB | 3 | 1.3% |
| CellwrightDom | Rows=100000 | 862.265 ms | 182.845 ms | 859.012 ms | 78.413 MiB | 3 | 1.2% |
| ClosedXml | Rows=100000 | 2.935 s | 591.992 ms | 2.920 s | unavailable | 3 | 1.1% |
| EpPlus | Rows=100000 | 4.514 s | 3.599 s | 4.532 s | 2,142.097 MiB | 3 | 4.4% |

## XlsBenchmarks

| Method | Parameters | Mean | Error | Median | Allocated | N | CV |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| CellwrightRead | Rows=50000 | 32.277 ms | 92.026 ms | 29.574 ms | 23.861 MiB | 3 | 15.6% |
| CellwrightStreamRows | Rows=50000 | 45.383 ms | 75.034 ms | 44.247 ms | 22.766 MiB | 3 | 9.1% |
| ExcelDataReaderRead | Rows=50000 | 171.491 ms | 1.005 s | 188.931 ms | 96.127 MiB | 3 | 32.1% |
| CellwrightWrite | Rows=50000 | 32.050 ms | 13.682 ms | 31.841 ms | 10.605 MiB | 3 | 2.3% |

## Reproduce

Use a clean standalone public checkout at the source commit above, the pinned SDK, and the required fonts. Run each class in a separate process with a distinct artifact directory. This avoids shared generated-build cleanup between benchmark sessions.

```sh
dotnet restore benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --locked-mode
dotnet build benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj -c Release --no-restore
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.AggregateBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/AggregateBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.AutoFitBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/AutoFitBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.CopiedFormulaBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/CopiedFormulaBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.CopiedRangeCacheBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/CopiedRangeCacheBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.FormulaCalcBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/FormulaCalcBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.FormulaParseBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/FormulaParseBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.FormulaRecalcBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/FormulaRecalcBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.IncrementalCalcBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/IncrementalCalcBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.PdfBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/PdfBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.RangeEditBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/RangeEditBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.ReadBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/ReadBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.SubscriptionLookupBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/SubscriptionLookupBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.WriteBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/WriteBenchmarks"
dotnet run -c Release --project benchmarks/Cellwright.Benchmarks/Cellwright.Benchmarks.csproj --no-build -- --filter "Cellwright.Benchmarks.XlsBenchmarks.*" --exporters json --artifacts "BenchmarkDotNet.Artifacts/XlsBenchmarks"
```

For a new comparison, rerun the complete suite and retain the environment and raw reports.

## Earlier measurements

The [9 November report](https://github.com/WrightDocumentSuite/cellwright/blob/914d2697bfbe3fc0ba2080f105c02e68ded54931/docs/benchmarks.md) and [November snapshot](benchmark-results/2026-11-09.json) preserve the earlier hardware, versions and measurements.
