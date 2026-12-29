# Benchmarks and smoke checks

`bench.py` needs only Python 3 (standard library) and a built `fang` binary.
Fixtures are generated programmatically with fixed seeds at run time, so no
binary test files are committed and every run measures the same inputs.

```sh
blood build --release --lto thin --opt 3 -o fang

# Edge-case CLI behaviour: overflow flags, byte budgets, encodings,
# empty/corrupt inputs. Exits non-zero on any failure. Runs in CI.
python3 benchmarks/bench.py smoke --binary ./fang

# End-to-end timings: process start, file read, extraction, render, stdout.
python3 benchmarks/bench.py bench --binary ./fang
python3 benchmarks/bench.py bench --binary ./fang --samples 5 --warmup 1
python3 benchmarks/bench.py bench --binary ./fang --workdir benchmarks/work --json-out results.json
```

## Workloads

| Fixture | Generated as | Command timed |
|---|---|---|
| `lecture.pdf` | 30-page text PDF, FlateDecode streams | `--json` |
| `deck.pptx` | 60 slides | `--json` |
| `report.docx` | 200 paragraphs | Markdown (default) |
| `prices.xlsx` | 20,000 rows, shared strings | `--csv` |
| `big.csv` | 100,000 rows | Markdown (default) |

Each workload is run `--warmup` times (discarded), then `--samples` times;
the median and minimum wall time are reported. Use `--json-out` to save every
sample for before/after comparisons on the same machine. Prefer the minimum
or a high sample count on a loaded machine.

Example output (4-core x86_64 dev box under load; rerun on your own machine):

```text
lecture.pdf --json           in     17 KiB out      23 KiB  median      8.0 ms  min      1.9 ms
deck.pptx --json             in     17 KiB out      13 KiB  median     20.7 ms  min      9.0 ms
report.docx                  in      3 KiB out      14 KiB  median      4.8 ms  min      2.2 ms
prices.xlsx --csv            in    286 KiB out     503 KiB  median     61.4 ms  min     33.3 ms
big.csv                      in   2451 KiB out    3212 KiB  median    123.9 ms  min     86.9 ms
```

## Smoke checks

`smoke` verifies the behaviour the Blood test suite cannot see from inside
the process: exit codes, stderr text, stdin handling and `--max-bytes`
parsing. It covers overflowing and boundary `--max-bytes` values, CSV/TXT
byte budgets, UTF-16LE/BE (with BOM) and Windows-1252 input over stdin,
empty and corrupt files, an XLSX shared-string index with 26 digits, a PPTX
slide entry whose number overflows `u64`, an oversized PPTX aggregate, an
unwritable `-o` path, and a DOCX with an unknown `&xxe;` entity. No check
may print a runtime trap.
