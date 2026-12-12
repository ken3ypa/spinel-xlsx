<div align="center">

<h1>spinel-xlsx</h1>

<p>Pure-Ruby Excel (.xlsx) reader, writer, and single-binary CLI for <a href="https://github.com/matz/spinel">Spinel</a> and CRuby 4.0.</p>

<p>
  <a href="https://github.com/matz/spinel"><img src="https://img.shields.io/badge/Spinel-CRuby%204.0-0f172a?style=for-the-badge" alt="Spinel and CRuby 4.0"></a>
  <img src="https://img.shields.io/badge/External%20deps-0-16a34a?style=for-the-badge" alt="Zero external dependencies">
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-475569?style=for-the-badge" alt="MIT License"></a>
</p>

<p>
  <a href="#install">Install</a> ·
  <a href="#quick-start">Quick start</a> ·
  <a href="#cli">CLI</a> ·
  <a href="#features">Features</a> ·
  <a href="#benchmarks">Benchmarks</a> ·
  <a href="#testing">Testing</a> ·
  <a href="CHANGELOG.md">Changelog</a>
</p>

</div>

spinel-xlsx implements ZIP archive handling, OOXML worksheet scanning, shared strings, styles, and date serial conversion using only Spinel's bundled zlib, date, time, csv, and json packages. The same Ruby source compiles to a native standalone binary under Spinel and runs unchanged on CRuby 4.0.

## Install

Add xlsx as a library dependency from git:

```sh
spin add xlsx --git https://github.com/ken3ypa/spinel-xlsx
```

Once published to spin-index:

```sh
spin add xlsx --version "~> 0.1"
```

Build and install the standalone CLI executable:

```sh
spin build
spin install
```

## Quick start

Write a workbook to disk or bytes:

```ruby
require "xlsx"

Xlsx.write("report.xlsx") do |wb|
  wb.add_sheet("Sales") do |s|
    s.add_row(["item", "qty", "date", "total"])
    s.add_row(["apple", 2, Date.new(2026, 12, 12), Xlsx.formula("=B2*100")])
    s.add_row(["orange", 5, Date.new(2026, 12, 13), 500])
  end
end
```

Read rows, hashes, and formulas:

```ruby
require "xlsx"

Xlsx.sheet_names("report.xlsx")
# => ["Sales"]

Xlsx.each_row("report.xlsx", "Sales") do |row|
  p row
end

Xlsx.each_hash("report.xlsx", "Sales", duplicate_headers: :first) do |record|
  p record
end

Xlsx.open("report.xlsx") do |reader|
  p reader.formulas("Sales")
  # => {"D2" => "B2*100"}
end
```

In-memory roundtrip works through Xlsx.to_bytes and Xlsx.open_bytes without touching the filesystem.

## CLI

Building the repository produces build/bin/xlsx (about 2.6 MB with no runtime dependencies).

| Command | Purpose |
|---|---|
| xlsx inspect FILE [--rows N] | Print date system, shared string count, sheet dimensions, formula/error counts, and row preview |
| xlsx diff A.xlsx B.xlsx [--sheet NAME] | Show added, removed, and changed sheets, cell values, and formulas (exits 1 on diff) |
| xlsx textconv FILE | Emit deterministic line-oriented sheet, cell, and formula output for git diff |
| xlsx convert FILE [--format csv\|json\|jsonl\|md] [--sheet NAME\|IDX] [--no-header] | Convert a worksheet to CSV, JSON, JSONL, or a Markdown table |
| xlsx audit FILE [--json] | Flag formula errors (#REF!, #DIV/0!, #N/A, etc.), integers above 2^53, mixed column types, and hidden sheets (exits 1 when issues exist) |

Configure git diff to use xlsx textconv:

```sh
git config diff.xlsx.textconv "xlsx textconv"
echo "*.xlsx diff=xlsx" >> .gitattributes
```

## Features

| Area | Details |
|---|---|
| ZIP engine | Pure-Ruby EOCD, Central Directory, and Local File Header reader/writer with STORED, raw DEFLATE, CRC32 verification, UTF-8 names, and ZIP comment support |
| Cell types | Shared strings (plain and rich text), inline strings, formula strings, integers, floats, booleans, error cells, and sparse row/column gaps |
| Escaping | XML entities and OOXML _xHHHH_ roundtrip escaping (preserves literal _x0041_, _x000D_, and carriage returns) |
| Dates and styles | Built-in Excel date formats, custom numFmt date detection (ignoring quoted literals), 1900 leap-year rule, and 1904 date system |
| Namespaces | Reads both unprefixed and namespace-prefixed OOXML worksheet tags |

## Benchmarks

10,000 rows x 10 columns (100,000 cells, mixed strings, integers, floats, and booleans) on Apple Silicon:

| Operation | CRuby 4.0.10 | Spinel | Speedup |
|---|---:|---:|---:|
| Write 100k cells to .xlsx bytes | 106.82 ms | 53.41 ms | 2.0x |
| Read 100k cells from .xlsx bytes | 369.81 ms | 65.86 ms | 5.6x |

Run the benchmark locally:

```sh
ruby -I . bench/benchmark.rb 10000 10
spinel -I . bench/benchmark.rb -o build/benchmark && ./build/benchmark 10000 10
```

## Testing

Run the suite under Spinel:

```sh
spin test
```

Run the same tests under CRuby 4.0:

```sh
for f in test/*_test.rb; do ruby -I . "$f"; done
```

Tested on Spinel 2026.11.29+4873 (4e3d1a2b4) and CRuby 4.0.10.

See [CONTRIBUTING.md](CONTRIBUTING.md) and [SECURITY.md](SECURITY.md) for contribution guidelines and security reporting.

## License

MIT. See [LICENSE](LICENSE).
