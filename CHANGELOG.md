# Changelog

All notable changes to this project are documented in this file.

The format follows Keep a Changelog and this project adheres to Semantic Versioning.

## [0.1.0] - 2026-12-12

### Added
- Pure-Ruby ZIP reader and writer over Spinel's bundled zlib (STORED, raw DEFLATE, CRC32 verification, UTF-8 filenames, ZIP comments).
- OOXML worksheet reader and writer supporting sharedStrings, rich text, inlineStr, formulas, error cells, sparse rows and columns, namespace-prefixed tags, and _xHHHH_ roundtrip escaping.
- Style parser with built-in and custom date format detection, 1900 leap-year handling, and 1904 date system support.
- Single-binary CLI (bin/xlsx.rb) with inspect, diff, textconv, convert (csv, json, jsonl, md), and audit subcommands.
- Parity test suite and CRuby vs Spinel benchmark.
