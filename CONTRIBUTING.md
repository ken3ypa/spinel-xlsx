# Contributing

## Principles

- Keep the library zero-external-C-dependency so it compiles cleanly with Spinel's bundled packages and runs unchanged on CRuby 4.0.
- Keep hot loops free of Spinel type widening (--warn-widen).
- Add parity tests for every new feature or bug fix.

## Running tests locally

```sh
spin test
for f in test/*_test.rb; do ruby -I . "$f"; done
spin build
```

## Pull request checklist

- All test/*_test.rb files pass under both spin test and CRuby 4.0.
- Any new test file includes a matching .expected file.
- README.md and CHANGELOG.md are updated when public API or CLI behavior changes.
