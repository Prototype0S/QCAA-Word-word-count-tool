---
name: gortex-2-dirs
description: "Work in the . +2 dirs area — 5 symbols across 3 files (63% cohesion)"
---

# . +2 dirs

5 symbols | 3 files | 63% cohesion

## When to Use

Use this skill when working on files in:
- ``
- `bench/make_bench_doc.py`
- `tests/lint_bas.py`

## Key Files

| File | Symbols |
|------|---------|
| `` | join |
| `bench/make_bench_doc.py` | n, sentence |
| `tests/lint_bas.py` | line, strip_strings |

## Entry Points

- `bench/make_bench_doc.py::sentence`
- `tests/lint_bas.py::strip_strings`

## Connected Communities

- **. +1 dirs · lint** (2 cross-edges)

## How to Explore

```
analyze(operation:"communities", id:"community-0")
explore(operation:"context", task:"understand . +2 dirs", format:"gcx")
relations(operation:"usages", target:{symbol:"bench/make_bench_doc.py::sentence"}, format:"gcx")
```

_`format: "gcx"` returns the [GCX1 compact wire format](../../docs/wire-format.md) — round-trippable, ~27% fewer tokens than JSON. Drop it for JSON output; agents using `@gortex/wire` or the Go `github.com/gortexhq/gcx-go` package decode either._
