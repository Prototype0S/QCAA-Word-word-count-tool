---
name: gortex-1-dirs-lint
description: "Work in the . +1 dirs · lint area — 8 symbols across 2 files (85% cohesion)"
---

# . +1 dirs · lint

8 symbols | 2 files | 85% cohesion

## When to Use

Use this skill when working on files in:
- ``
- `tests/lint_bas.py`

## Key Files

| File | Symbols |
|------|---------|
| `` | rstrip, replace, append, pop, startswith, ... |
| `tests/lint_bas.py` | lint, path |

## Entry Points

- `tests/lint_bas.py::lint`

## Connected Communities

- **. +1 dirs · normalise** (3 cross-edges)
- **. +2 dirs** (2 cross-edges)

## How to Explore

```
analyze(operation:"communities", id:"community-3")
explore(operation:"context", task:"understand . +1 dirs · lint", format:"gcx")
relations(operation:"usages", target:{symbol:"tests/lint_bas.py::lint"}, format:"gcx")
```

_`format: "gcx"` returns the [GCX1 compact wire format](../../docs/wire-format.md) — round-trippable, ~27% fewer tokens than JSON. Drop it for JSON output; agents using `@gortex/wire` or the Go `github.com/gortexhq/gcx-go` package decode either._
