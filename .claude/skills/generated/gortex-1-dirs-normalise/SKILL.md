---
name: gortex-1-dirs-normalise
description: "Work in the . +1 dirs · normalise area — 6 symbols across 2 files (65% cohesion)"
---

# . +1 dirs · normalise

6 symbols | 2 files | 65% cohesion

## When to Use

Use this skill when working on files in:
- ``
- `scripts/check_version.py`

## Key Files

| File | Symbols |
|------|---------|
| `` | split, lstrip, strip |
| `scripts/check_version.py` | main, text, normalise |

## Entry Points

- `scripts/check_version.py::main`
- `scripts/check_version.py::normalise`

## Connected Communities

- **. +1 dirs · lint** (2 cross-edges)

## How to Explore

```
analyze(operation:"communities", id:"community-1")
explore(operation:"context", task:"understand . +1 dirs · normalise", format:"gcx")
relations(operation:"usages", target:{symbol:"scripts/check_version.py::main"}, format:"gcx")
```

_`format: "gcx"` returns the [GCX1 compact wire format](../../docs/wire-format.md) — round-trippable, ~27% fewer tokens than JSON. Drop it for JSON output; agents using `@gortex/wire` or the Go `github.com/gortexhq/gcx-go` package decode either._
