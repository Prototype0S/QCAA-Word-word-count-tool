---
name: gortex-edge-cases
description: "Work in the edge-cases area — 3 symbols across 1 files (100% cohesion)"
---

# edge-cases

3 symbols | 1 files | 100% cohesion

## When to Use

Use this skill when working on files in:
- `tests/edge-cases/make_edge.py`

## Key Files

| File | Symbols |
|------|---------|
| `tests/edge-cases/make_edge.py` | name, doc, save |

## How to Explore

```
analyze(operation:"communities", id:"community-2")
explore(operation:"context", task:"understand edge-cases", format:"gcx")
```

_`format: "gcx"` returns the [GCX1 compact wire format](../../docs/wire-format.md) — round-trippable, ~27% fewer tokens than JSON. Drop it for JSON output; agents using `@gortex/wire` or the Go `github.com/gortexhq/gcx-go` package decode either._
