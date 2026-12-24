# About this build

This documentation was built on **2026-12-24 05:02 UTC** from commit b0330a7 on branch master, for **msword 0.0.11** (from pyproject.toml).

#### WARNING
The documentation and the package may be misaligned:

- The documented version (0.0.11) is behind the latest release on PyPI (0.0.12): `pip install msword` gives newer code than these docs describe.

## Source

|                     |                                          |
|---------------------|------------------------------------------|
| Commit              | b0330a74bcdd33508c84c425e7b12c4ae687a336 |
| Branch              | master                                   |
| Tags at this commit | none                                     |
| Working tree        | clean                                    |
| Remote              | https://github.com/thorwhalen/msword     |

## Continuous integration

|              |                                                                               |
|--------------|-------------------------------------------------------------------------------|
| Repository   | thorwhalen/msword                                                             |
| Run          | 51513886576                                                                   |
| Ref          | refs/heads/master                                                             |
| Event commit | b0330a74bcdd33508c84c425e7b12c4ae687a336 (in the history of the built commit) |

## Tools

|          |         |
|----------|---------|
| epythet  | 0.2.32  |
| Sphinx   | 9.1.1   |
| docutils | 0.22.4  |
| Python   | 3.12.16 |

## Configuration as resolved

|               |                           |
|---------------|---------------------------|
| theme         | auto (Sphinx theme furo)  |
| accent        | #23691d                   |
| api_generator | autosummary               |
| ignore        | tests/, scrap/, examples/ |
| agent_outputs | true                      |
| aggregates    | md                        |
| ai_artifacts  | true                      |

## Package on PyPI

Latest release: 0.0.12, newer than the documented version (0.0.11).

## Reproduce

```bash
git clone https://github.com/thorwhalen/msword && cd msword
git checkout b0330a74bcdd33508c84c425e7b12c4ae687a336
pip install "epythet==0.2.32"
epythet quickstart . --ignore tests/ scrap/ examples/
```

The same data, for machines: build_info.json (schema version 1).
