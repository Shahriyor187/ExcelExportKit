# Phase 6H — final acceptance and release readiness

| Gate | Earlier verified evidence | Final revision requirement |
| --- | --- | --- |
| Core tests, package install, diagnostics, examples, API compatibility and advisory audit | [CI](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47300321707) | Pass again |
| Stress and endurance | [3M records](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47300321590) | Pass again |
| Seeded fuzz and adversarial acceptance | Core CI | Pass again |
| Cross-package pipeline | [Integration](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47300321518) | Verify current candidate pair, pinned DataExport deabc2f02f1e3bb11324bfc6ebad02f03e1607e3 |
| Published-release comparison | [6M records](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47296395954) | Review current ratios |
| Scoped AOT/trimming, independent rendering, PDF visual and Phase 2/5 benchmarks | Earlier phase workflows | Re-run on final branch |

## Release procedure (not authorized)

1. Review exact-SHA runs, dependency audit, benchmark flags and rendering artifacts, including visual differences. Run representative real-world workbooks and verify target deployment controls.
2. Obtain explicit integration approval. Review and merge stacked PRs #37–#42 in order, retargeting safely and checking that no changes are lost.
3. Approve release version separately (proposed 2.2.0). Stage version, README release labels, release notes and cross-package pins together. Revalidate on exact versioned merge commits. Never reuse published 2.1.0.
4. Review nupkg/snupkg contents, analyzer and runtime dependency isolation, hashes, API compatibility and package-only cross integration. Review all pending evidence before publication.
5. Obtain explicit publication approval. Manually dispatch the guarded master-only publish workflow with matching version and confirmation. Verify public NuGet listing before matching GitHub tag/release.

## Known limits

Raw extraction and buffered formatting differ; no general-purpose malware scanner, sandbox, exact Office print fidelity, universal memory guarantee or full-library AOT promise. Use trusted providers/fonts, private paths, host-level isolation, resource quotas and authorization. Output limits do not bound every renderer scratch allocation. Synthetic benchmarks do not establish production capacity. Real workbook and deployment review, final exact-version checks, merge and publication remain pending.
