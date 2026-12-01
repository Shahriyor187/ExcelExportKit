# Phase 1 acceptance checklist (development branch)

New end-to-end tests cover a 10,000-row invalid worksheet with capped warnings, concurrent conversions sharing a caller report, mapping mutation inside a converter, mid-operation cancellation and callback exceptions, and formula protection after transformation. Safe-file conversion snapshots mapping lists and mapping cultures. Sources and delegates remain caller-owned.

Release gates: latest CI on .NET 8 and .NET 10, package compatibility, cross-package validation and PDF visual regression must pass before merge. Compare published 2.1.0 compatibility when selecting the next package version (current baseline is 2.0.0). Do not publish until the version and release notes are approved.

Limits: no claim of fuzzing, mutation coverage, exact Excel print fidelity, process-wide resource quotas or crash durability. PDF/DOCX scratch rendering remains outside the staging budget. Styled/print-layout PDFs do not support projection. Workbook reading remains buffered. No shared package dependency. Phase 2 covers forward-only XLSX extraction.

Additional gate: CI packs a temporary 2.2.0-preview.1 candidate against published 2.1.0 for API compatibility, without publishing or changing project version. Packed consumer exercises projection, schema filtering, masking, summaries and size-limit failure preservation on both frameworks.
