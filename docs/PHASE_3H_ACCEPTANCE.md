# Phase 3H — advanced data engineering acceptance (unreleased)

Phase 3G installed-package checks passed on both frameworks. Opt-in hierarchical JSON now rejects malformed UTF-16 property paths before writing JSON, avoiding ambiguous replacement-character keys. Valid supplementary Unicode is supported. Regression tests cover both engines, destination preservation, and case-insensitive leaf/object conflict detection before caller stream output. Existing typed extraction, worksheet limits, archive preflight, shared-string store bounds, schema warnings and staged publication remain unchanged.

Release gates: final CI and published v2.1.0 compatibility, review stacked PRs and choose a release version separately. Inspection is sample-based; typed delegates and custom converters are trusted code, not sandboxed. No exhaustive malformed-input fuzzing, fixed process-memory quota, formula evaluation or styled date inference is claimed. No new dependencies or package version changes.
