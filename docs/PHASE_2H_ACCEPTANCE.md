# Phase 2H — streaming acceptance (unreleased)

Raw reader preflight rejects case-insensitive duplicate ZIP entry names. Malformed or absent shared-string indexes fail rather than becoming blank cells. Out-of-range unsigned row indexes produce a controlled InvalidDataException. Added regression cases for these failures and store cleanup. Existing conversion tests verify logical-cell caps, sparse rows, schema and formula protection, and preservation of existing destinations.

Initial 100,000-row CI benchmark (run 46707283223, one trial): CSV buffered 3196.94 ms / 432017408 peak RSS bytes, streaming 2825.46 ms / 110256128; TSV buffered 3197.05 ms / 432435200, streaming 2563.36 ms / 110202880; JSON buffered 3620.12 ms / 367222784, streaming 2925.91 ms / 113057792. These are single-run observations, not guaranteed performance improvements.

Release gates: latest CI and benchmark validation, compatibility checks, review of stacked PRs, and separate release version selection. The reader still materializes one row or shared-string item before checking some limits, and preflight/SDK parsing is synchronous. No claim of fixed process-memory ceiling, exhaustive hostile ZIP/XML fuzzing, exact display formatting or formula evaluation. Temporary storage and output budgets are independent. Caller-controlled storage is required.
