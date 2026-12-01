# Phase 1D — value policies

Optional properties on ExcelColumnMapping apply to data cells, not headers. Order: normalize DBNull, invoke trusted synchronous ValueConverter once (including null), substitute NullText, convert TimeZone, then apply Format/Culture. No policy retains prior behavior. Explicit Format or Culture produces text even in typed JSON. Default formatting is invariant. TimeZone requires UTC DateTime or DateTimeOffset; Excel dates lack source timezone information, so specify the source zone in a converter. Formula protection occurs after transformation. Converter exceptions propagate; use staged file APIs to preserve destinations. Do not mutate options, inputs or outputs inside callbacks. Masking covers only the selected output cell, not source files or logs.

Supported in table CSV/TSV/JSON/plain PDF/DOCX; styled and print-layout PDFs continue to reject mapping. Active policies read native numeric/boolean/date/timespan values or formatted text for other cells, then derive both display and typed representations from one transformation. SkipEmptyRows evaluates transformed display values.

Example: new ExcelColumnMapping(SourceHeader: "Email") { ValueConverter = _ => "[redacted]" }.
