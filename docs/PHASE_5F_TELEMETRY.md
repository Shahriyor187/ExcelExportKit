# Phase 5F — staged-file diagnostics (unreleased)

Subscribe to ActivitySource and Meter named ExcelExportKit. No telemetry SDK, exporter or network transport is installed. The excelexportkit.file span, operations counter and duration histogram cover calls entering SafeFileOutput.WriteAsync, including validation there, staging, publication and cleanup. Outcomes: success, failure, cancelled (OperationCanceledException with the supplied token requested). Duration is seconds; published bytes, known logical rows and invalid cells are counters. Unknown counts are omitted. Format is a finite built-in allowlist on successful summarized operations; otherwise unknown, including custom providers and failures. No paths, column names, values, custom format IDs, exception messages or stack traces. Throughput may be derived by consumers. Direct streams, rollover and failures before this boundary are not covered.

Observer exceptions are guarded at initialization, trace start, recording and disposal. In-process listeners remain trusted; they may consume time or alter ambient state, and lost observations are possible. Telemetry is not a durable audit log. No new dependencies or release. CI pending.

Layout-preserving conversions may have unknown row counts; those measurements are omitted. Both buffered and forward-only staged conversions use the same instrumentation boundary.

Initial CI: .NET 10 passed; .NET 8 received no operation measurements in the listener test. Trace and meter initialization are now independent, with explicit initialization timing. The listener test checks instrument discovery, healthy measurement delivery, then throwing-observer publication in the same subscription. Retry required; root cause not established.
