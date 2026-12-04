# Phase 1B — bounded staging output

The opt-in safe-file APIs now wrap the private staging file when maxOutputBytes is supplied. All synchronous and asynchronous writes, WriteByte and SetLength are checked before any growth; seek-and-overwrite is supported without double counting bytes. A failed budget check is sticky, so a renderer cannot swallow it and publish a truncated file. The final size check remains as defense in depth.

The cap is logical file length, not total writes, process RAM, CPU time, filesystem allocation, or scratch disk usage. Buffered writers may do substantial work before writing; ZIP finalization may fail late. PDF/DOCX renderers still create a separate intermediate file before copying into the bounded stage; this intermediate file is not capped. Workbook loading and selected rows are still buffered. Existing workbook-input limits remain in place.

All legacy APIs remain unchanged. Use worker isolation and operating-system quotas for hard process-wide limits.
