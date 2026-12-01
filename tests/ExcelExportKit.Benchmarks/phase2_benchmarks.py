#!/usr/bin/env python3
"""Compare the two conversion engines in isolated processes on one raw-value fixture."""
import argparse
import csv
import json
import pathlib
import statistics
import subprocess
import tempfile

def main():
    p = argparse.ArgumentParser()
    p.add_argument("--dll", type=pathlib.Path, required=True)
    p.add_argument("--rows", type=int, choices=[1000, 10000, 100000], required=True)
    p.add_argument("--repeats", type=int, choices=range(1, 6), default=3)
    p.add_argument("--output", type=pathlib.Path, required=True)
    a = p.parse_args()
    def worker(*args):
        r = subprocess.run(["dotnet", str(a.dll.resolve()), "--phase2", *args], check=True, capture_output=True, text=True, timeout=600)
        return json.loads(r.stdout.strip())
    report = {"rows": a.rows, "repeats": a.repeats, "methodology": "Identical raw-value workbook, separate process per conversion, small warmup. Safe publication included in time. Peak RSS includes startup and warmup; verification and fixture generation are separate. No styled date comparison.", "results": {}}
    a.output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="excel-phase2-") as tmp:
        root = pathlib.Path(tmp)
        fixture = root / "input.xlsx"
        report["fixtureBytes"] = worker("generate", str(a.rows), str(fixture))["bytes"]
        for fmt in ("csv", "tsv", "json"):
            for engine in ("buffered", "streaming"):
                samples = []
                for trial in range(a.repeats):
                    output = root / f"{engine}-{fmt}-{trial}"
                    sample = worker("measure", engine, fmt, str(a.rows), str(fixture), str(output))
                    assert sample["outputBytes"] == output.stat().st_size
                    with output.open(encoding="utf-8", newline="") as f:
                        if fmt == "json":
                            records = json.load(f)
                            assert len(records) == a.rows
                            it = ([r[k] for k in ("Id", "Name", "Score", "Active")] for r in records)
                        else:
                            it = csv.reader(f, delimiter="," if fmt == "csv" else "\t", strict=True)
                            assert next(it) == ["Id", "Name", "Score", "Active"]
                        for i in range(a.rows):
                            row = next(it)
                            assert len(row) == 4 and int(row[0]) == i
                            assert row[1] == f"Student {i}" and int(row[2]) == 800 + i % 800
                            assert str(row[3]).lower() == str(i % 2 == 0).lower(), row
                        assert next(it, None) is None
                    sample["verified"] = True
                    samples.append(sample)
                    output.unlink()
                report["results"][f"{engine}-{fmt}"] = {"samples": samples, "medians": {k: statistics.median(s[k] for s in samples) for k in ("elapsedMs", "rowsPerSecond", "allocatedBytes", "peakWorkingSetBytes", "outputBytes")}}
                a.output.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(report, indent=2))

if __name__ == "__main__":
    main()
