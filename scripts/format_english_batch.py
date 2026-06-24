from __future__ import annotations

import json
from pathlib import Path

import format_english_sample as english


def main() -> None:
    source_dir = Path("英语") / "英语"
    output_dir = Path("英语") / "英语处理"
    report_dir = output_dir / "_reports"
    report_dir.mkdir(parents=True, exist_ok=True)

    files = sorted(path for path in source_dir.glob("*.docx") if not path.name.startswith("~$"))
    results: list[dict] = []
    failures: list[dict] = []

    for source in files:
        output = output_dir / f"{source.stem}_formatted.docx"
        report = report_dir / f"{source.stem}_formatted_report.json"
        try:
            result = english.format_docx(source, output, report)
            results.append(result)
            print(
                f"OK {source.name} assigned={result['assigned_count']} "
                f"remaining={sum(result['remaining_answers'].values())}"
            )
        except Exception as exc:
            failures.append({"source": str(source), "error": str(exc)})
            print(f"FAIL {source.name}: {exc}")

    summary = {
        "processed": len(results),
        "failed": len(failures),
        "total": len(files),
        "failures": failures,
        "remaining_answers": [
            {
                "source": result["source"],
                "remaining_answers": result["remaining_answers"],
            }
            for result in results
            if result["remaining_answers"]
        ],
        "protected_decrease": [
            {
                "source": result["source"],
                "source_counts": result["source_counts"],
                "output_counts": result["output_counts"],
            }
            for result in results
            if any(
                result["output_counts"][key] < result["source_counts"][key]
                for key in ("tables", "drawings", "pict", "omath", "omath_para")
            )
        ],
    }
    summary_path = report_dir / "english_batch_summary.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"SUMMARY {summary_path}")
    print(f"processed={summary['processed']} failed={summary['failed']} total={summary['total']}")


if __name__ == "__main__":
    main()
