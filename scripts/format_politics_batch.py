from __future__ import annotations

import json
from pathlib import Path

from format_math_batch import format_docx


def main() -> int:
    root = Path(__file__).resolve().parents[1]
    source_dir = root / "\u653f\u6cbb" / "\u653f\u6cbb"
    output_dir = root / "\u653f\u6cbb" / "\u653f\u6cbb\u5904\u7406"
    reports_dir = output_dir / "_reports"
    output_dir.mkdir(parents=True, exist_ok=True)
    reports_dir.mkdir(parents=True, exist_ok=True)

    files = sorted(source_dir.glob("*.docx"))
    summary = {
        "source_dir": str(source_dir),
        "output_dir": str(output_dir),
        "total_files": len(files),
        "processed": 0,
        "failed": 0,
        "files": [],
    }

    for source in files:
        output = output_dir / f"{source.stem}_formatted.docx"
        report_path = reports_dir / f"{source.stem}_formatted_report.json"
        try:
            report = format_docx(source, output, report_path)
            summary["processed"] += 1
            summary["files"].append(
                {
                    "file": source.name,
                    "status": "ok",
                    "output": str(output),
                    "report": str(report_path),
                    "question_count": report["question_count"],
                    "answer_block_count": report["answer_block_count"],
                    "unmatched_answer_blocks": report["unmatched_answer_blocks"],
                    "answer_preface_count": len(report["answer_preface_elements"]),
                    "source_counts": report["source_counts"],
                    "output_counts": report["output_counts"],
                }
            )
            print(f"OK {source.name} questions={report['question_count']} answers={report['answer_block_count']}")
        except Exception as exc:
            summary["failed"] += 1
            summary["files"].append({"file": source.name, "status": "failed", "error": str(exc)})
            print(f"FAIL {source.name}: {exc}")

    summary_path = reports_dir / "politics_batch_summary.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"SUMMARY {summary_path}")
    print(f"processed={summary['processed']} failed={summary['failed']} total={summary['total_files']}")
    return 0 if summary["failed"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
