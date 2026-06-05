from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook

import build_exam_outputs


BASE_DIR = Path(__file__).resolve().parent
INPUT_XLSX = BASE_DIR / "Non_Duplicate_Exam_Questions.xlsx"
OUTPUT_HTML = BASE_DIR / "non_duplicate_exam_test.html"


def clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def load_questions() -> list[dict]:
    workbook = load_workbook(INPUT_XLSX, data_only=True)
    sheet = workbook["Non Duplicate Questions"]
    headers = [cell.value for cell in sheet[1]]
    questions = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        item = dict(zip(headers, row))
        questions.append(
            {
                "No": len(questions) + 1,
                "Source": clean_text(item.get("Source")),
                "Question": clean_text(item.get("Question")),
                "Choice A": clean_text(item.get("Choice A")),
                "Choice B": clean_text(item.get("Choice B")),
                "Choice C": clean_text(item.get("Choice C")),
                "Choice D": clean_text(item.get("Choice D")),
                "Choice E": clean_text(item.get("Choice E")),
                "Choice F": clean_text(item.get("Choice F")),
                "Answer": clean_text(item.get("Answer")).upper()[:1],
                "Reason": clean_text(item.get("Reason")),
            }
        )
    return questions


def main() -> None:
    questions = load_questions()
    build_exam_outputs.OUTPUT_HTML = OUTPUT_HTML
    build_exam_outputs.FILES = [(INPUT_XLSX.name, "Non Duplicate Exam")]
    build_exam_outputs.build_html(questions)
    print(
        json.dumps(
            {
                "questions": len(questions),
                "source": str(INPUT_XLSX),
                "html": str(OUTPUT_HTML),
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
