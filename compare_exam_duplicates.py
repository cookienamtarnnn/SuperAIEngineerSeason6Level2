from __future__ import annotations

import json
import re
import unicodedata
from urllib.request import urlopen
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo


BASE_DIR = Path(__file__).resolve().parent
LOCAL_XLSX = BASE_DIR / "Merged_Exam_Questions.xlsx"
WEB_HTML = BASE_DIR / "superai_exam_485q_source.html"
OUTPUT_XLSX = BASE_DIR / "Non_Duplicate_Exam_Questions.xlsx"
SIMILARITY_THRESHOLD = 0.92
WEB_URL = "https://superai-exam-485q.netlify.app/"

HEADERS = [
    "No",
    "Source",
    "Question",
    "Choice A",
    "Choice B",
    "Choice C",
    "Choice D",
    "Choice E",
    "Choice F",
    "Answer",
    "Reason",
    "Closest Website Similarity",
    "Closest Website Choice Overlap",
    "Closest Website ID",
    "Closest Website Question",
]


def clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_question(text: str) -> str:
    text = unicodedata.normalize("NFKC", clean_text(text)).lower()
    text = text.replace("“", '"').replace("”", '"').replace("’", "'")
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"[\"'`´.,;:!?()\[\]{}<>|/\\_\-–—=+*&^%$#@~]", "", text)
    return text


def normalize_choice(text: str) -> str:
    return normalize_question(text)


def extract_web_questions() -> list[dict]:
    if WEB_HTML.exists():
        html = WEB_HTML.read_text(encoding="utf-8")
    else:
        with urlopen(WEB_URL, timeout=30) as response:
            html = response.read().decode("utf-8")
    match = re.search(r"const\s+QUESTIONS\s*=\s*(\[.*?\]);\s*const\s+LS", html, re.S)
    if not match:
        raise RuntimeError("Could not find QUESTIONS array in website HTML.")
    return json.loads(match.group(1))


def load_local_questions() -> list[dict]:
    workbook = load_workbook(LOCAL_XLSX, data_only=True)
    sheet = workbook["Merged Questions"]
    rows = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        item = dict(zip(HEADERS[:11], row[:11]))
        item = {key: clean_text(value) for key, value in item.items()}
        rows.append(item)
    return rows


def similarity_score(left: str, right: str) -> float:
    matcher = SequenceMatcher(None, left, right)
    ratio = matcher.ratio()
    shorter = min(len(left), len(right))
    longest = max((block.size for block in matcher.get_matching_blocks()), default=0)
    contained = longest / shorter if shorter >= 20 else 0
    return max(ratio, contained)


def choice_overlap(local_choices: set[str], web_choices: set[str]) -> float:
    if not local_choices or not web_choices:
        return 0.0
    return len(local_choices & web_choices) / min(len(local_choices), len(web_choices))


def is_duplicate(question_score: float, overlap: float) -> bool:
    return question_score >= 0.89 or (question_score >= 0.84 and overlap >= 0.75)


def best_match(
    local_norm: str,
    local_choices: set[str],
    web_norms: list[tuple[int, str, str, set[str]]],
) -> tuple[float, float, int, str]:
    best_score = 0.0
    best_overlap = 0.0
    best_rank = 0.0
    best_id = -1
    best_question = ""
    for web_id, web_question, web_norm, web_choices in web_norms:
        if not web_norm:
            continue
        if local_norm == web_norm:
            return 1.0, choice_overlap(local_choices, web_choices), web_id, web_question
        score = similarity_score(local_norm, web_norm)
        overlap = choice_overlap(local_choices, web_choices)
        rank = score + (overlap * 0.08)
        if rank > best_rank:
            best_rank = rank
            best_score = score
            best_overlap = overlap
            best_id = web_id
            best_question = web_question
    return best_score, best_overlap, best_id, best_question


def write_output(rows: list[dict]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Non Duplicate Questions"
    sheet.append(HEADERS)
    for idx, item in enumerate(rows, start=1):
        sheet.append(
            [
                idx,
                item["Source"],
                item["Question"],
                item["Choice A"],
                item["Choice B"],
                item["Choice C"],
                item["Choice D"],
                item["Choice E"],
                item["Choice F"],
                item["Answer"],
                item["Reason"],
                item["Closest Website Similarity"],
                item["Closest Website Choice Overlap"],
                item["Closest Website ID"],
                item["Closest Website Question"],
            ]
        )

    header_fill = PatternFill("solid", fgColor="155E75")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = {
        "A": 8,
        "B": 22,
        "C": 68,
        "D": 34,
        "E": 34,
        "F": 34,
        "G": 34,
        "H": 34,
        "I": 34,
        "J": 10,
        "K": 72,
        "L": 16,
        "M": 16,
        "N": 16,
        "O": 72,
    }
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cell in list(sheet["L"][1:]) + list(sheet["M"][1:]):
        cell.number_format = "0.0%"

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    table = Table(displayName="NonDuplicateExamQuestions", ref=sheet.dimensions)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium4",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    sheet.add_table(table)
    workbook.save(OUTPUT_XLSX)


def main() -> None:
    web_questions = extract_web_questions()
    local_questions = load_local_questions()
    web_norms = [
        (
            int(q.get("id", idx)) + 1,
            clean_text(q.get("q", "")),
            normalize_question(q.get("q", "")),
            {normalize_choice(opt) for opt in q.get("opts", []) if normalize_choice(opt)},
        )
        for idx, q in enumerate(web_questions)
    ]

    non_duplicates = []
    duplicates = []
    for item in local_questions:
        local_norm = normalize_question(item["Question"])
        local_choices = {
            normalize_choice(item.get(f"Choice {letter}", ""))
            for letter in "ABCDEF"
            if normalize_choice(item.get(f"Choice {letter}", ""))
        }
        score, overlap, web_id, web_question = best_match(local_norm, local_choices, web_norms)
        result = {
            **item,
            "Closest Website Similarity": score,
            "Closest Website Choice Overlap": overlap,
            "Closest Website ID": web_id if web_id >= 0 else "",
            "Closest Website Question": web_question,
        }
        if is_duplicate(score, overlap):
            duplicates.append(result)
        else:
            non_duplicates.append(result)

    write_output(non_duplicates)
    print(
        json.dumps(
            {
                "local_questions": len(local_questions),
                "website_questions": len(web_questions),
                "duplicate_rule": "question>=0.89 OR question>=0.84 with choice_overlap>=0.75",
                "duplicates": len(duplicates),
                "non_duplicates": len(non_duplicates),
                "output": str(OUTPUT_XLSX),
                "duplicate_samples": [
                    {
                        "local_no": item["No"],
                        "score": round(item["Closest Website Similarity"], 4),
                        "website_id": item["Closest Website ID"],
                        "question": item["Question"][:80],
                    }
                    for item in duplicates[:5]
                ],
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
