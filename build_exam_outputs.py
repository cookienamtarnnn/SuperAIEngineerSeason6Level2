from __future__ import annotations

import html
import json
import re
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo


BASE_DIR = Path(__file__).resolve().parent
FILES = [
    ("SuperAI_Exam_100Q_Reviewed.xlsx", "SuperAI Reviewed"),
    ("Unit1_Answer_Key.xlsx", "Unit 1 Answer Key"),
    ("ข้อสอบปีเก่า.xlsx", "Old Exam"),
]
OUTPUT_XLSX = BASE_DIR / "Merged_Exam_Questions.xlsx"
OUTPUT_HTML = BASE_DIR / "interactive_exam_test.html"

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
]


def clean_text(value):
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return text


def clean_choice(value):
    text = clean_text(value)
    return "" if text in {"-", "–", "—"} else text


def answer_letter(value):
    text = clean_text(value).upper()
    match = re.search(r"\b([A-F])\b", text)
    if match:
        return match.group(1)
    match = re.match(r"([A-F])", text)
    return match.group(1) if match else text[:1]


def header_map(row):
    mapped = {}
    for idx, cell in enumerate(row, start=1):
        key = clean_text(cell.value).lower()
        if key:
            mapped[key] = idx
    return mapped


def get(row, mapping, *names):
    for name in names:
        idx = mapping.get(name.lower())
        if idx:
            return row[idx - 1].value
    return None


def read_questions(path: Path, source: str):
    workbook = load_workbook(path, data_only=True)
    rows_out = []
    for sheet in workbook.worksheets:
        rows = list(sheet.iter_rows())
        if not rows:
            continue
        mapping = header_map(rows[0])
        if not mapping:
            continue
        for row in rows[1:]:
            question = clean_text(get(row, mapping, "Question", "Question (Thai)"))
            if not question:
                continue
            source_label = source if len(workbook.worksheets) == 1 else f"{source} - {sheet.title}"
            reason = clean_text(
                get(row, mapping, "AI Reason", "My Reason", "Reason", "Justification")
            )
            if not reason:
                reason = clean_text(get(row, mapping, "Reason", "Justification"))
            rows_out.append(
                {
                    "No": len(rows_out) + 1,
                    "Source": source_label,
                    "Question": question,
                    "Choice A": clean_choice(get(row, mapping, "Choice A", "A", "Choice a")),
                    "Choice B": clean_choice(get(row, mapping, "Choice B", "B", "Choice b")),
                    "Choice C": clean_choice(get(row, mapping, "Choice C", "C", "Choice c")),
                    "Choice D": clean_choice(get(row, mapping, "Choice D", "D", "Choice d")),
                    "Choice E": clean_choice(get(row, mapping, "Choice E", "E", "Choice e")),
                    "Choice F": clean_choice(get(row, mapping, "Choice F", "F", "Choice f")),
                    "Answer": answer_letter(
                        get(
                            row,
                            mapping,
                            "AI Reviewed Answer",
                            "My Answer",
                            "Correct Answer",
                            "Answer",
                            "answer",
                        )
                    ),
                    "Reason": reason,
                }
            )
    return rows_out


def write_workbook(questions):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Merged Questions"
    sheet.append(HEADERS)
    for idx, item in enumerate(questions, start=1):
        sheet.append([idx, *[item[h] for h in HEADERS[1:]]])

    header_fill = PatternFill("solid", fgColor="1F4E79")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = {
        "A": 8,
        "B": 22,
        "C": 68,
        "D": 36,
        "E": 36,
        "F": 36,
        "G": 36,
        "H": 36,
        "I": 36,
        "J": 10,
        "K": 72,
    }
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    table = Table(displayName="MergedExamQuestions", ref=sheet.dimensions)
    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    table.tableStyleInfo = style
    sheet.add_table(table)
    workbook.save(OUTPUT_XLSX)


def build_html(questions):
    payload = []
    for idx, item in enumerate(questions, start=1):
        choices = []
        for letter in "ABCDEF":
            text = item.get(f"Choice {letter}", "")
            if text:
                choices.append({"letter": letter, "text": text})
        payload.append(
            {
                "id": idx,
                "source": item["Source"],
                "question": item["Question"],
                "choices": choices,
                "answer": item["Answer"],
                "reason": item["Reason"],
            }
        )

    data_json = json.dumps(payload, ensure_ascii=False)
    page = f"""<!doctype html>
<html lang="th">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Interactive Exam Test</title>
  <style>
    :root {{
      color-scheme: light;
      --bg: #f4f7fb;
      --ink: #172033;
      --muted: #637083;
      --line: #d9e2ef;
      --panel: #ffffff;
      --accent: #1167b1;
      --accent-dark: #0b4f8a;
      --good: #0f8a4b;
      --bad: #c83333;
      --warn: #b06a00;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      color: var(--ink);
      background: var(--bg);
    }}
    header {{
      background: #ffffff;
      border-bottom: 1px solid var(--line);
      position: sticky;
      top: 0;
      z-index: 10;
    }}
    .wrap {{
      width: min(1180px, calc(100vw - 32px));
      margin: 0 auto;
    }}
    .topbar {{
      min-height: 76px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
    }}
    h1 {{
      font-size: 24px;
      line-height: 1.15;
      margin: 0;
      letter-spacing: 0;
    }}
    .subtitle {{
      margin: 6px 0 0;
      color: var(--muted);
      font-size: 14px;
    }}
    .stats {{
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
      justify-content: flex-end;
    }}
    .pill {{
      min-width: 96px;
      padding: 9px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #f9fbfe;
      font-size: 13px;
      text-align: center;
    }}
    .pill strong {{
      display: block;
      font-size: 18px;
      line-height: 1.1;
      color: var(--ink);
    }}
    main {{
      padding: 22px 0 34px;
    }}
    .controls {{
      display: grid;
      grid-template-columns: minmax(180px, 1fr) minmax(150px, 220px) minmax(150px, 220px) auto auto auto;
      gap: 10px;
      align-items: center;
      margin-bottom: 16px;
    }}
    input, select, button {{
      min-height: 42px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #ffffff;
      color: var(--ink);
      font: inherit;
    }}
    input, select {{
      padding: 0 12px;
    }}
    button {{
      padding: 0 14px;
      cursor: pointer;
      font-weight: 650;
    }}
    button.primary {{
      background: var(--accent);
      color: white;
      border-color: var(--accent);
    }}
    button.primary:hover {{ background: var(--accent-dark); }}
    button:disabled {{
      opacity: .55;
      cursor: not-allowed;
    }}
    .view-toggle {{
      display: inline-flex;
      min-height: 42px;
      padding: 3px;
      gap: 3px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #ffffff;
      align-items: center;
    }}
    .view-toggle button {{
      min-height: 34px;
      border: 0;
      border-radius: 6px;
      padding: 0 10px;
      color: var(--muted);
      background: transparent;
    }}
    .view-toggle button.active {{
      color: #ffffff;
      background: var(--accent);
    }}
    .layout {{
      display: grid;
      grid-template-columns: 270px minmax(0, 1fr);
      gap: 18px;
    }}
    aside {{
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 12px;
      align-self: start;
      position: sticky;
      top: 98px;
      max-height: calc(100vh - 118px);
      overflow: auto;
    }}
    .navgrid {{
      display: grid;
      grid-template-columns: repeat(5, 1fr);
      gap: 6px;
    }}
    .qnav {{
      aspect-ratio: 1;
      padding: 0;
      border-radius: 7px;
      font-size: 13px;
      font-weight: 700;
    }}
    .qnav.current {{ outline: 2px solid var(--accent); outline-offset: 1px; }}
    .qnav.answered {{ background: #e9f4ff; border-color: #acd2f4; }}
    .qnav.correct {{ background: #e8f7ef; border-color: #96d7b3; color: var(--good); }}
    .qnav.wrong {{ background: #fff0f0; border-color: #e8a6a6; color: var(--bad); }}
    .exam {{
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 22px;
      min-height: 560px;
    }}
    .question-list {{
      display: grid;
      gap: 16px;
    }}
    .question-card {{
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #ffffff;
      padding: 16px;
    }}
    .question-card.active {{
      border-color: #9bc7eb;
      box-shadow: 0 0 0 2px #e8f4ff;
    }}
    .source {{
      color: var(--muted);
      font-size: 14px;
      margin-bottom: 10px;
    }}
    .question {{
      font-size: 21px;
      line-height: 1.55;
      margin: 0 0 18px;
      white-space: pre-wrap;
    }}
    .choices {{
      display: grid;
      gap: 10px;
      margin-bottom: 18px;
    }}
    .missing-choices {{
      border: 1px dashed var(--line);
      border-radius: 8px;
      padding: 14px;
      color: var(--muted);
      background: #fbfdff;
      line-height: 1.5;
    }}
    .choice {{
      width: 100%;
      min-height: 54px;
      display: grid;
      grid-template-columns: 38px minmax(0, 1fr);
      gap: 12px;
      align-items: start;
      text-align: left;
      padding: 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #ffffff;
      font-weight: 500;
      line-height: 1.45;
    }}
    .choice .letter {{
      width: 30px;
      height: 30px;
      display: inline-grid;
      place-items: center;
      border-radius: 50%;
      background: #eef4fb;
      font-weight: 800;
      color: var(--accent);
      flex: none;
    }}
    .choice.selected {{ border-color: var(--accent); background: #f1f8ff; }}
    .choice.correct {{ border-color: #67bd8d; background: #eaf8f0; }}
    .choice.wrong {{ border-color: #df8b8b; background: #fff2f2; }}
    .feedback {{
      display: none;
      border-radius: 8px;
      border: 1px solid var(--line);
      padding: 14px;
      background: #fbfdff;
      line-height: 1.55;
      white-space: pre-wrap;
    }}
    .feedback.show {{ display: block; }}
    .feedback.good {{ border-color: #8bd1a9; background: #effaf4; }}
    .feedback.bad {{ border-color: #eba2a2; background: #fff5f5; }}
    .actions {{
      display: flex;
      gap: 10px;
      justify-content: space-between;
      align-items: center;
      margin-top: 18px;
      flex-wrap: wrap;
    }}
    .left-actions, .right-actions {{
      display: flex;
      gap: 10px;
      flex-wrap: wrap;
    }}
    .progress {{
      height: 10px;
      background: #e4ebf5;
      border-radius: 999px;
      overflow: hidden;
      margin: 0 0 16px;
    }}
    .progress > div {{
      height: 100%;
      width: 0;
      background: var(--accent);
      transition: width .2s ease;
    }}
    .finish {{
      display: none;
      background: #fff9ee;
      border: 1px solid #f2d4a0;
      color: #543700;
      border-radius: 8px;
      padding: 14px;
      margin-top: 16px;
      line-height: 1.5;
    }}
    .finish.show {{ display: block; }}
    @media (max-width: 860px) {{
      .topbar, .stats {{ justify-content: flex-start; }}
      .topbar {{ align-items: flex-start; flex-direction: column; padding: 14px 0; }}
      .controls {{ grid-template-columns: 1fr; }}
      .layout {{ grid-template-columns: 1fr; }}
      aside {{ position: static; max-height: 210px; }}
      .exam {{ padding: 16px; }}
      .question {{ font-size: 18px; }}
      .navgrid {{ grid-template-columns: repeat(8, 1fr); }}
      .view-toggle {{ width: 100%; }}
      .view-toggle button {{ flex: 1; }}
    }}
  </style>
</head>
<body>
  <header>
    <div class="wrap topbar">
      <div>
        <h1>Interactive Exam Test</h1>
        <p class="subtitle">Merged question bank from {len(FILES)} Excel files</p>
      </div>
      <div class="stats">
        <div class="pill"><strong id="totalCount">0</strong>Questions</div>
        <div class="pill"><strong id="answeredCount">0</strong>Answered</div>
        <div class="pill"><strong id="scoreCount">0</strong>Score</div>
      </div>
    </div>
  </header>
  <main class="wrap">
    <div class="controls">
      <input id="searchBox" type="search" placeholder="Search questions or choices">
      <select id="sourceFilter"></select>
      <select id="modeSelect">
        <option value="practice">Practice mode</option>
        <option value="exam">Exam mode</option>
      </select>
      <div class="view-toggle" aria-label="Questions per page">
        <button class="view-btn active" data-size="1" type="button">1 ข้อ</button>
        <button class="view-btn" data-size="10" type="button">10 ข้อ</button>
        <button class="view-btn" data-size="50" type="button">50 ข้อ</button>
      </div>
      <button id="shuffleBtn">Shuffle</button>
      <button id="resetBtn">Reset</button>
    </div>
    <div class="layout">
      <aside>
        <div class="progress"><div id="progressBar"></div></div>
        <div id="navGrid" class="navgrid"></div>
      </aside>
      <section class="exam">
        <div id="questionList" class="question-list"></div>
        <div id="finish" class="finish"></div>
        <div class="actions">
          <div class="left-actions">
            <button id="prevBtn">Previous</button>
            <button id="nextBtn">Next</button>
          </div>
          <div class="right-actions">
            <button id="revealBtn">Reveal Answer</button>
            <button id="finishBtn" class="primary">Finish</button>
          </div>
        </div>
      </section>
    </div>
  </main>
  <script>
    const questions = {data_json};
    let order = questions.map((_, i) => i);
    let current = 0;
    let pageSize = 1;
    let answers = new Map();
    let revealed = new Set();
    let finished = false;

    const $ = (id) => document.getElementById(id);
    const sourceFilter = $("sourceFilter");

    function escapeHtml(value) {{
      return String(value).replace(/[&<>"']/g, char => ({{
        "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
      }}[char]));
    }}

    function buildSourceFilter() {{
      const sources = [...new Set(questions.map(q => q.source))].sort();
      sourceFilter.innerHTML = '<option value="">All sources</option>' +
        sources.map(s => `<option value="${{escapeHtml(s)}}">${{escapeHtml(s)}}</option>`).join("");
    }}

    function filteredOrder() {{
      const term = $("searchBox").value.trim().toLowerCase();
      const source = sourceFilter.value;
      return order.filter(index => {{
        const q = questions[index];
        const haystack = [q.source, q.question, ...q.choices.map(c => c.text)].join(" ").toLowerCase();
        return (!source || q.source === source) && (!term || haystack.includes(term));
      }});
    }}

    function currentIndexList() {{
      const list = filteredOrder();
      if (!list.length) return [];
      current = Math.max(0, Math.min(current, list.length - 1));
      return list;
    }}

    function pageStartFor(position) {{
      return Math.floor(position / pageSize) * pageSize;
    }}

    function visiblePositions(list) {{
      return list.slice(current, current + pageSize);
    }}

    function renderNav(list) {{
      $("navGrid").innerHTML = list.map((questionIndex, pos) => {{
        const q = questions[questionIndex];
        const selected = answers.get(q.id);
        const isCorrect = selected && selected === q.answer;
        const isWrong = selected && selected !== q.answer && (finished || revealed.has(q.id));
        const classes = [
          "qnav",
          pos >= current && pos < current + pageSize ? "current" : "",
          selected ? "answered" : "",
          (finished || revealed.has(q.id)) && isCorrect ? "correct" : "",
          isWrong ? "wrong" : "",
        ].filter(Boolean).join(" ");
        return `<button class="${{classes}}" data-pos="${{pos}}">${{pos + 1}}</button>`;
      }}).join("");
      document.querySelectorAll(".qnav").forEach(button => {{
        button.addEventListener("click", () => {{
          current = pageStartFor(Number(button.dataset.pos));
          render();
        }});
      }});
    }}

    function render() {{
      const list = currentIndexList();
      $("totalCount").textContent = list.length;
      $("answeredCount").textContent = [...answers.keys()].filter(id => list.some(i => questions[i].id === id)).length;
      $("scoreCount").textContent = score(list);
      $("progressBar").style.width = list.length ? `${{($("answeredCount").textContent / list.length) * 100}}%` : "0";
      renderNav(list);
      $("finish").classList.toggle("show", finished);
      if (!list.length) {{
        $("questionList").innerHTML = '<div class="question-card"><h2 class="question">No questions match the current filters.</h2></div>';
        return;
      }}
      const pageItems = visiblePositions(list);
      $("questionList").innerHTML = pageItems.map((questionIndex, offset) =>
        renderQuestionCard(questions[questionIndex], current + offset, list.length, offset === 0)
      ).join("");
      document.querySelectorAll(".choice").forEach(button => {{
        button.addEventListener("click", () => {{
          const qid = Number(button.dataset.id);
          answers.set(qid, button.dataset.letter);
          if ($("modeSelect").value === "practice") revealed.add(qid);
          render();
        }});
      }});
      $("prevBtn").disabled = current === 0;
      $("nextBtn").disabled = current + pageSize >= list.length;
      return;
      if (!list.length) {{
        $("source").textContent = "";
        $("question").textContent = "No questions match the current filters.";
        $("choices").innerHTML = "";
        $("feedback").className = "feedback";
        $("feedback").textContent = "";
        return;
      }}
      const q = questions[list[current]];
      $("source").textContent = `${{current + 1}} of ${{list.length}} · ${{q.source}}`;
      $("question").textContent = q.question;
      const userAnswer = answers.get(q.id);
      const showAnswer = finished || revealed.has(q.id);
      $("choices").innerHTML = q.choices.length ? q.choices.map(choice => {{
        const selected = userAnswer === choice.letter;
        const correct = showAnswer && q.answer === choice.letter;
        const wrong = showAnswer && selected && q.answer !== choice.letter;
        const classes = ["choice", selected ? "selected" : "", correct ? "correct" : "", wrong ? "wrong" : ""].filter(Boolean).join(" ");
        return `<button class="${{classes}}" data-letter="${{choice.letter}}">
          <span class="letter">${{choice.letter}}</span>
          <span>${{escapeHtml(choice.text)}}</span>
        </button>`;
      }}).join("") : '<div class="missing-choices">No answer choices were stored for this question in the source workbook.</div>';
      document.querySelectorAll(".choice").forEach(button => {{
        button.addEventListener("click", () => {{
          answers.set(q.id, button.dataset.letter);
          if ($("modeSelect").value === "practice") revealed.add(q.id);
          render();
        }});
      }});
      renderFeedback(q, userAnswer, showAnswer);
      $("prevBtn").disabled = current === 0;
      $("nextBtn").disabled = current >= list.length - 1;
    }}

    function renderQuestionCard(q, position, total, active) {{
      const userAnswer = answers.get(q.id);
      const showAnswer = finished || revealed.has(q.id);
      const choices = q.choices.length ? q.choices.map(choice => {{
        const selected = userAnswer === choice.letter;
        const correct = showAnswer && q.answer === choice.letter;
        const wrong = showAnswer && selected && q.answer !== choice.letter;
        const classes = ["choice", selected ? "selected" : "", correct ? "correct" : "", wrong ? "wrong" : ""].filter(Boolean).join(" ");
        return `<button class="${{classes}}" data-id="${{q.id}}" data-letter="${{choice.letter}}">
          <span class="letter">${{choice.letter}}</span>
          <span>${{escapeHtml(choice.text)}}</span>
        </button>`;
      }}).join("") : '<div class="missing-choices">No answer choices were stored for this question in the source workbook.</div>';
      return `<article class="question-card ${{active ? "active" : ""}}">
        <div class="source">${{position + 1}} of ${{total}} · ${{escapeHtml(q.source)}}</div>
        <h2 class="question">${{escapeHtml(q.question)}}</h2>
        <div class="choices">${{choices}}</div>
        ${{feedbackHtml(q, userAnswer, showAnswer)}}
      </article>`;
    }}

    function feedbackHtml(q, userAnswer, showAnswer) {{
      if (!showAnswer) return "";
      const ok = userAnswer === q.answer;
      const classes = ["feedback", "show", ok ? "good" : "bad"].join(" ");
      const result = userAnswer ? (ok ? "Correct" : `Incorrect. Your answer: ${{userAnswer}}`) : "Answer revealed";
      const text = `${{result}}\\nCorrect answer: ${{q.answer}}\\n\\n${{q.reason || "No explanation provided."}}`;
      return `<div class="${{classes}}">${{escapeHtml(text)}}</div>`;
    }}

    function renderFeedback(q, userAnswer, showAnswer) {{
      const box = $("feedback");
      box.className = "feedback";
      box.textContent = "";
      if (!showAnswer) return;
      const ok = userAnswer === q.answer;
      box.classList.add("show", ok ? "good" : "bad");
      const result = userAnswer ? (ok ? "Correct" : `Incorrect. Your answer: ${{userAnswer}}`) : "Answer revealed";
      box.textContent = `${{result}}\\nCorrect answer: ${{q.answer}}\\n\\n${{q.reason || "No explanation provided."}}`;
    }}

    function score(list = filteredOrder()) {{
      return list.reduce((sum, index) => {{
        const q = questions[index];
        return sum + (answers.get(q.id) === q.answer ? 1 : 0);
      }}, 0);
    }}

    function finishExam() {{
      finished = true;
      const list = filteredOrder();
      const answered = list.filter(i => answers.has(questions[i].id)).length;
      $("finish").textContent = `Finished: ${{score(list)}} / ${{list.length}} correct, ${{answered}} answered.`;
      render();
    }}

    $("prevBtn").addEventListener("click", () => {{
      current = Math.max(0, current - pageSize);
      render();
    }});
    $("nextBtn").addEventListener("click", () => {{
      const list = filteredOrder();
      current = Math.min(pageStartFor(list.length - 1), current + pageSize);
      render();
    }});
    $("revealBtn").addEventListener("click", () => {{
      const list = filteredOrder();
      visiblePositions(list).forEach(index => revealed.add(questions[index].id));
      render();
    }});
    $("finishBtn").addEventListener("click", finishExam);
    $("resetBtn").addEventListener("click", () => {{
      answers = new Map();
      revealed = new Set();
      finished = false;
      current = 0;
      render();
    }});
    $("shuffleBtn").addEventListener("click", () => {{
      for (let i = order.length - 1; i > 0; i--) {{
        const j = Math.floor(Math.random() * (i + 1));
        [order[i], order[j]] = [order[j], order[i]];
      }}
      current = 0;
      render();
    }});
    document.querySelectorAll(".view-btn").forEach(button => {{
      button.addEventListener("click", () => {{
        pageSize = Number(button.dataset.size);
        current = pageStartFor(current);
        document.querySelectorAll(".view-btn").forEach(item => item.classList.toggle("active", item === button));
        render();
      }});
    }});
    $("searchBox").addEventListener("input", () => {{ current = 0; render(); }});
    sourceFilter.addEventListener("change", () => {{ current = 0; render(); }});
    $("modeSelect").addEventListener("change", () => {{
      revealed = new Set();
      finished = false;
      render();
    }});

    buildSourceFilter();
    render();
  </script>
</body>
</html>
"""
    OUTPUT_HTML.write_text(page, encoding="utf-8")


def main():
    questions = []
    for filename, source in FILES:
        questions.extend(read_questions(BASE_DIR / filename, source))
    for idx, item in enumerate(questions, start=1):
        item["No"] = idx
    write_workbook(questions)
    build_html(questions)
    print(json.dumps({"questions": len(questions), "xlsx": str(OUTPUT_XLSX), "html": str(OUTPUT_HTML)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
