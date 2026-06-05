from __future__ import annotations

import html
import json
import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook


BASE_DIR = Path(__file__).resolve().parent
INPUT_XLSX = BASE_DIR / "Non_Duplicate_Exam_Questions.xlsx"
OUTPUT_HTML = BASE_DIR / "exam_lesson_plan.html"
QUIZ_HTML = "non_duplicate_exam_test.html"


MODULES = [
    {
        "id": "ai-business",
        "title": "AI in Digital Business, PRD-lite, Governance, Data Quality",
        "keywords": [
            "digital business",
            "prd",
            "governance",
            "data quality",
            "stakeholder",
            "empathize",
            "privacy",
            "pdpa",
            "workflow",
            "human-in-the-loop",
            "triage",
            "non-goals",
            "appropriate trust",
            "outcome owner",
        ],
        "objectives": [
            "อธิบายบทบาทของ AI ในธุรกิจดิจิทัลว่าเป็นเครื่องมือปรับปรุง workflow ไม่ใช่แค่ระบบอัตโนมัติ",
            "แยก stakeholder, impacted users, governance roles และ human-in-the-loop ได้",
            "ระบุ data quality dimensions และข้อควรระวังด้าน trust, privacy, PDPA ได้",
        ],
        "concepts": [
            "AI project ต้องเริ่มจากโจทย์ธุรกิจ, input/output, non-goals และข้อจำกัดที่ชัดเจน",
            "Appropriate trust สำคัญมาก: ผู้ใช้ต้องเข้าใจทั้งความสามารถและความไม่แน่นอนของระบบ AI",
            "Data quality ที่มักพังในโปรเจกต์ AI ได้แก่ completeness, consistency, timeliness และ accuracy",
        ],
        "traps": [
            "อย่าตอบว่า AI ต้องแม่นยำ 100% หรือแทนที่คนทั้งหมด",
            "Governance ไม่ใช่แค่ฝ่าย IT แต่รวม outcome owner, legal, impacted users และผู้รับผิดชอบการตัดสินใจ",
        ],
        "activity": "เขียน PRD-lite 1 หน้าให้ระบบ AI triage: ระบุ goal, non-goals, input, output, stakeholder และ risk หลัก",
    },
    {
        "id": "ds-workflow",
        "title": "Data Science Workflow, Train/Test/Validation, Evaluation",
        "keywords": [
            "data science",
            "train",
            "test",
            "validation",
            "evaluation",
            "learning curve",
            "cross validation",
            "prototype",
            "baseline",
            "poc",
            "model training",
        ],
        "objectives": [
            "อธิบาย workflow จากโจทย์ธุรกิจไปสู่ data, model, evaluation และ deployment decision ได้",
            "แยกหน้าที่ train, validation และ test set ได้ถูกต้อง",
            "อ่าน learning curve เพื่อวิเคราะห์ overfitting/underfitting และ next action ได้",
        ],
        "concepts": [
            "Validation set ใช้เลือก model/hyperparameters ส่วน test set ใช้ประเมินครั้งสุดท้าย",
            "Baseline first ช่วยพิสูจน์แนวคิดเร็ว ก่อนลงทุนกับโมเดลซับซ้อน",
            "Evaluation ต้องผูกกับ business objective ไม่ใช่ดู accuracy อย่างเดียว",
        ],
        "traps": [
            "อย่าสับสน validation set กับ test set",
            "PoC ที่ accuracy ยังไม่นิ่งต้องอ่านพร้อม cost, risk และ data readiness",
        ],
        "activity": "วาด pipeline สั้น ๆ สำหรับโปรเจกต์ fraud detection แล้วกำหนด metric ที่เหมาะกับ business risk",
    },
    {
        "id": "ml",
        "title": "Machine Learning: Regression, Classification, Clustering, Overfitting",
        "keywords": [
            "regression",
            "classification",
            "clustering",
            "k-means",
            "elbow",
            "overfitting",
            "underfitting",
            "bias",
            "variance",
            "softmax",
            "linear",
            "polynomial",
            "hyperparameter",
            "accuracy",
            "ensemble",
        ],
        "objectives": [
            "แยกโจทย์ supervised, unsupervised, regression และ classification ได้",
            "เข้าใจผลของ model complexity เช่น polynomial degree, bias-variance และ overfitting",
            "เลือกแนวคิดเบื้องต้นสำหรับ clustering และ evaluation ได้",
        ],
        "concepts": [
            "Regression ทำนายค่าต่อเนื่อง ส่วน classification ทำนาย class/category",
            "Polynomial degree สูงเกินไปมัก fit train ดีแต่ generalize แย่",
            "Elbow method ใช้ช่วยเลือก K สำหรับ clustering ไม่ใช่ clustering algorithm โดยตรง",
        ],
        "traps": [
            "Softmax ใช้กับ multi-class classification ไม่ได้จำกัดแค่ binary classification",
            "Accuracy อย่างเดียวอาจหลอกได้ โดยเฉพาะข้อมูล imbalance หรือโจทย์ที่ cost ของ error ไม่เท่ากัน",
        ],
        "activity": "เปรียบเทียบ linear regression กับ polynomial regression 3 ระดับ แล้วบอกสัญญาณของ overfitting",
    },
    {
        "id": "dl-nlp",
        "title": "Deep Learning and NLP: BERT, Tokenization, RAG, LLM, Retrieval",
        "keywords": [
            "bert",
            "token",
            "tokenization",
            "nlp",
            "rag",
            "llm",
            "retrieval",
            "cross encoder",
            "bi-encoder",
            "hallucination",
            "sentiment",
            "translation",
            "lexicon",
            "natural language",
            "discourse",
        ],
        "objectives": [
            "อธิบาย preprocessing ภาษาไทย เช่น tokenization และ ambiguity ได้",
            "เข้าใจภาพรวม BERT/embedding/retrieval และข้อจำกัดของ RAG",
            "ระบุความเสี่ยงของ LLM เช่น hallucination และ retrieval ผิดเอกสารได้",
        ],
        "concepts": [
            "Tokenization คือการตัดข้อความเป็นคำหรือ token เพื่อส่งต่อให้โมเดล",
            "RAG คุณภาพขึ้นกับ retrieval ถ้าดึงเอกสารผิด LLM อาจตอบผิดอย่างมั่นใจ",
            "Cross-encoder มักแม่นกว่าแต่ช้ากว่า bi-encoder ในงาน retrieval/reranking",
        ],
        "traps": [
            "Hallucination คือคำตอบดูน่าเชื่อแต่ไม่จริง ไม่ใช่แค่ระบบตอบช้า",
            "อย่าสับสน ASR, TTS, translation และ sentiment analysis เพราะ input/output คนละแบบ",
        ],
        "activity": "เลือกคำถามหนึ่งข้อที่เกี่ยวกับ RAG แล้วเขียน failure path: query -> retrieval -> context -> answer",
    },
    {
        "id": "vision",
        "title": "Computer Vision and Image Processing",
        "keywords": [
            "image",
            "ภาพ",
            "cv2",
            "imshow",
            "histogram",
            "contour",
            "median filter",
            "gaussian",
            "filter",
            "opening",
            "closing",
            "pixel",
            "spatial domain",
            "contrast",
        ],
        "objectives": [
            "แยก operation พื้นฐานของ image processing เช่น filtering, histogram และ contour ได้",
            "เลือกเครื่องมือแสดงภาพและ preprocessing ให้เหมาะกับโจทย์",
            "เข้าใจว่า feature extraction จากภาพขึ้นกับ texture, shape และ intensity information",
        ],
        "concepts": [
            "Median filter ใช้ลด noise โดยเฉพาะ salt-and-pepper noise",
            "Contour ใช้หา boundary/shape ของวัตถุ จึงช่วยวัดขนาดหรือพื้นที่ได้",
            "Spatial domain คือการประมวลผลบน pixel โดยตรง",
        ],
        "traps": [
            "Histogram บอก distribution ของ intensity แต่ไม่ได้บอกขนาดวัตถุโดยตรง",
            "cv2.imshow, PIL Image.show และ matplotlib plt.imshow ใช้แสดงภาพได้ แต่บริบทการใช้งานต่างกัน",
        ],
        "activity": "ทำตาราง 3 คอลัมน์: operation, ใช้ทำอะไร, ตัวอย่างโจทย์สอบที่น่าจะถาม",
    },
    {
        "id": "python-tools",
        "title": "Python, Colab, Kaggle, GitHub/Version Control",
        "keywords": [
            "python",
            "pandas",
            "colab",
            "kaggle",
            "github",
            "version control",
            "notebook",
            "chmod",
            "session",
            "library",
            "programming",
            "if",
            "set",
            "string",
            "process",
        ],
        "objectives": [
            "เข้าใจบทบาทของ Python ecosystem ใน data science workflow",
            "ใช้แนวคิด version control กับ notebook และ experiment tracking ได้",
            "รู้ข้อจำกัดของ session storage, Kaggle/Colab runtime และการตั้งค่า credential",
        ],
        "concepts": [
            "GitHub/version control ช่วยเก็บ history, branch, rollback และทำงานร่วมกัน",
            "Pandas เด่นเรื่อง data manipulation/EDA ไม่ใช่ library สำหรับสร้าง ML model โดยตรง",
            "Colab/Kaggle runtime เป็น environment ชั่วคราว ต้องระวัง output/session storage หาย",
        ],
        "traps": [
            "Notebook autosave ไม่เท่ากับ version control",
            "คำสั่ง permission เช่น chmod 600 ใช้ลดสิทธิ์การอ่าน credential file ไม่ใช่รันโมเดล",
        ],
        "activity": "สร้าง checklist ก่อนเริ่ม notebook: data path, credential, runtime, version, output saving",
    },
    {
        "id": "stats",
        "title": "Statistics, Probability, Linear Algebra, Graphical Display",
        "keywords": [
            "statistics",
            "probability",
            "residual",
            "median",
            "mean",
            "hypothesis",
            "estimation",
            "eigen",
            "matrix",
            "linear algebra",
            "graphical",
            "display",
            "roi",
            "correlation",
            "causal",
            "do calculus",
        ],
        "objectives": [
            "คำนวณและตีความ residual, probability และสถิติพื้นฐานในโจทย์ data science ได้",
            "เข้าใจแนวคิด hypothesis/estimation statistics และ causal inference เบื้องต้น",
            "เลือก visual display ให้เหมาะกับชนิดข้อมูลและคำถามที่ต้องตอบ",
        ],
        "concepts": [
            "Residual = actual value - predicted value",
            "Estimation statistics เน้น effect size/uncertainty มากกว่า yes/no แบบ hypothesis test",
            "Eigenvalues ของ matrix เดิมไม่เปลี่ยนเมื่อ transpose",
        ],
        "traps": [
            "อย่าสลับเครื่องหมาย residual",
            "กราฟที่ดีต้องสื่อ comparison/pattern ชัด ไม่ใช่แค่สวย",
        ],
        "activity": "เลือกโจทย์คำนวณ 3 ข้อ แล้วเขียนสูตรก่อนแทนค่าเสมอ",
    },
    {
        "id": "data-engineering",
        "title": "Data Engineering, SQL/NoSQL, Big Data, Discretization",
        "keywords": [
            "sql",
            "nosql",
            "database",
            "big data",
            "volume",
            "velocity",
            "variety",
            "veracity",
            "discretization",
            "binning",
            "data warehouse",
            "etl",
            "data engineering",
            "application provider",
            "data application",
            "discrete",
            "continuous",
            "data warehouse",
        ],
        "objectives": [
            "แยก SQL/NoSQL และรูปแบบข้อมูลที่เหมาะกับแต่ละฐานข้อมูลได้",
            "อธิบาย 3V/4V ของ Big Data และองค์ประกอบของ data application ได้",
            "เข้าใจ discretization/binning และเหตุผลที่ต้องแปลง continuous data เป็น discrete bins",
        ],
        "concepts": [
            "SQL เป็น relational/tabular ส่วน NoSQL รองรับ document, key-value, graph และ wide-column",
            "Big Data มักอธิบายด้วย Volume, Velocity, Variety และบางบริบทเพิ่ม Veracity",
            "Data discretization คือการแปลง continuous attribute เป็น discrete groups/bins",
        ],
        "traps": [
            "อย่าสับสน Variety กับ Variation และ Veracity",
            "Discretization ไม่ใช่การเพิ่มจำนวนข้อมูล แต่เป็นการจัดช่วงข้อมูล",
        ],
        "activity": "ทำ mind map ว่า data เข้า pipeline จาก source ไป storage, processing, model และ dashboard อย่างไร",
    },
]

STRONG_TERMS = {
    "ai-business": [
        "data quality",
        "digital business",
        "prd-lite",
        "governance",
        "stakeholder",
        "pdpa",
        "privacy",
        "empathize",
    ],
    "ds-workflow": ["train", "test", "validation", "learning curve", "baseline", "poc"],
    "ml": ["regression", "classification", "clustering", "k-means", "elbow", "softmax", "overfitting"],
    "dl-nlp": ["bert", "rag", "llm", "retrieval", "tokenization", "cross encoder", "bi-encoder", "ภาษา"],
    "vision": ["median filter", "contour", "histogram", "cv2", "imshow", "gaussian blur", "spatial domain"],
    "python-tools": ["python", "pandas", "colab", "kaggle", "github", "version control", "chmod"],
    "stats": ["residual", "probability", "hypothesis", "eigen", "roi", "causal", "do calculus"],
    "data-engineering": ["sql", "nosql", "big data", "discretization", "binning", "volume", "velocity", "variety"],
}

DEEP_DETAILS = {
    "ai-business": {
        "mental_model": "Think like an AI product owner: business problem -> affected people -> decision to improve -> data available now -> acceptable risk -> human oversight when AI is uncertain.",
        "must_know": [
            "PRD-lite should define user problem, success metric, input/output, non-goals, constraints, and outcome owner.",
            "Data Quality exam cues often map to completeness, consistency, timeliness, and accuracy.",
            "Human-in-the-loop means defining when humans review, confirm, or override AI, especially for high-impact or low-confidence cases.",
            "Appropriate trust means users understand both AI capability and uncertainty, so they neither over-trust nor ignore the system.",
        ],
        "exam_patterns": [
            "If asked what AI means in digital business, prefer workflow/decision improvement over replacing all workers.",
            "If asked about impacted stakeholders, choose the group affected by the decision, not just the direct system user.",
            "If asked about governance, outcome owner is responsible for results, not merely code or infrastructure.",
        ],
        "review_prompts": [
            "Who is harmed first if the AI decision is wrong?",
            "Which data quality dimension is weakest in the scenario?",
            "Where should the system ask for human confirmation?",
        ],
    },
    "ds-workflow": {
        "mental_model": "Use the workflow loop: define problem -> collect/clean data -> split data -> build baseline -> train/tune -> validate -> final test -> decide whether to deploy or improve.",
        "must_know": [
            "Train set learns model parameters; validation set selects model/hyperparameters; test set estimates final generalization.",
            "Data leakage happens when future information or test/validation information influences training.",
            "Learning curve: low train error and high validation error suggests overfitting; both high suggests underfitting or insufficient signal.",
            "Baseline First means start with a simple rule or simple model before investing in complex modeling.",
        ],
        "exam_patterns": [
            "Validation set questions usually point to hyperparameter tuning or model selection.",
            "Test set questions usually point to final unbiased evaluation.",
            "PoC questions should be read with accuracy, cost, risk, and data readiness together.",
        ],
        "review_prompts": [
            "Which metric matches the business risk: accuracy, precision, recall, F1, or cost?",
            "Why might validation score look good but test score fail?",
            "What is the simplest baseline for this problem?",
        ],
    },
    "ml": {
        "mental_model": "Machine Learning learns patterns from data, but the exam is mostly testing task type, model complexity, generalization, and metric interpretation.",
        "must_know": [
            "Regression predicts continuous values; classification predicts categories/classes.",
            "Logistic regression is used for classification even though the name contains regression.",
            "Softmax converts logits into a probability distribution across classes whose probabilities sum to 1.",
            "K-means needs a chosen K, scaled features, and attention to outliers; Elbow is a method for choosing K, not a clustering algorithm.",
            "Overfitting fits training data too closely; underfitting is too simple to fit even training data well.",
        ],
        "exam_patterns": [
            "If asked what is not regression, look for a category/class prediction task.",
            "High polynomial degree usually signals overfitting/high variance.",
            "No labels usually points to unsupervised learning such as clustering.",
        ],
        "review_prompts": [
            "Is the target variable continuous or categorical?",
            "Is the model failing from high bias or high variance?",
            "What changes if we add more data, regularization, or simpler features?",
        ],
    },
    "dl-nlp": {
        "mental_model": "NLP/LLM work moves from text preprocessing -> representation/embedding -> retrieval or model inference -> generation/classification -> evaluation and error analysis.",
        "must_know": [
            "Tokenization splits text into tokens; Thai is hard because words are not always separated by spaces.",
            "BERT learns contextual representations from large text corpora and can be fine-tuned or used for embeddings.",
            "Bi-encoder is fast for retrieval because query and documents are encoded separately; cross-encoder is slower but often more accurate for reranking.",
            "RAG quality depends on retrieval quality and generation quality; wrong retrieved context can make the LLM confidently wrong.",
            "Hallucination is a plausible-looking answer that is unsupported or false.",
        ],
        "exam_patterns": [
            "Thai preprocessing questions often answer Tokenization.",
            "RAG failure questions often trace back to irrelevant retrieval results.",
            "Cross-encoder vs bi-encoder questions are speed vs accuracy tradeoffs.",
        ],
        "review_prompts": [
            "Is this text-to-label, text-to-text, speech-to-text, or text-to-speech?",
            "If RAG answers incorrectly, should we debug retrieval or generation first?",
            "Does the answer have evidence in the provided context?",
        ],
    },
    "vision": {
        "mental_model": "Computer Vision questions usually ask what each image operation is for: denoise, enhance contrast, find boundaries, extract texture/shape, or display an image.",
        "must_know": [
            "Spatial domain processing operates directly on pixels.",
            "Median filter replaces a pixel with the median of its neighborhood and is strong for salt-and-pepper noise.",
            "Gaussian blur smooths images and reduces high-frequency noise but may blur edges.",
            "Histogram describes intensity/color distribution and supports contrast analysis or equalization.",
            "Contour detects object boundaries and helps measure area, perimeter, and shape.",
        ],
        "exam_patterns": [
            "Object size or boundary questions often point to Contour.",
            "Noise reduction with salt-and-pepper often points to Median filter.",
            "Image display can be cv2.imshow, PIL Image.show, or plt.imshow depending on context.",
        ],
        "review_prompts": [
            "Does the task need denoising, contrast adjustment, boundary detection, or classification?",
            "Is the useful information intensity, texture, or shape?",
            "Will this operation remove important edges or details?",
        ],
    },
    "python-tools": {
        "mental_model": "Python, Colab, Kaggle, and GitHub are the working environment for AI experiments: code, data, credentials, runtime, versioning, and reproducibility.",
        "must_know": [
            "Pandas is for tabular data manipulation and EDA, not the main library for training ML models.",
            "Version control tracks history, supports rollback, branching, and collaboration; notebook autosave is not version control.",
            "Colab/Kaggle runtimes are temporary; session storage and outputs can disappear unless saved/committed properly.",
            "chmod 600 kaggle.json restricts credential-file permissions.",
            "Python basics often appear through string multiplication, set add/remove/union, and if/elif block behavior.",
        ],
        "exam_patterns": [
            "GitHub in Colab questions usually emphasize maintaining versions and rollback.",
            "Pandas trick questions often ask what Pandas is not: it is not primarily an ML model builder.",
            "Session storage questions should not assume data is permanent.",
        ],
        "review_prompts": [
            "Is this file stored persistently or only in the current runtime?",
            "Can this notebook change be rolled back?",
            "What type is each Python expression operating on?",
        ],
    },
    "stats": {
        "mental_model": "Statistics questions test both calculation and interpretation: formula, sign, uncertainty, causality, and whether a graph answers the question.",
        "must_know": [
            "Residual = actual value - predicted value; if actual is larger than prediction, residual is positive.",
            "Estimation statistics focuses on effect size and uncertainty, not just reject/not reject.",
            "Causal inference separates association, intervention/causation, and counterfactual reasoning.",
            "Eigenvalues of a matrix do not change after transpose; eigenvectors cannot be zero vectors.",
            "Good graphical display should support comparison, pattern detection, or distribution reading clearly.",
        ],
        "exam_patterns": [
            "Residual questions require y - y_hat, not the reverse.",
            "Graph questions should be matched to task: trend, proportion, distribution, or comparison.",
            "Estimation vs null hypothesis questions usually favor magnitude and uncertainty.",
        ],
        "review_prompts": [
            "Which value is observed and which value is predicted?",
            "Is the question asking association or causation?",
            "Does the graph answer the main comparison clearly?",
        ],
    },
    "data-engineering": {
        "mental_model": "Data Engineering prepares data for analytics and AI: choose storage, build pipelines, transform data, preserve quality, and serve models or dashboards.",
        "must_know": [
            "SQL is relational/tabular and schema-oriented; NoSQL supports document, key-value, graph, and wide-column styles.",
            "Big Data 3V is Volume, Velocity, Variety; some contexts add Veracity.",
            "Discretization converts continuous values into discrete bins or groups.",
            "Equal-depth binning keeps record counts per bin similar; equal-width binning keeps interval width similar.",
            "Data application/provider questions often ask how source, storage, processing, model, and UI/dashboard fit together.",
        ],
        "exam_patterns": [
            "3V questions answer Volume, Velocity, Variety.",
            "Discretization questions answer continuous -> discrete.",
            "SQL/NoSQL questions contrast relational table vs non-relational flexible stores.",
        ],
        "review_prompts": [
            "Does the data need strict schema and transaction consistency?",
            "Is the main challenge scale, speed, variety, or trustworthiness?",
            "Should binning be based on equal range width or equal record count?",
        ],
    },
}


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
        choices = [
            clean_text(item.get(f"Choice {letter}"))
            for letter in "ABCDEF"
            if clean_text(item.get(f"Choice {letter}"))
        ]
        questions.append(
            {
                "no": int(item.get("No") or len(questions) + 1),
                "source": clean_text(item.get("Source")),
                "question": clean_text(item.get("Question")),
                "choices": choices,
                "answer": clean_text(item.get("Answer")).upper()[:1],
                "reason": clean_text(item.get("Reason")),
            }
        )
    return questions


def normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text.lower())


def keyword_score(question: dict, module: dict) -> int:
    body = normalize(
        " ".join(
            [
                question["question"],
                question["reason"],
                question["source"],
                " ".join(question["choices"]),
            ]
        )
    )
    score = sum(body.count(keyword.lower()) for keyword in module["keywords"])
    score += sum(5 for term in STRONG_TERMS.get(module["id"], []) if term.lower() in body)
    return score


def assign_modules(questions: list[dict]) -> dict[str, list[dict]]:
    assigned = {module["id"]: [] for module in MODULES}
    for question in questions:
        scores = [(keyword_score(question, module), module["id"]) for module in MODULES]
        best_score, best_id = max(scores, key=lambda item: item[0])
        if best_score == 0:
            best_id = "ds-workflow"
        assigned[best_id].append(question)
    return assigned


def source_distribution(questions: list[dict]) -> list[tuple[str, int]]:
    return Counter(question["source"] for question in questions).most_common()


def esc(value: str) -> str:
    return html.escape(clean_text(value), quote=True)


def list_html(items: list[str]) -> str:
    return "".join(f"<li>{esc(item)}</li>" for item in items)


def sample_question_html(questions: list[dict]) -> str:
    if not questions:
        return "<p class=\"muted\">ยังไม่มีข้อสอบที่จัดเข้าหมวดนี้</p>"
    rows = []
    for question in questions[:7]:
        rows.append(
            f"""
            <li>
              <span class="qno">Q{question['no']}</span>
              <span>{esc(question['question'])}</span>
              <strong>เฉลย {esc(question['answer'])}</strong>
            </li>
            """
        )
    return "<ol class=\"practice-list\">" + "".join(rows) + "</ol>"


def build_html(questions: list[dict]) -> str:
    assigned = assign_modules(questions)
    sources = source_distribution(questions)
    module_payload = [
        {
            "id": module["id"],
            "title": module["title"],
            "count": len(assigned[module["id"]]),
            "keywords": module["keywords"][:10],
        }
        for module in MODULES
    ]
    total = len(questions)
    source_cards = "".join(
        f"<div class=\"mini-card\"><strong>{count}</strong><span>{esc(source)}</span></div>"
        for source, count in sources
    )
    toc = "".join(
        f"<a href=\"#{module['id']}\" data-module-link=\"{module['id']}\"><span>{esc(module['title'])}</span><b>{len(assigned[module['id']])}</b></a>"
        for module in MODULES
    )
    order = " → ".join(str(i + 1) for i in range(len(MODULES)))
    module_sections = []
    for idx, module in enumerate(MODULES, start=1):
        module_questions = assigned[module["id"]]
        detail = DEEP_DETAILS[module["id"]]
        focus_numbers = ", ".join(f"Q{question['no']}" for question in module_questions[:16])
        if len(module_questions) > 16:
            focus_numbers += ", ..."
        module_sections.append(
            f"""
            <section class="module" id="{module['id']}" data-module="{module['id']}" data-title="{esc(module['title'])}">
              <div class="module-head">
                <div>
                  <span class="eyebrow">Module {idx}</span>
                  <h2>{esc(module['title'])}</h2>
                </div>
                <div class="count-pill">{len(module_questions)} ข้อ</div>
              </div>
              <div class="module-grid">
                <div>
                  <h3>Learning objectives</h3>
                  <ul>{list_html(module['objectives'])}</ul>
                </div>
                <div>
                  <h3>Key concepts</h3>
                  <ul>{list_html(module['concepts'])}</ul>
                </div>
                <div>
                  <h3>Common exam traps</h3>
                  <ul>{list_html(module['traps'])}</ul>
                </div>
                <div>
                  <h3>Suggested study activity</h3>
                  <p>{esc(module['activity'])}</p>
                </div>
              </div>
              <div class="deep-detail">
                <div class="detail-wide">
                  <h3>Mental model</h3>
                  <p>{esc(detail['mental_model'])}</p>
                </div>
                <div>
                  <h3>Must know details</h3>
                  <ul>{list_html(detail['must_know'])}</ul>
                </div>
                <div>
                  <h3>Exam patterns</h3>
                  <ul>{list_html(detail['exam_patterns'])}</ul>
                </div>
                <div class="detail-wide">
                  <h3>Mini review prompts</h3>
                  <ul>{list_html(detail['review_prompts'])}</ul>
                </div>
              </div>
              <div class="practice-focus">
                <h3>Practice focus</h3>
                <p>กลับไปฝึกใน quiz โดยเน้นข้อ: {esc(focus_numbers or 'ไม่มีข้อในหมวดนี้')}</p>
                {sample_question_html(module_questions)}
              </div>
            </section>
            """
        )

    payload = json.dumps(module_payload, ensure_ascii=False)
    return f"""<!doctype html>
<html lang="th">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>SuperAI Exam Lesson Plan</title>
  <style>
    :root {{
      --bg: #f6f8fb;
      --panel: #ffffff;
      --ink: #182235;
      --muted: #64748b;
      --line: #d8e1ec;
      --accent: #0f766e;
      --accent-2: #1d4ed8;
      --soft: #eef7f6;
      --warn: #fff7ed;
    }}
    * {{ box-sizing: border-box; }}
    html {{ scroll-behavior: smooth; }}
    body {{
      margin: 0;
      font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: var(--bg);
      color: var(--ink);
      line-height: 1.58;
    }}
    header {{
      background: #ffffff;
      border-bottom: 1px solid var(--line);
    }}
    .wrap {{ width: min(1180px, calc(100vw - 32px)); margin: 0 auto; }}
    .hero {{
      padding: 26px 0 22px;
      display: grid;
      grid-template-columns: minmax(0, 1fr) auto;
      gap: 20px;
      align-items: center;
    }}
    h1 {{ margin: 0; font-size: 30px; line-height: 1.15; letter-spacing: 0; }}
    .subtitle {{ margin: 8px 0 0; color: var(--muted); max-width: 760px; }}
    .hero-actions {{ display: flex; gap: 10px; flex-wrap: wrap; justify-content: flex-end; }}
    a.button, button {{
      min-height: 42px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      padding: 0 14px;
      border-radius: 8px;
      border: 1px solid var(--line);
      background: #ffffff;
      color: var(--ink);
      text-decoration: none;
      font: inherit;
      font-weight: 700;
      cursor: pointer;
    }}
    a.primary {{ background: var(--accent); color: #ffffff; border-color: var(--accent); }}
    .dashboard {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 12px;
      margin: 18px 0;
    }}
    .stat {{
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 14px;
    }}
    .stat strong {{ display: block; font-size: 28px; line-height: 1; }}
    .stat span {{ color: var(--muted); font-size: 13px; }}
    .source-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px;
      margin-bottom: 18px;
    }}
    .mini-card {{
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 12px;
    }}
    .mini-card strong {{ font-size: 22px; margin-right: 8px; }}
    .mini-card span {{ color: var(--muted); }}
    .layout {{
      display: grid;
      grid-template-columns: 290px minmax(0, 1fr);
      gap: 18px;
      padding-bottom: 34px;
    }}
    aside {{
      position: sticky;
      top: 14px;
      align-self: start;
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 12px;
      max-height: calc(100vh - 28px);
      overflow: auto;
    }}
    .search {{
      width: 100%;
      min-height: 40px;
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 0 10px;
      font: inherit;
      margin-bottom: 10px;
    }}
    .toc {{ display: grid; gap: 6px; }}
    .toc a {{
      display: grid;
      grid-template-columns: minmax(0, 1fr) auto;
      gap: 8px;
      align-items: center;
      padding: 9px 10px;
      border-radius: 7px;
      color: var(--ink);
      text-decoration: none;
    }}
    .toc a:hover, .toc a.active {{ background: var(--soft); color: var(--accent); }}
    .toc b {{ color: var(--muted); font-size: 12px; }}
    .study-order {{
      background: var(--warn);
      border: 1px solid #fed7aa;
      border-radius: 8px;
      padding: 13px;
      margin-bottom: 16px;
    }}
    .study-order h2 {{ margin: 0 0 6px; font-size: 18px; }}
    .module {{
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 18px;
      margin-bottom: 16px;
    }}
    .module.hidden {{ display: none; }}
    .module-head {{
      display: flex;
      justify-content: space-between;
      gap: 16px;
      align-items: flex-start;
      border-bottom: 1px solid var(--line);
      padding-bottom: 12px;
      margin-bottom: 14px;
    }}
    .eyebrow {{
      color: var(--accent);
      text-transform: uppercase;
      font-size: 12px;
      font-weight: 800;
      letter-spacing: .04em;
    }}
    h2 {{ margin: 3px 0 0; font-size: 22px; line-height: 1.25; }}
    h3 {{ margin: 0 0 8px; font-size: 15px; }}
    .count-pill {{
      min-width: 70px;
      text-align: center;
      border-radius: 999px;
      background: var(--soft);
      color: var(--accent);
      font-weight: 800;
      padding: 7px 10px;
    }}
    .module-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 14px;
    }}
    .deep-detail {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 14px;
      margin-top: 14px;
    }}
    .module-grid > div, .deep-detail > div, .practice-focus {{
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 13px;
      background: #fbfdff;
    }}
    .deep-detail > div {{
      background: #ffffff;
    }}
    .detail-wide {{
      grid-column: 1 / -1;
    }}
    ul {{ margin: 0; padding-left: 20px; }}
    li {{ margin-bottom: 6px; }}
    p {{ margin: 0; }}
    .practice-focus {{ margin-top: 14px; }}
    .practice-list {{
      margin: 12px 0 0;
      padding-left: 0;
      list-style: none;
      display: grid;
      gap: 8px;
    }}
    .practice-list li {{
      display: grid;
      grid-template-columns: auto minmax(0, 1fr) auto;
      gap: 10px;
      align-items: start;
      padding: 9px 10px;
      border: 1px solid var(--line);
      border-radius: 7px;
      background: #ffffff;
    }}
    .qno {{ color: var(--accent-2); font-weight: 800; }}
    .practice-list strong {{ color: var(--accent); white-space: nowrap; }}
    .muted {{ color: var(--muted); }}
    @media (max-width: 900px) {{
      .hero {{ grid-template-columns: 1fr; }}
      .hero-actions {{ justify-content: flex-start; }}
      .dashboard, .source-grid, .module-grid, .deep-detail {{ grid-template-columns: 1fr; }}
      .detail-wide {{ grid-column: auto; }}
      .layout {{ grid-template-columns: 1fr; }}
      aside {{ position: static; max-height: none; }}
      h1 {{ font-size: 24px; }}
      .practice-list li {{ grid-template-columns: 1fr; }}
    }}
  </style>
</head>
<body>
  <header>
    <div class="wrap hero">
      <div>
        <h1>SuperAI Exam Study Guide</h1>
        <p class="subtitle">Lesson plan สำหรับอ่านทบทวนจากชุดข้อสอบไม่ซ้ำ {total} ข้อ พร้อม practice focus ที่โยงกลับไปยัง quiz HTML</p>
      </div>
      <div class="hero-actions">
        <a class="button primary" href="{QUIZ_HTML}">Open Quiz</a>
        <a class="button" href="{INPUT_XLSX.name}">Open Excel</a>
      </div>
    </div>
  </header>
  <main class="wrap">
    <div class="dashboard">
      <div class="stat"><strong>{total}</strong><span>ข้อสอบทั้งหมด</span></div>
      <div class="stat"><strong>{len(MODULES)}</strong><span>บทเรียนหลัก</span></div>
      <div class="stat"><strong>{len(sources)}</strong><span>แหล่งที่มา</span></div>
      <div class="stat"><strong>{order}</strong><span>ลำดับอ่านแนะนำ</span></div>
    </div>
    <div class="source-grid">{source_cards}</div>
    <div class="layout">
      <aside>
        <input id="moduleSearch" class="search" type="search" placeholder="Search lesson modules">
        <nav class="toc">{toc}</nav>
      </aside>
      <div>
        <div class="study-order">
          <h2>Recommended study order</h2>
          <p>เริ่มจากภาพรวม AI/Data Science workflow แล้วต่อด้วย ML, NLP/RAG, Computer Vision, Python tools, Statistics และ Data Engineering ก่อนกลับไปทำ quiz แบบ 1/10/50 ข้อ</p>
        </div>
        {"".join(module_sections)}
      </div>
    </div>
  </main>
  <script>
    const modules = {payload};
    const search = document.getElementById("moduleSearch");
    const sections = [...document.querySelectorAll(".module")];
    const links = [...document.querySelectorAll("[data-module-link]")];

    function filterModules() {{
      const term = search.value.trim().toLowerCase();
      sections.forEach(section => {{
        const data = modules.find(item => item.id === section.dataset.module);
        const haystack = [section.dataset.title, ...(data ? data.keywords : [])].join(" ").toLowerCase();
        section.classList.toggle("hidden", term && !haystack.includes(term));
      }});
      links.forEach(link => {{
        const section = document.getElementById(link.dataset.moduleLink);
        link.style.display = section && section.classList.contains("hidden") ? "none" : "";
      }});
    }}

    function setActiveLink() {{
      const visible = sections.filter(section => !section.classList.contains("hidden"));
      let current = visible[0]?.id;
      for (const section of visible) {{
        if (section.getBoundingClientRect().top < 140) current = section.id;
      }}
      links.forEach(link => link.classList.toggle("active", link.dataset.moduleLink === current));
    }}

    search.addEventListener("input", () => {{
      filterModules();
      setActiveLink();
    }});
    document.addEventListener("scroll", setActiveLink, {{ passive: true }});
    setActiveLink();
  </script>
</body>
</html>
"""


def main() -> None:
    questions = load_questions()
    html_text = build_html(questions)
    OUTPUT_HTML.write_text(html_text, encoding="utf-8")
    assigned = assign_modules(questions)
    print(
        json.dumps(
            {
                "questions": len(questions),
                "modules": len(MODULES),
                "output": str(OUTPUT_HTML),
                "module_counts": {module["title"]: len(assigned[module["id"]]) for module in MODULES},
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
