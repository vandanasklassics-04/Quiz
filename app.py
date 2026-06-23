from flask import Flask, render_template, request, redirect, url_for, send_file
from openai import OpenAI
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
import base64
import os
import json
import uuid
import re
import fitz
from dotenv import load_dotenv

load_dotenv()

app = Flask(__name__)

# ======================================
# OPENAI CLIENT
# ======================================
client = OpenAI(
    api_key=os.getenv("API_KEY")
)

# ======================================
# TEMP JSON STORAGE
# ======================================
DATA_FILE = "data.json"

# ======================================
# SAME COLUMN NAMES AS SAMPLE FILE
# ======================================
EXCEL_COLUMNS = [
    "question",
    "opt_a",
    "opt_b",
    "opt_c",
    "opt_d",
    "correct_option",
    "suggestion"
]

# ======================================
# CREATE EMPTY JSON IF NOT EXISTS
# ======================================
if not os.path.exists(DATA_FILE):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump([], f, indent=4, ensure_ascii=False)


# ======================================
# LATEX DETECTION
# ======================================
def has_latex_command(text):
    if not text:
        return False

    latex_patterns = [
        r"\\frac",
        r"\\sqrt",
        r"\\left",
        r"\\right",
        r"\\sin",
        r"\\cos",
        r"\\tan",
        r"\\cot",
        r"\\sec",
        r"\\csc",
        r"\\log",
        r"\\ln",
        r"\\infty",
        r"\\rightarrow",
        r"\\to",
        r"\\leq",
        r"\\geq",
        r"\\neq",
        r"\\alpha",
        r"\\beta",
        r"\\gamma",
        r"\\theta",
        r"\\pi",
        r"\^",
        r"_"
    ]

    return any(re.search(pattern, text) for pattern in latex_patterns)


def has_dollar_math(text):
    if not text:
        return False

    return "$" in text


def wrap_latex_if_needed(text):
    if not text:
        return ""

    text = str(text).strip()

    if not text:
        return ""

    if has_dollar_math(text):
        return text

    if has_latex_command(text):
        return f"${text}$"

    return text


# ======================================
# CLEAN LATEX TEXT
# ======================================
def clean_latex_text(text):
    if not text:
        return ""

    text = str(text).strip()

    # Remove markdown bold
    text = text.replace("**", "")

    # Convert \( ... \) to $ ... $
    text = text.replace("\\(", "$")
    text = text.replace("\\)", "$")

    # Convert \[ ... \] to $ ... $
    text = text.replace("\\[", "$")
    text = text.replace("\\]", "$")

    # Convert double escaped delimiters
    text = text.replace("\\\\(", "$")
    text = text.replace("\\\\)", "$")
    text = text.replace("\\\\[", "$")
    text = text.replace("\\\\]", "$")

    # Fix repeated dollar signs
    text = re.sub(r"\${2,}", "$", text)

    # Remove accidental full sentence math wrapping
    # Example: $If f:[1,\infty) ... then f^{-1}(x)=$
    if text.startswith("$") and text.endswith("$"):
        inner = text[1:-1].strip()
        english_words = re.findall(r"[A-Za-z]{3,}", inner)

        if len(english_words) >= 3:
            text = inner

    # Auto-wrap raw LaTeX if missing $...$
    text = wrap_latex_if_needed(text)

    # Clean spaces
    text = re.sub(r"\s+", " ", text).strip()

    return text


# ======================================
# EXCEL SAFE TEXT
# ======================================
def excel_safe_text(text):
    if not text:
        return ""

    text = str(text)

    # Prevent Excel formula interpretation
    if text.startswith("="):
        text = "'" + text

    return text


# ======================================
# NORMALIZE DATA
# ======================================
def normalize_item(item):
    return {
        "id": item.get("id", str(uuid.uuid4())),
        "question": clean_latex_text(item.get("question", "")),
        "option_a": clean_latex_text(item.get("option_a", item.get("opt_a", ""))),
        "option_b": clean_latex_text(item.get("option_b", item.get("opt_b", ""))),
        "option_c": clean_latex_text(item.get("option_c", item.get("opt_c", ""))),
        "option_d": clean_latex_text(item.get("option_d", item.get("opt_d", ""))),
        "correct_option": clean_latex_text(item.get("correct_option", "")).upper(),
        "suggestion": clean_latex_text(item.get("suggestion", ""))
    }


# ======================================
# OPENAI EXTRACTION PROMPT
# ======================================
def get_extraction_prompt():
    return """
Extract all MCQ questions from this image.

Requirements:
- Preserve mathematical formulas correctly.
- Use proper LaTeX syntax.
- Use dollar markdown symbols for math.
- Wrap ONLY mathematical expressions inside $ ... $.
- Do NOT wrap the full English sentence inside $ ... $.
- Keep normal English text outside dollar symbols.
- Use \\left and \\right where needed.
- Use \\frac{}{} for fractions.
- Use \\sqrt{} for square roots.
- Use ^{} for powers.
- Use _{} for subscripts.
- Preserve MCQ options accurately.
- Every mathematical option must be wrapped inside $...$.
- Do not return raw LaTeX without dollar symbols.
- Do not convert \\frac into plain text.
- Do not convert \\sqrt into plain text.
- Add a short suggestion/explanation for the correct answer.

Very important:

Wrong:
Option C: \\frac{1}{2}\\left[x+\\sqrt{x^2+4}\\right]

Correct:
Option C: $\\frac{1}{2}\\left[x+\\sqrt{x^2+4}\\right]$

Wrong:
Question: $If f:[1,\\infty)\\to[0,\\infty) is given by f(x)=x-\\frac{1}{x} then f^{-1}(x)=$

Correct:
Question: If $f:[1,\\infty)\\to[0,\\infty)$ is given by $f(x)=x-\\frac{1}{x}$ then $f^{-1}(x)=$

Example:

Question: If $f:[1,\\infty)\\to[0,\\infty)$ is given by $f(x)=x-\\frac{1}{x}$ then $f^{-1}(x)=$
Option A: $x+\\sqrt{x^2+4}$
Option B: $\\frac{x}{x^2-1}$
Option C: $\\frac{1}{2}\\left[x+\\sqrt{x^2+4}\\right]$
Option D: $\\frac{1}{2}\\left[x-\\sqrt{x^2+4}\\right]$
Correct Option: C
Suggestion: Solve $y=x-\\frac{1}{x}$, then $x^2-yx-1=0$, so $x=\\frac{1}{2}\\left[y+\\sqrt{y^2+4}\\right]$.

STRICT RULES:
- Return ONLY this exact format.
- Do not add explanations outside the format.
- Do not add markdown bullets.
- Do not skip Correct Option.
- Do not skip Suggestion.
- Do not return options without $...$ if they contain math.

Format:

Question: ...
Option A: ...
Option B: ...
Option C: ...
Option D: ...
Correct Option: A/B/C/D
Suggestion: ...
"""


# ======================================
# EXTRACT TEXT FROM IMAGE BYTES
# ======================================
def extract_text_from_image_bytes(image_bytes, mime_type="image/jpeg"):
    base64_image = base64.b64encode(
        image_bytes
    ).decode("utf-8")

    response = client.chat.completions.create(
        model="gpt-4o-mini",
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": get_extraction_prompt()
                    },
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:{mime_type};base64,{base64_image}"
                        }
                    }
                ]
            }
        ],
        temperature=0
    )

    return response.choices[0].message.content


# ======================================
# EXTRACT TEXT FROM MULTI-PAGE PDF
# ======================================
def extract_text_from_pdf_bytes(pdf_bytes):
    all_page_text = []

    pdf_document = fitz.open(
        stream=pdf_bytes,
        filetype="pdf"
    )

    try:
        for page_index in range(len(pdf_document)):
            page = pdf_document.load_page(page_index)

            # Higher zoom improves formula and text reading quality
            matrix = fitz.Matrix(2.5, 2.5)

            pix = page.get_pixmap(
                matrix=matrix,
                alpha=False
            )

            image_bytes = pix.tobytes("png")

            page_text = extract_text_from_image_bytes(
                image_bytes=image_bytes,
                mime_type="image/png"
            )

            all_page_text.append(page_text)

    finally:
        pdf_document.close()

    return "\n\n".join(all_page_text)


# ======================================
# PARSE OPENAI RESPONSE
# ======================================
def parse_mcq_response(extracted_text):
    if not extracted_text:
        return []

    blocks = re.split(
        r"\bQuestion\s*:",
        extracted_text,
        flags=re.IGNORECASE
    )

    data = []

    for block in blocks:
        block = block.strip()

        if not block:
            continue

        question = ""
        option_a = ""
        option_b = ""
        option_c = ""
        option_d = ""
        correct_option = ""
        suggestion = ""

        current_field = "question"

        lines = block.splitlines()

        for line in lines:
            line = line.strip()

            if not line:
                continue

            if re.match(r"^Option\s*A\s*:", line, re.IGNORECASE):
                current_field = "option_a"
                option_a = re.sub(
                    r"^Option\s*A\s*:",
                    "",
                    line,
                    flags=re.IGNORECASE
                ).strip()

            elif re.match(r"^Option\s*B\s*:", line, re.IGNORECASE):
                current_field = "option_b"
                option_b = re.sub(
                    r"^Option\s*B\s*:",
                    "",
                    line,
                    flags=re.IGNORECASE
                ).strip()

            elif re.match(r"^Option\s*C\s*:", line, re.IGNORECASE):
                current_field = "option_c"
                option_c = re.sub(
                    r"^Option\s*C\s*:",
                    "",
                    line,
                    flags=re.IGNORECASE
                ).strip()

            elif re.match(r"^Option\s*D\s*:", line, re.IGNORECASE):
                current_field = "option_d"
                option_d = re.sub(
                    r"^Option\s*D\s*:",
                    "",
                    line,
                    flags=re.IGNORECASE
                ).strip()

            elif re.match(r"^Correct\s*Option\s*:", line, re.IGNORECASE):
                current_field = "correct_option"
                correct_option = re.sub(
                    r"^Correct\s*Option\s*:",
                    "",
                    line,
                    flags=re.IGNORECASE
                ).strip()

            elif re.match(r"^Suggestion\s*:", line, re.IGNORECASE):
                current_field = "suggestion"
                suggestion = re.sub(
                    r"^Suggestion\s*:",
                    "",
                    line,
                    flags=re.IGNORECASE
                ).strip()

            else:
                if current_field == "question":
                    question += " " + line

                elif current_field == "option_a":
                    option_a += " " + line

                elif current_field == "option_b":
                    option_b += " " + line

                elif current_field == "option_c":
                    option_c += " " + line

                elif current_field == "option_d":
                    option_d += " " + line

                elif current_field == "suggestion":
                    suggestion += " " + line

        if question:
            data.append({
                "id": str(uuid.uuid4()),
                "question": clean_latex_text(question),
                "option_a": clean_latex_text(option_a),
                "option_b": clean_latex_text(option_b),
                "option_c": clean_latex_text(option_c),
                "option_d": clean_latex_text(option_d),
                "correct_option": clean_latex_text(correct_option).upper(),
                "suggestion": clean_latex_text(suggestion)
            })

    return data


# ======================================
# HOME PAGE - IMAGE OR PDF UPLOAD
# ======================================
@app.route("/", methods=["GET", "POST"])
def index():

    extracted_text = ""

    if request.method == "POST":

        uploaded_file = request.files.get("file")

        # Backward support if your old index.html still uses name="image"
        if not uploaded_file:
            uploaded_file = request.files.get("image")

        if not uploaded_file:
            return render_template(
                "index.html",
                extracted_text="No file uploaded."
            )

        filename = uploaded_file.filename.lower()
        file_bytes = uploaded_file.read()

        if not file_bytes:
            return render_template(
                "index.html",
                extracted_text="Uploaded file is empty."
            )

        try:
            if filename.endswith(".pdf"):
                extracted_text = extract_text_from_pdf_bytes(file_bytes)

            elif filename.endswith(".png"):
                extracted_text = extract_text_from_image_bytes(
                    image_bytes=file_bytes,
                    mime_type="image/png"
                )

            elif filename.endswith(".webp"):
                extracted_text = extract_text_from_image_bytes(
                    image_bytes=file_bytes,
                    mime_type="image/webp"
                )

            elif filename.endswith(".jpg") or filename.endswith(".jpeg"):
                extracted_text = extract_text_from_image_bytes(
                    image_bytes=file_bytes,
                    mime_type="image/jpeg"
                )

            else:
                return render_template(
                    "index.html",
                    extracted_text="Unsupported file type. Please upload PDF, JPG, JPEG, PNG, or WEBP."
                )

            data = parse_mcq_response(extracted_text)

            with open(DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=4, ensure_ascii=False)

            return redirect(url_for("edit"))

        except Exception as e:
            return render_template(
                "index.html",
                extracted_text=f"Error while processing file: {str(e)}"
            )

    return render_template(
        "index.html",
        extracted_text=extracted_text
    )


# ======================================
# EDIT PAGE
# ======================================
@app.route("/edit")
def edit():

    with open(DATA_FILE, "r", encoding="utf-8") as f:
        raw_data = json.load(f)

    data = [normalize_item(item) for item in raw_data]

    return render_template(
        "edit.html",
        questions=data
    )


# ======================================
# UPDATE QUESTION
# ======================================
@app.route("/update/<question_id>", methods=["POST"])
def update(question_id):

    with open(DATA_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    for item in data:

        if item["id"] == question_id:

            item["question"] = clean_latex_text(
                request.form.get("question")
            )

            item["option_a"] = clean_latex_text(
                request.form.get("option_a")
            )

            item["option_b"] = clean_latex_text(
                request.form.get("option_b")
            )

            item["option_c"] = clean_latex_text(
                request.form.get("option_c")
            )

            item["option_d"] = clean_latex_text(
                request.form.get("option_d")
            )

            item["correct_option"] = clean_latex_text(
                request.form.get("correct_option")
            ).upper()

            item["suggestion"] = clean_latex_text(
                request.form.get("suggestion")
            )

            break

    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

    return redirect(url_for("edit"))


# ======================================
# DELETE QUESTION
# ======================================
@app.route("/delete/<question_id>")
def delete(question_id):

    with open(DATA_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    data = [
        item for item in data
        if item["id"] != question_id
    ]

    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

    return redirect(url_for("edit"))


# ======================================
# CLEAR ALL
# ======================================
@app.route("/clear")
def clear():

    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump([], f, indent=4, ensure_ascii=False)

    return redirect(url_for("index"))


# ======================================
# DOWNLOAD EXCEL
# SAME FORMAT AS sample_questions
# ONLY COLUMNS + DATA ROWS
# ======================================
@app.route("/download")
def download():

    with open(DATA_FILE, "r", encoding="utf-8") as f:
        raw_data = json.load(f)

    data = [normalize_item(item) for item in raw_data]

    wb = Workbook()
    ws = wb.active
    ws.title = "Questions"

    # Header row exactly like sample_questions
    ws.append(EXCEL_COLUMNS)

    # Data rows only
    for item in data:
        ws.append([
            excel_safe_text(item.get("question", "")),
            excel_safe_text(item.get("option_a", "")),
            excel_safe_text(item.get("option_b", "")),
            excel_safe_text(item.get("option_c", "")),
            excel_safe_text(item.get("option_d", "")),
            excel_safe_text(item.get("correct_option", "")),
            excel_safe_text(item.get("suggestion", ""))
        ])

    # Simple formatting only, no extra headings
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    column_widths = {
        "A": 70,
        "B": 35,
        "C": 35,
        "D": 35,
        "E": 35,
        "F": 18,
        "G": 70
    }

    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="top"
            )

    excel_file = "mcq_questions.xlsx"

    wb.save(excel_file)

    return send_file(
        excel_file,
        as_attachment=True
    )


# ======================================
# RUN APP
# ======================================
if __name__ == "__main__":
    app.run(debug=True)