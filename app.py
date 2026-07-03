from __future__ import annotations

import cgi
import io
import json
import mimetypes
import re
import sys
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor
except ImportError:  # pragma: no cover - surfaced clearly in the UI/API.
    Document = None


ROOT = Path(__file__).resolve().parent
STATIC_DIR = ROOT / "static"
CONTACT_EMAIL = "contact@ctl.ox.ac.uk"


DESCRIPTORS = [
    {
        "name": "Academic communication",
        "text": (
            "The ability to communicate to the required academic standard, "
            "principally through writing and, where assessed, speaking."
        ),
    },
    {
        "name": "Disciplinary knowledge",
        "text": (
            "Demonstrating the concepts, theories, evidence and methods that "
            "define the discipline."
        ),
    },
    {
        "name": "Application of disciplinary knowledge",
        "text": (
            "Applying that knowledge and the methods of the discipline to "
            "analyse, interpret or solve subject-specific problems."
        ),
    },
]


REFERENCE_GUIDANCE = [
    "Identify what all students must demonstrate to complete the course successfully.",
    "Distinguish the competence standard from assessment conditions, marking schemes, administrative requirements, attendance, residency, fieldwork or established teaching practices.",
    "Check whether each standard is applicable to all students, clearly relevant to the course, necessary, justified and proportionate.",
    "Separate what is being assessed from how it is assessed. The same competence standard may often be assessed by different methods.",
    "State speaking, listening, handwriting, timed performance or other specific modes only where they are genuinely essential and can be justified.",
    "Record the rationale where a particular assessment form is itself essential to the competence standard.",
]


REFERENCE_RESOURCES = [
    {
        "name": "Centre for Teaching and Learning",
        "detail": "Support for teams designing courses, assessments and competence standards.",
    },
    {
        "name": "EAF policy statement",
        "detail": "Institutional policy context for education and assessment frameworks.",
    },
    {
        "name": "Equality Act 2010",
        "detail": "Legal definition and duties relating to competence standards and reasonable adjustments.",
    },
    {
        "name": "Equality and Human Rights Commission guidance",
        "detail": "Guidance on making competence standards clear, explained, relevant and capable of justification.",
    },
    {
        "name": "Office of the Independent Adjudicator guidance",
        "detail": "Sector guidance relevant to complaints, fairness and assessment practice.",
    },
    {
        "name": "QAA Subject Benchmark Statements",
        "detail": "Subject-level reference points for disciplinary expectations and learning outcomes.",
    },
]


LEVEL_PROFILES = {
    "UG": {
        "level": "undergraduate",
        "knowledge": "secure and appropriately guided",
        "analysis": "analyse familiar and emerging problems using relevant disciplinary methods",
        "judgement": "make reasoned judgements using evidence, concepts and feedback",
    },
    "PGT": {
        "level": "postgraduate taught",
        "knowledge": "advanced and critically informed",
        "analysis": "analyse complex problems using specialist methods and current evidence",
        "judgement": "make independent critical judgements under conditions of complexity",
    },
    "PGR": {
        "level": "postgraduate research",
        "knowledge": "original, independent and research-led",
        "analysis": "design and justify independent inquiry using advanced disciplinary methods",
        "judgement": "make original scholarly judgements that contribute to disciplinary knowledge",
    },
}


STOPWORDS = {
    "about",
    "above",
    "across",
    "after",
    "again",
    "against",
    "also",
    "among",
    "and",
    "another",
    "assessment",
    "assessments",
    "based",
    "been",
    "being",
    "between",
    "both",
    "course",
    "courses",
    "demonstrate",
    "design",
    "different",
    "each",
    "effective",
    "evidence",
    "from",
    "have",
    "include",
    "including",
    "into",
    "knowledge",
    "learning",
    "level",
    "methods",
    "module",
    "modules",
    "must",
    "outcome",
    "outcomes",
    "programme",
    "required",
    "students",
    "their",
    "there",
    "these",
    "through",
    "using",
    "where",
    "which",
    "while",
    "with",
    "within",
}


def clean_text(value: str | None) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def sentence_case(value: str) -> str:
    value = clean_text(value)
    if not value:
        return value
    return value[0].upper() + value[1:]


def extract_keywords(text: str, course_name: str, limit: int = 8) -> list[str]:
    source = f"{course_name} {text}"
    words = re.findall(r"[A-Za-z][A-Za-z\-]{3,}", source.lower())
    counts: dict[str, int] = {}
    for word in words:
        normalized = word.strip("-")
        if normalized in STOPWORDS or len(normalized) < 4:
            continue
        counts[normalized] = counts.get(normalized, 0) + 1

    sorted_words = sorted(counts.items(), key=lambda item: (-item[1], item[0]))
    return [word for word, _count in sorted_words[:limit]]


def infer_modes(text: str) -> list[str]:
    lowered = text.lower()
    modes: list[str] = []
    checks = [
        ("written academic communication", ["essay", "report", "dissertation", "portfolio", "written"]),
        ("oral communication", ["presentation", "viva", "oral", "speaking", "seminar"]),
        ("quantitative or computational analysis", ["data", "statistics", "coding", "algorithm", "model"]),
        ("practical or field-based method", ["lab", "laboratory", "fieldwork", "clinical", "studio", "placement"]),
        ("collaborative professional practice", ["team", "group", "collaborat", "leadership"]),
    ]
    for label, needles in checks:
        if any(needle in lowered for needle in needles):
            modes.append(label)
    return modes or ["academic communication in formats appropriate to the assessment"]


def topic_phrase(course_name: str, keywords: list[str]) -> str:
    if course_name:
        return course_name
    if keywords:
        return ", ".join(keywords[:3])
    return "the course or programme"


def keyword_phrase(keywords: list[str]) -> str:
    if not keywords:
        return "the concepts, evidence and methods identified in the course information"
    if len(keywords) == 1:
        return keywords[0]
    return ", ".join(keywords[:3])


def standard(identifier: str, title: str, descriptor: str, statement: str, rationale: str) -> dict:
    return {
        "id": identifier,
        "title": title,
        "descriptor": descriptor,
        "statement": sentence_case(statement),
        "rationale": sentence_case(rationale),
    }


def generate_v1(course_name: str, level: str, information: str) -> dict:
    profile = LEVEL_PROFILES.get(level, LEVEL_PROFILES["UG"])
    course = topic_phrase(clean_text(course_name), extract_keywords(information, course_name))
    keywords = extract_keywords(information, course_name)
    focus = keyword_phrase(keywords)
    modes = infer_modes(information)
    mode_phrase = ", ".join(modes[:2])

    standards = [
        standard(
            "CS1",
            "Disciplinary knowledge and understanding",
            "Disciplinary knowledge",
            (
                f"Students must demonstrate {profile['knowledge']} understanding of the "
                f"concepts, theories, evidence and methods that define {course}, including "
                f"where relevant {focus}."
            ),
            (
                "This identifies the disciplinary knowledge all students must show, rather "
                "than the particular assessment task used to test it."
            ),
        ),
        standard(
            "CS2",
            "Application, analysis and interpretation",
            "Application of disciplinary knowledge",
            (
                f"Students must apply disciplinary knowledge and methods to "
                f"{profile['analysis']} in relation to {focus}."
            ),
            (
                "This focuses on the academic ability being judged: applying knowledge to "
                "analyse, interpret or solve subject-specific problems."
            ),
        ),
        standard(
            "CS3",
            "Academic communication",
            "Academic communication",
            (
                f"Students must communicate ideas, evidence, methods and judgements to the "
                f"required academic standard through {mode_phrase}."
            ),
            (
                "The standard is framed around communication quality. Specific modes such "
                "as speaking or timed writing should be retained only where essential and justified."
            ),
        ),
        standard(
            "CS4",
            "Critical judgement and justification",
            "Application of disciplinary knowledge",
            (
                f"Students must {profile['judgement']} and explain the rationale for their "
                f"academic, research, design or professional decisions."
            ),
            (
                "This helps distinguish proportionate competence standards from habits of "
                "teaching delivery, assessment format or administrative requirements."
            ),
        ),
    ]

    return {
        "courseName": clean_text(course_name),
        "level": level,
        "generatedAt": datetime.utcnow().isoformat(timespec="seconds") + "Z",
        "standards": standards,
        "resources": REFERENCE_RESOURCES,
        "guidance": REFERENCE_GUIDANCE,
        "descriptors": DESCRIPTORS,
    }


def generate_v2(payload: dict) -> dict:
    course_name = clean_text(payload.get("courseName"))
    level = clean_text(payload.get("level") or "UG")
    information = clean_text(payload.get("information"))
    meta_knowledge = clean_text(payload.get("metaKnowledge"))
    academic_skill = clean_text(payload.get("academicSkill"))
    disciplinary_application = clean_text(payload.get("disciplinaryApplication"))

    profile = LEVEL_PROFILES.get(level, LEVEL_PROFILES["UG"])
    keywords = extract_keywords(information, course_name)
    course = topic_phrase(course_name, keywords)
    focus = keyword_phrase(keywords)
    meta = meta_knowledge or f"the key concepts, theories, evidence and methods in {course}"
    skill = academic_skill or "communicating academic reasoning to the required standard"
    application = disciplinary_application or f"analysing and interpreting subject-specific problems involving {focus}"

    standards = [
        standard(
            "CS1",
            "Meta knowledge and disciplinary understanding",
            "Disciplinary knowledge",
            (
                f"Students must demonstrate {profile['knowledge']} understanding of {meta}, "
                f"showing how this knowledge defines the disciplinary expectations of {course}."
            ),
            (
                "This version makes the expected meta knowledge explicit so that the "
                "standard can be justified against course aims and learning outcomes."
            ),
        ),
        standard(
            "CS2",
            "Assessed academic communication skill",
            "Academic communication",
            (
                f"Students must demonstrate {skill} at the required academic standard, "
                "using a mode of communication only where that mode is itself essential to the course outcome."
            ),
            (
                "This separates the communication competence from the assessment vehicle, "
                "and keeps writing or speaking specific only where the course team can justify it."
            ),
        ),
        standard(
            "CS3",
            "Disciplinary application and judgement",
            "Application of disciplinary knowledge",
            (
                f"Students must apply {meta} to {application}, making reasoned judgements "
                "supported by appropriate disciplinary evidence and methods."
            ),
            (
                "This states the disciplinary use of knowledge being judged, rather than "
                "the teaching activity, assessment condition or administrative process."
            ),
        ),
        standard(
            "CS4",
            "Proportionate evidence of competence",
            "Application of disciplinary knowledge",
            (
                "Students must provide sufficient academic evidence that they have met the "
                "standard in a way that is relevant, justified and proportionate to the course outcome."
            ),
            (
                "This prompts the course team to keep reasonable adjustments and alternative "
                "assessment routes in view unless a particular task form is essential."
            ),
        ),
    ]

    return {
        "courseName": course_name,
        "level": level,
        "generatedAt": datetime.utcnow().isoformat(timespec="seconds") + "Z",
        "standards": standards,
        "resources": REFERENCE_RESOURCES,
        "guidance": REFERENCE_GUIDANCE,
        "descriptors": DESCRIPTORS,
        "answers": {
            "metaKnowledge": meta_knowledge,
            "academicSkill": academic_skill,
            "disciplinaryApplication": disciplinary_application,
        },
        "contact": CONTACT_EMAIL,
    }


def extract_docx_text(data: bytes) -> str:
    if Document is None:
        raise RuntimeError("python-docx is required to read uploaded Word documents.")
    doc = Document(io.BytesIO(data))
    parts: list[str] = []
    for paragraph in doc.paragraphs:
        text = clean_text(paragraph.text)
        if text:
            parts.append(text)
    for table in doc.tables:
        for row in table.rows:
            cells = [clean_text(cell.text) for cell in row.cells if clean_text(cell.text)]
            if cells:
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def make_docx(payload: dict) -> bytes:
    if Document is None:
        raise RuntimeError("python-docx is required to create Word downloads.")

    version = clean_text(payload.get("version") or "v1").upper()
    course_name = clean_text(payload.get("courseName")) or "Course or programme"
    level = clean_text(payload.get("level") or "UG")
    standards = payload.get("standards") or []
    answers = payload.get("answers") or {}
    include_resources = bool(payload.get("includeResources", version == "V2"))

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10.5)
    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        styles[style_name].font.name = "Arial"
        styles[style_name].font.color.rgb = RGBColor(15, 43, 71)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = title.add_run(f"{version} competence standards")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(15, 43, 71)

    subtitle = doc.add_paragraph()
    subtitle.add_run(course_name).bold = True
    subtitle.add_run(f" | Level: {level}")

    doc.add_paragraph(
        "Generated prototype output for academic review. Course teams should check that each "
        "standard is relevant, justified, proportionate and distinct from assessment conditions."
    )

    if answers:
        doc.add_heading("Prompt answers used for V2", level=2)
        prompts = [
            ("Meta knowledge", answers.get("metaKnowledge")),
            ("Academic skill", answers.get("academicSkill")),
            ("Disciplinary application", answers.get("disciplinaryApplication")),
        ]
        for label, value in prompts:
            if clean_text(value):
                paragraph = doc.add_paragraph(style=None)
                paragraph.add_run(f"{label}: ").bold = True
                paragraph.add_run(clean_text(value))

    doc.add_heading("Draft competence standards", level=2)
    for item in standards:
        doc.add_heading(f"{item.get('id', '')}: {item.get('title', '')}".strip(": "), level=3)
        doc.add_paragraph(clean_text(item.get("statement")), style=None)
        rationale = doc.add_paragraph()
        rationale.add_run("Template lens: ").bold = True
        rationale.add_run(clean_text(item.get("rationale")))
        descriptor = doc.add_paragraph()
        descriptor.add_run("Descriptor: ").bold = True
        descriptor.add_run(clean_text(item.get("descriptor")))

    doc.add_heading("Descriptor reference", level=2)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "Descriptor"
    hdr[1].text = "Meaning"
    for descriptor in DESCRIPTORS:
        cells = table.add_row().cells
        cells[0].text = descriptor["name"]
        cells[1].text = descriptor["text"]

    if include_resources:
        doc.add_heading("Further resources", level=2)
        for resource in REFERENCE_RESOURCES:
            paragraph = doc.add_paragraph(style=None)
            paragraph.add_run(f"{resource['name']}: ").bold = True
            paragraph.add_run(resource["detail"])
        doc.add_paragraph(
            f"To discuss competence standards and course or assessment design, contact {CONTACT_EMAIL}."
        )

    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()


class PrototypeHandler(BaseHTTPRequestHandler):
    server_version = "CompetenceStandardsPrototype/0.1"

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        if path == "/":
            self.serve_file(STATIC_DIR / "index.html", "text/html; charset=utf-8")
            return
        if path == "/api/reference":
            self.send_json(
                {
                    "descriptors": DESCRIPTORS,
                    "guidance": REFERENCE_GUIDANCE,
                    "resources": REFERENCE_RESOURCES,
                    "contact": CONTACT_EMAIL,
                }
            )
            return
        if path.startswith("/static/"):
            relative = unquote(path.removeprefix("/static/"))
            target = (STATIC_DIR / relative).resolve()
            if STATIC_DIR.resolve() in target.parents and target.is_file():
                self.serve_file(target)
                return
        self.send_error(HTTPStatus.NOT_FOUND, "Not found")

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/api/generate-v1":
                payload = self.read_json()
                response = generate_v1(
                    payload.get("courseName", ""),
                    payload.get("level", "UG"),
                    payload.get("information", ""),
                )
                self.send_json(response)
                return
            if parsed.path == "/api/generate-v2":
                payload = self.read_json()
                self.send_json(generate_v2(payload))
                return
            if parsed.path == "/api/download":
                payload = self.read_json()
                data = make_docx(payload)
                version = clean_text(payload.get("version") or "v1").lower()
                filename = f"{safe_filename(payload.get('courseName') or 'competence-standards')}-{version}.docx"
                self.send_response(HTTPStatus.OK)
                self.send_header(
                    "Content-Type",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
                self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
                return
            if parsed.path == "/api/extract-upload":
                self.handle_extract_upload()
                return
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
        except Exception as exc:  # pragma: no cover - surfaced to prototype UI.
            self.send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

    def read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length)
        if not body:
            return {}
        return json.loads(body.decode("utf-8"))

    def handle_extract_upload(self) -> None:
        content_type = self.headers.get("Content-Type", "")
        if "multipart/form-data" not in content_type:
            self.send_json({"error": "Expected multipart form upload."}, status=HTTPStatus.BAD_REQUEST)
            return

        form = cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": content_type,
                "CONTENT_LENGTH": self.headers.get("Content-Length", "0"),
            },
        )
        file_item = form["file"] if "file" in form else None
        if file_item is None or not getattr(file_item, "filename", ""):
            self.send_json({"error": "No file was uploaded."}, status=HTTPStatus.BAD_REQUEST)
            return

        filename = file_item.filename
        data = file_item.file.read()
        suffix = Path(filename).suffix.lower()
        if suffix == ".docx":
            text = extract_docx_text(data)
        else:
            text = data.decode("utf-8", errors="replace")

        self.send_json({"filename": filename, "text": text})

    def send_json(self, payload: dict, status: HTTPStatus = HTTPStatus.OK) -> None:
        data = json.dumps(payload, indent=2).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def serve_file(self, path: Path, content_type: str | None = None) -> None:
        if not path.exists() or not path.is_file():
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return
        data = path.read_bytes()
        mime = content_type or mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format: str, *args) -> None:  # noqa: A002 - BaseHTTPRequestHandler API.
        sys.stderr.write("%s - %s\n" % (self.address_string(), format % args))


def safe_filename(value: str) -> str:
    value = clean_text(value).lower()
    value = re.sub(r"[^a-z0-9]+", "-", value).strip("-")
    return value or "competence-standards"


def run(host: str = "127.0.0.1", port: int = 8000) -> None:
    server = ThreadingHTTPServer((host, port), PrototypeHandler)
    print(f"Competence Standards Builder running at http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    selected_port = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
    run(port=selected_port)
