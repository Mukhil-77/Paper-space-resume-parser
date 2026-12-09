import io
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse
from pydantic import BaseModel
from pypdf import PdfReader

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)

MAX_BYTES = 4 * 1024 * 1024

SKILL_GROUPS = {
    "Languages": [
        "Python", "Java", "JavaScript|ES6", "TypeScript", "C++", "C#", "Go", "Rust", "Kotlin",
        "Swift", "PHP", "Ruby", "Scala", "MATLAB", "SQL", "Bash|Shell Scripting", "Dart",
    ],
    "Web": [
        "HTML", "CSS", "React|React.js|ReactJS", "Next.js|NextJS", "Angular", "Vue.js|VueJS|Vue",
        "Node.js|NodeJS", "Express|Express.js", "Django", "Flask", "FastAPI", "Spring Boot",
        "Tailwind CSS|Tailwind", "Bootstrap", "REST API|RESTful|REST APIs", "GraphQL", "jQuery",
        "Vite", "Redux",
    ],
    "Data & AI": [
        "Machine Learning|ML", "Deep Learning", "NLP|Natural Language Processing",
        "Computer Vision", "TensorFlow", "PyTorch", "Keras", "scikit-learn|sklearn|scikit learn",
        "Pandas", "NumPy", "Matplotlib", "Seaborn", "XGBoost", "OpenCV", "Hugging Face",
        "LangChain", "RAG", "LLM|LLMs", "Power BI", "Tableau", "Excel", "Data Analysis",
        "Data Visualization", "Spark|PySpark", "Hadoop", "Streamlit",
    ],
    "Databases": [
        "MySQL", "PostgreSQL|Postgres", "MongoDB", "SQLite", "Redis", "Firebase", "Oracle",
        "Elasticsearch", "Supabase",
    ],
    "Cloud & DevOps": [
        "AWS", "Azure", "GCP|Google Cloud", "Docker", "Kubernetes|k8s", "Git", "GitHub",
        "CI/CD", "Jenkins", "Linux", "Terraform", "Vercel", "Nginx", "Heroku",
    ],
    "Security": [
        "Cybersecurity|Cyber Security", "Network Security", "Wireshark", "Nmap", "Metasploit",
        "Burp Suite", "Snort", "Suricata", "Penetration Testing|Pentesting", "SIEM", "OWASP",
        "Intrusion Detection|IDS", "Security Onion", "Kali Linux",
    ],
    "Tools & Practices": [
        "Jira", "Figma", "Postman", "VS Code", "Selenium", "Agile", "Scrum", "OOP",
        "Data Structures", "Algorithms", "Unit Testing", "Pytest",
    ],
    "Soft Skills": [
        "Leadership", "Communication", "Teamwork", "Problem Solving", "Project Management",
        "Time Management", "Critical Thinking",
    ],
}
CASE_SENSITIVE = {"Go", "ML", "RAG", "IDS", "OOP", "k8s"}


def build_index():
    index = []
    for group, entries in SKILL_GROUPS.items():
        for entry in entries:
            names = entry.split("|")
            alts = "|".join(re.escape(n) for n in sorted(names, key=len, reverse=True))
            body = "(?-i:" + alts + ")" if names[0] in CASE_SENSITIVE else alts
            pattern = r"(?<![\w+#.])(?:" + body + r")(?![\w+#])"
            index.append((names[0], group, re.compile(pattern, re.I)))
    return index


SKILL_INDEX = build_index()

HEADINGS = {
    "summary": r"(?:professional\s+|career\s+)?(?:summary|profile|objective)|about(?:\s+me)?",
    "education": r"education(?:al)?(?:\s+(?:background|qualifications?))?|academics?(?:\s+background)?|qualifications?",
    "experience": r"(?:work\s+|professional\s+|relevant\s+)?(?:experience|employment(?:\s+history)?)|internships?|work\s+history",
    "skills": r"(?:technical\s+|core\s+|key\s+)?(?:skills|competencies|technologies|tech\s+stack)(?:\s+summary)?",
    "projects": r"(?:academic\s+|personal\s+|key\s+|major\s+)?projects?",
    "certifications": r"certifications?(?:\s+(?:&|and)\s+\w+)?|licen[sc]es|courses|training",
    "achievements": r"achievements?|awards?(?:\s+(?:&|and)\s+\w+)?|honou?rs|accomplishments|extracurricular(?:\s+activities)?",
    "languages": r"languages?(?:\s+known)?",
}
HEAD_RE = {k: re.compile(v, re.I) for k, v in HEADINGS.items()}

MON = r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?"
DATE = r"(?:" + MON + r"[\s,'’-]*)?(?:19|20)\d{2}"
RANGE_RE = re.compile(
    r"(" + DATE + r")\s*(?:-|–|—|to)\s*(" + DATE + r"|present|current|now|ongoing|till\s+date)",
    re.I,
)
MONTHS = {m: i + 1 for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split())}

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(
    r"(?<![\w/])(?:\+?\d{1,3}[\s.-]?)?(?:\(\d{2,4}\)[\s.-]?)?\d{3,5}[\s.-]?\d{3,5}(?:[\s.-]?\d{2,4})?(?![\w/])"
)
URL_RE = re.compile(
    r"(?:https?://|www\.)[^\s,;|)>\]]+|(?:linkedin\.com|github\.com)/[^\s,;|)>\]]+", re.I
)
BULLET_RE = re.compile(r"^(?:[•\-*▪◦‣·>–]\s+|•\s*)")
DEGREE_RE = re.compile(
    r"(?i:bachelor|master|diploma|higher secondary|ph\.?d|\bmba\b|\b12th|\b10th|\bhsc\b|\bsslc\b)"
    r"|\b(?:B\.?\s?Tech|M\.?\s?Tech|B\.?E\.?|M\.?E\.?|B\.?\s?Sc|M\.?\s?Sc|BCA|MCA|B\.?\s?Com|M\.?\s?Com|B\.?A\.?|M\.?A\.?)(?![A-Za-z])"
)
TITLE_RE = re.compile(
    r"\b(?:engineer|developer|intern|analyst|manager|lead|scientist|consultant|designer|architect|administrator|associate|trainee|director|officer|specialist)\b",
    re.I,
)
INST_RE = re.compile(r"\b(?:university|college|institute|school|academy|polytechnic)\b", re.I)
SCORE_RE = re.compile(r"\b(?:cgpa|gpa)\s*[:\-]?\s*\d+(?:\.\d+)?(?:\s*/\s*\d+)?|\b\d{2,3}(?:\.\d+)?\s*%", re.I)
LOC_RE = re.compile(r"\b([A-Z][a-z]+(?: [A-Z][a-z]+)?),\s*([A-Z][A-Za-z]+(?: [A-Z][a-z]+)?)\b")
NAME_STOP = re.compile(r"resume|curriculum|vitae|\bcv\b|contact|@|\d|http|www\.|linkedin|github", re.I)


class TextBody(BaseModel):
    text: str


def read_pdf(data):
    try:
        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted and not reader.decrypt(""):
            raise ValueError("encrypted")
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    except Exception as exc:
        raise HTTPException(422, "Could not read this PDF. It may be encrypted or corrupted.") from exc


def read_docx(data):
    try:
        doc = Document(io.BytesIO(data))
    except Exception as exc:
        raise HTTPException(422, "Could not read this DOCX file.") from exc
    parts = []
    seen_header = set()
    for section in doc.sections:
        for p in section.header.paragraphs:
            if p.text.strip() and p.text not in seen_header:
                seen_header.add(p.text)
                parts.append(p.text)
    for child in doc.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            parts.append(Paragraph(child, doc).text)
        elif tag == "tbl":
            for row in Table(child, doc).rows:
                seen, cells = set(), []
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    cells.append(cell.text)
                parts.append("\n".join(cells))
    return "\n".join(parts)


def extract_text(filename, data):
    name = filename.lower()
    if name.endswith(".pdf"):
        return read_pdf(data)
    if name.endswith(".docx"):
        return read_docx(data)
    if name.endswith(".txt"):
        return data.decode("utf-8", errors="ignore")
    raise HTTPException(415, "Unsupported file type. Upload a PDF, DOCX or TXT resume.")


def normalise(text):
    text = re.sub(r"[\uf000-\uf0ff\u25cf\u25aa\u25e6\u2023]", "•", text)
    text = text.replace("\u00a0", " ")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.splitlines()]
    return [ln for ln in lines if ln]


def strip_bullet(line):
    return BULLET_RE.sub("", line).strip()


def clean(text):
    text = re.sub(SCORE_RE, "", text)
    text = re.sub(r"(?:19|20)\d{2}", "", text)
    text = re.sub(r"\(\s*[-–—]?\s*\)", "", text)
    return re.sub(r"\s+", " ", text).strip(" ,;:|-–—()")


def heading_of(line):
    t = re.sub(r"^[\W\d_]+", "", line.strip())
    t = re.sub(r"[\s:–\-|]+$", "", t)
    if not t or len(t) > 40:
        return None
    for key, rx in HEAD_RE.items():
        if rx.fullmatch(t):
            return key
    return None


def split_sections(lines):
    sections = {"header": []}
    current = "header"
    for ln in lines:
        key = heading_of(ln)
        if key:
            current = key
            sections.setdefault(key, [])
            continue
        sections[current].append(ln)
    return sections


def find_name(lines, email):
    for ln in lines[:10]:
        t = re.sub(r"\s*[|•·,].*$", "", ln).strip()
        words = t.split()
        if (
            1 <= len(words) <= 4
            and len(t) >= 3
            and not NAME_STOP.search(t)
            and not heading_of(t)
            and all(re.fullmatch(r"[A-Za-z][A-Za-z.'’-]*", w) for w in words)
        ):
            return t.title() if t.isupper() else t
    if email:
        local = re.sub(r"\d+", " ", email.split("@")[0])
        return " ".join(w.capitalize() for w in re.split(r"[._\-\s]+", local) if w)
    return ""


def find_phone(lines):
    for ln in lines[:20] + lines[20:]:
        for m in PHONE_RE.finditer(ln):
            digits = re.sub(r"\D", "", m.group())
            if 10 <= len(digits) <= 13 and not re.search(r"(?:19|20)\d{2}\s*[-–]\s*(?:19|20)\d{2}", m.group()):
                return m.group().strip()
    return ""


def find_links(text):
    links = {"linkedin": "", "github": "", "other": []}
    for raw in URL_RE.findall(text):
        url = raw.rstrip(".")
        full = url if url.lower().startswith("http") else "https://" + url
        low = full.lower()
        if "linkedin.com" in low and not links["linkedin"]:
            links["linkedin"] = full
        elif "github.com" in low and not links["github"]:
            links["github"] = full
        elif full not in links["other"] and "linkedin.com" not in low and "github.com" not in low:
            links["other"].append(full)
    links["other"] = links["other"][:4]
    return links


def find_location(header_lines):
    for ln in header_lines[:8]:
        for part in re.split(r"\s*[|•·]\s*", ln):
            part = part.strip()
            if LOC_RE.fullmatch(part) and not INST_RE.search(part):
                return part
    return ""


def extract_skills(text):
    grouped = {}
    for canonical, group, rx in SKILL_INDEX:
        if rx.search(text):
            grouped.setdefault(group, []).append(canonical)
    return grouped


def other_skills(lines, known):
    seen = {s.lower() for s in known}
    out = []
    for ln in lines:
        body = ln.split(":", 1)[1] if ":" in ln else ln
        for tok in re.split(r"[,•|;·●▪]", body):
            tok = tok.strip(" -–.()")
            if not (1 < len(tok) <= 28 and len(tok.split()) <= 3 and re.search(r"[A-Za-z]", tok)):
                continue
            if tok.lower() in seen or any(rx.fullmatch(tok) for _, _, rx in SKILL_INDEX):
                continue
            seen.add(tok.lower())
            out.append(tok)
    return out[:20]


def to_index(token, end):
    if re.match(r"present|current|now|ongoing|till", token.strip(), re.I):
        today = date.today()
        return today.year * 12 + today.month
    year = int(re.search(r"(?:19|20)\d{2}", token).group())
    m = re.match(r"\s*([A-Za-z]{3})", token)
    month = MONTHS.get(m.group(1).lower()) if m else None
    return year * 12 + (month or (12 if end else 1))


def experience_years(lines):
    spans = []
    for ln in lines:
        for m in RANGE_RE.finditer(ln):
            start, end = to_index(m.group(1), False), to_index(m.group(2), True)
            if end >= start:
                spans.append((start, end))
    spans.sort()
    total, cur_s, cur_e = 0, None, None
    for s, e in spans:
        if cur_e is None or s > cur_e:
            if cur_e is not None:
                total += cur_e - cur_s
            cur_s, cur_e = s, e
        else:
            cur_e = max(cur_e, e)
    if cur_e is not None:
        total += cur_e - cur_s
    return round(total / 12, 1)


def parse_education(lines):
    out, cur = [], None
    for ln in lines:
        text = strip_bullet(ln)
        years = re.findall(r"(?:19|20)\d{2}", text)
        has_deg, has_inst = bool(DEGREE_RE.search(text)), bool(INST_RE.search(text))
        wants_new = cur is None or (has_deg and cur["degree"]) or (has_inst and not has_deg and cur["institution"])
        if (has_deg or has_inst) and wants_new:
            cur = {"degree": "", "institution": "", "period": "", "score": ""}
            out.append(cur)
        if cur is None:
            continue
        for part in re.split(r"\s*[,|]\s*|\s+[-–—]\s+", text):
            if DEGREE_RE.search(part) and not cur["degree"]:
                cur["degree"] = clean(part)
            elif INST_RE.search(part) and not cur["institution"]:
                cur["institution"] = clean(part)
        if years and not cur["period"]:
            cur["period"] = years[0] if len(years) == 1 else f"{years[0]} – {years[-1]}"
        score = SCORE_RE.search(text)
        if score and not cur["score"]:
            cur["score"] = score.group().strip()
    return [e for e in out if e["degree"] or e["institution"]][:6]


def parse_experience(lines):
    out, cur, pending = [], None, None
    for ln in lines:
        bullet = bool(BULLET_RE.match(ln))
        text = strip_bullet(ln)
        rng = RANGE_RE.search(text)
        if rng and not bullet:
            rest = clean(RANGE_RE.sub("", text))
            rest_is_title = bool(TITLE_RE.search(rest)) and not (pending and TITLE_RE.search(pending) and not TITLE_RE.search(rest))
            first, second = (rest, pending or "") if rest_is_title else (pending or "", rest)
            cur = {
                "title": first or second,
                "company": second if first else "",
                "period": rng.group(0).strip(),
                "details": [],
            }
            out.append(cur)
            pending = None
        elif bullet or (cur and len(text) > 70):
            if cur:
                cur["details"].append(text)
        elif cur and not cur["details"] and not cur["company"]:
            cur["company"] = text
        else:
            pending = text
    return out[:10]


def parse_projects(lines):
    out = []
    for ln in lines:
        bullet = bool(BULLET_RE.match(ln))
        text = strip_bullet(ln)
        if not bullet and len(text) <= 80 and (not out or out[-1]["description"]):
            out.append({"name": text, "description": []})
        elif out:
            out[-1]["description"].append(text)
    return out[:8]


def simple_list(lines, limit=12):
    return [strip_bullet(ln) for ln in lines if len(strip_bullet(ln)) > 3][:limit]


def spoken_languages(lines):
    out = []
    for ln in lines:
        for tok in re.split(r"[,•|;·()/]", ln):
            tok = tok.strip(" -–.")
            if 2 < len(tok) <= 20 and len(tok.split()) <= 2 and re.fullmatch(r"[A-Za-z ]+", tok):
                out.append(tok)
    return out[:8]


def parse_text(raw):
    lines = normalise(raw)
    if len(" ".join(lines)) < 40:
        raise HTTPException(422, "No readable text found. Scanned or image-only resumes are not supported.")
    joined = "\n".join(lines)
    sections = split_sections(lines)

    email_match = EMAIL_RE.search(joined)
    email = email_match.group() if email_match else ""

    skills = extract_skills(joined)
    extra = other_skills(sections.get("skills", []), [s for v in skills.values() for s in v])
    if extra:
        skills["Other"] = extra

    education = parse_education(sections.get("education", []))
    experience = parse_experience(sections.get("experience", []))
    projects = parse_projects(sections.get("projects", []))
    summary = " ".join(strip_bullet(ln) for ln in sections.get("summary", []))[:600]
    links = find_links(joined)
    name = find_name(lines, email)
    phone = find_phone(lines)

    skill_total = sum(len(v) for v in skills.values())
    score = (
        (15 if name else 0)
        + (15 if email else 0)
        + (10 if phone else 0)
        + (20 if skill_total >= 3 else 8 if skill_total else 0)
        + (15 if education else 0)
        + (10 if experience else 0)
        + (5 if projects else 0)
        + (5 if summary else 0)
        + (5 if links["linkedin"] or links["github"] else 0)
    )

    return {
        "name": name,
        "email": email,
        "phone": phone,
        "location": find_location(sections["header"]),
        "links": links,
        "summary": summary,
        "skills": skills,
        "skill_count": skill_total,
        "education": education,
        "experience": experience,
        "projects": projects,
        "certifications": simple_list(sections.get("certifications", [])),
        "achievements": simple_list(sections.get("achievements", [])),
        "languages": spoken_languages(sections.get("languages", [])),
        "experience_years": experience_years(sections.get("experience", [])),
        "score": min(score, 100),
        "word_count": len(joined.split()),
        "text": joined[:20000],
    }


INDEX_FILE = Path(__file__).resolve().parent.parent / "public" / "index.html"


async def process_upload(upload):
    data = await upload.read()
    if not data:
        raise HTTPException(400, "The uploaded file is empty.")
    if len(data) > MAX_BYTES:
        raise HTTPException(413, "File is larger than 4 MB.")
    filename = upload.filename or ""
    return {"file": filename, "size": len(data), "data": parse_text(extract_text(filename, data))}


def process_skills(text):
    grouped = extract_skills(str(text)[:20000])
    return {"skills": [s for group in grouped.values() for s in group]}


@app.get("/", include_in_schema=False)
def home():
    return FileResponse(INDEX_FILE)


@app.get("/api/health")
@app.get("/health", include_in_schema=False)
def health():
    return {"status": "ok"}


@app.post("/api/parse")
@app.post("/parse", include_in_schema=False)
async def parse(file: UploadFile = File(...)):
    return await process_upload(file)


@app.post("/api/skills")
@app.post("/skills", include_in_schema=False)
def skills(body: TextBody):
    return process_skills(body.text)


@app.post("/{path:path}", include_in_schema=False)
async def post_fallback(request: Request):
    if request.headers.get("content-type", "").startswith("multipart/"):
        form = await request.form()
        upload = form.get("file")
        if upload is None or not hasattr(upload, "read"):
            raise HTTPException(400, "No file received.")
        return await process_upload(upload)
    try:
        payload = await request.json()
        return process_skills(payload["text"])
    except Exception as exc:
        raise HTTPException(400, "Invalid request.") from exc


@app.get("/{path:path}", include_in_schema=False)
def get_fallback(path: str):
    if path.startswith("api") or path.endswith("health"):
        return {"status": "ok"}
    return FileResponse(INDEX_FILE)
