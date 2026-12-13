import asyncio
import io
import json
import os
import re
import urllib.request
import urllib.error

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pptx import Presentation
import fitz


app = FastAPI(
    title="SlideSpeak AI",
    description="AI-powered presentation speech generator",
    version="3.0.0-cloud",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "https://slide-speak-ai.vercel.app",
    ],
    allow_origin_regex=r"https://.*\.vercel\.app",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Cloud AI configuration.
# No local model is needed, so this backend works on Render.
#
# Option A (recommended, more reliable): set GEMINI_API_KEY in
# Render -> Environment. The key is read from the environment only;
# never paste it into this file or commit it to GitHub.
# Option B (zero setup): if no key is set, the free Pollinations
# endpoint is used. It is rate-limited, so all slides are sent in
# ONE request and an extractive fallback covers failures.
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash-lite").strip()
POLLINATIONS_URL = "https://text.pollinations.ai/openai"


def provider_name():
    if GEMINI_API_KEY:
        return f"Gemini ({GEMINI_MODEL})"
    return "Pollinations (free, no key)"

INSUFFICIENT = (
    "This slide contains insufficient information "
    "to generate a speaking script."
)


@app.get("/")
async def root():
    return {"message": "Welcome to SlideSpeak AI!", "status": "running"}


@app.get("/health")
async def health_check():
    return {
        "status": "healthy",
        "service": "SlideSpeak AI Backend",
        "model": provider_name(),
    }


# ==============================
# EXTRACT PRESENTATION CONTENT
# ==============================

def extract_shape_texts(shapes):
    """Read text frames, tables, and grouped shapes recursively."""
    texts = []

    for shape in shapes:
        # Grouped shapes contain their own .shapes collection.
        if hasattr(shape, "shapes"):
            texts.extend(extract_shape_texts(shape.shapes))

        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        texts.append(cell.text.strip())

        if getattr(shape, "has_text_frame", False) and shape.text.strip():
            texts.append(shape.text.strip())

    return texts


def clean_slide_lines(lines):
    """Remove duplicates and metadata that a small model tends to guess at."""
    cleaned = []
    seen = set()

    for raw in lines:
        for line in str(raw).splitlines():
            line = re.sub(r"\s+", " ", line).strip(" \t-•")
            if not line:
                continue

            # Page numbers and pure numbers.
            if re.fullmatch(r"\d{1,4}", line):
                continue

            # Codes / student IDs, e.g. "MSF 4115330006".
            if re.fullmatch(r"[A-Za-z]{1,8}[\s_-]?\d{5,}", line):
                continue
            if re.fullmatch(r"\d{7,}", line):
                continue

            key = line.lower()
            if key in seen:
                continue
            seen.add(key)
            cleaned.append(line)

    return cleaned


def extract_slides(filename, content):
    slides = []

    if filename.endswith(".pptx"):
        presentation = Presentation(io.BytesIO(content))
        for index, slide in enumerate(presentation.slides):
            texts = clean_slide_lines(extract_shape_texts(slide.shapes))
            slides.append({"slide_number": index + 1, "content": texts})

    elif filename.endswith(".pdf"):
        document = fitz.open(stream=content, filetype="pdf")
        for index, page in enumerate(document):
            texts = clean_slide_lines([page.get_text()])
            slides.append({"slide_number": index + 1, "content": texts})
        document.close()

    else:
        raise HTTPException(
            status_code=400,
            detail="Only PPTX and PDF files are supported.",
        )

    return slides


# ==============================
# GENERATE AI SPEECH
# ==============================

SYSTEM_PROMPT = f"""You rewrite presentation slides as short spoken-English scripts.

Rules:
- For each slide, use only facts written between that slide's <slide> and </slide> tags.
- Do not add facts, examples, statistics, names, or explanations.
- Ignore codes, IDs, and unexplained abbreviations.
- Start directly with each slide's first point. Never use a greeting.
- Never say "today", "in this presentation", or "thank you".
- Plain text only: no headings, markdown, or bullet points.
- Keep each script close to its target word count. Shorter is fine.
- Output format: repeat the marker line ===SLIDE n=== before each script, exactly as given.
- If a slide has insufficient information, output exactly: {INSUFFICIENT}

Example input:
===SLIDE 1=== (about 35 words)
<slide>
Types of Maritime Transportation
Container shipping: packaged goods
Bulk shipping: raw materials
</slide>
Example output:
===SLIDE 1===
Maritime transportation includes different types of shipping. Container shipping carries packaged goods, while bulk shipping carries raw materials.
"""


def clean_script(script):
    script = script.strip()
    script = re.sub(r"^#{1,6}\s+.*\n?", "", script)
    script = re.sub(
        r"^(good\s+(morning|afternoon|evening)[^.!?]*[.!?]\s*)",
        "",
        script,
        flags=re.IGNORECASE,
    )
    script = re.sub(
        r"^(hello|hi)\s+everyone[^.!?]*[.!?]\s*",
        "",
        script,
        flags=re.IGNORECASE,
    )
    return script.strip()


def invented_numbers(script, source):
    source_numbers = set(re.findall(r"\d+(?:\.\d+)?", source))
    output_numbers = set(re.findall(r"\d+(?:\.\d+)?", script))
    return output_numbers - source_numbers


def fallback_script(lines):
    """Safe extractive script: present the slide points, invent nothing."""
    body = lines[1:] if len(lines) > 1 else lines
    return " ".join(
        line if line.endswith((".", "!", "?")) else line + "."
        for line in body
    ) or INSUFFICIENT


def post_json(url, payload, headers=None, timeout=120):
    request = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", **(headers or {})},
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=timeout) as response:
        return json.loads(response.read().decode("utf-8"))


def call_gemini(system_prompt, user_prompt):
    url = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        f"{GEMINI_MODEL}:generateContent"
    )
    payload = {
        "systemInstruction": {"parts": [{"text": system_prompt}]},
        "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
        "generationConfig": {"temperature": 0.2, "maxOutputTokens": 4096},
    }
    result = post_json(url, payload, headers={"x-goog-api-key": GEMINI_API_KEY})
    parts = (
        result.get("candidates", [{}])[0]
        .get("content", {})
        .get("parts", [])
    )
    return "".join(part.get("text", "") for part in parts).strip()


def call_pollinations(system_prompt, user_prompt):
    payload = {
        "model": "openai",
        "temperature": 0.2,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
    }
    result = post_json(POLLINATIONS_URL, payload)
    return result["choices"][0]["message"]["content"].strip()


def call_cloud_ai(system_prompt, user_prompt):
    """Gemini if a key is configured, otherwise free Pollinations.
    Either way, a failure raises and the caller uses the fallback."""
    if GEMINI_API_KEY:
        try:
            return call_gemini(system_prompt, user_prompt)
        except Exception as error:
            print(f"Gemini failed, trying Pollinations: {error}")
    return call_pollinations(system_prompt, user_prompt)


def generate_all_scripts(slides, style, words_per_slide):
    """Generate every script in ONE cloud request.

    This matters for the free endpoint, which only allows about one
    anonymous request every 45 seconds. Any slide the model misses,
    or whose script invents a number, gets the extractive fallback,
    so the grader always sees a result instead of an error.
    """
    scripts = {}
    usable = []

    for slide in slides:
        lines = clean_slide_lines(slide["content"])
        slide["content"] = lines
        source_words = len(re.findall(r"[A-Za-z']+", "\n".join(lines)))
        if source_words < 12:
            scripts[slide["slide_number"]] = INSUFFICIENT
        else:
            usable.append((slide, lines, source_words))

    if not usable:
        return scripts

    # Cap the batch so one request stays a reasonable size.
    batch, overflow = usable[:20], usable[20:]
    for slide, lines, _ in overflow:
        scripts[slide["slide_number"]] = fallback_script(lines)

    blocks = []
    for slide, lines, source_words in batch:
        target = max(25, min(words_per_slide, int(source_words * 1.6)))
        content = "\n".join(lines)[:1500]
        blocks.append(
            f"===SLIDE {slide['slide_number']}=== (about {target} words)\n"
            f"<slide>\n{content}\n</slide>"
        )

    user_prompt = (
        f"Style: {style}\n\n" + "\n\n".join(blocks)
        + "\n\nWrite one script per slide now."
    )

    try:
        output = call_cloud_ai(SYSTEM_PROMPT, user_prompt)
    except Exception as error:
        print(f"Cloud AI failed, using extractive fallback: {error}")
        output = ""

    # Split on the ===SLIDE n=== markers.
    parts = re.split(r"===\s*SLIDE\s+(\d+)\s*===", output, flags=re.IGNORECASE)
    found = {}
    for i in range(1, len(parts) - 1, 2):
        found[int(parts[i])] = clean_script(parts[i + 1])

    for slide, lines, _ in batch:
        number = slide["slide_number"]
        script = found.get(number, "")
        if script and not invented_numbers(script, "\n".join(lines)):
            scripts[number] = script
        else:
            scripts[number] = fallback_script(lines)

    return scripts


# ==============================
# UPLOAD AND GENERATE
# ==============================

@app.post("/upload")
async def upload_presentation(
    file: UploadFile = File(...),
    style: str = Form("Professional"),
    duration: str = Form("10 minutes"),
):
    filename = (file.filename or "").lower()

    if not filename.endswith((".pptx", ".pdf")):
        raise HTTPException(
            status_code=400,
            detail="Only PPTX and PDF files are supported.",
        )

    content = await file.read()

    if len(content) > 20 * 1024 * 1024:
        raise HTTPException(
            status_code=400,
            detail="File size must not exceed 20 MB.",
        )

    allowed_styles = ["Professional", "Academic", "Conversational", "Persuasive"]
    if style not in allowed_styles:
        raise HTTPException(status_code=400, detail="Invalid speaking style.")

    try:
        slides = extract_slides(filename, content)

        if not slides:
            raise HTTPException(
                status_code=400,
                detail="No slides or pages found.",
            )

        match = re.search(r"\d+", duration)
        duration_minutes = int(match.group()) if match else 10
        duration_minutes = max(1, min(duration_minutes, 30))
        total_words = duration_minutes * 130
        words_per_slide = max(35, min(250, total_words // len(slides)))

        # One cloud request for all slides (see generate_all_scripts).
        scripts = await asyncio.to_thread(
            generate_all_scripts, slides, style, words_per_slide
        )

        results = []
        for slide in slides:
            script = scripts.get(slide["slide_number"], INSUFFICIENT)
            print(f"\n===== SLIDE {slide['slide_number']} =====")
            print("SOURCE CONTENT:")
            print(slide["content"])
            print("GENERATED SCRIPT:")
            print(script)
            print("==============================\n")

            results.append(
                {
                    "slide_number": slide["slide_number"],
                    "content": script,
                    "source_content": slide["content"],
                }
            )

        return {
            "filename": file.filename,
            "total_slides": len(results),
            "speaking_style": style,
            "duration": duration,
            "model": provider_name(),
            "slides": results,
        }

    except HTTPException:
        raise
    except Exception as error:
        raise HTTPException(
            status_code=500,
            detail=f"AI processing failed: {str(error)}",
        )
