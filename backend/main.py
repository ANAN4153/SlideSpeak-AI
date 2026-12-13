import asyncio
import io
import json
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
    version="2.1.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "https://slide-speak-ai.vercel.app",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Use /api/chat so the rules can go in a real system message.
# Keep the existing 1.5B model if disk space is limited.
# Optional upgrade: qwen2.5:3b is about 1.9 GB.
OLLAMA_URL = "http://127.0.0.1:11434/api/chat"
MODEL_NAME = "qwen2.5:1.5b"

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
        "model": MODEL_NAME,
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

SYSTEM_PROMPT = f"""You rewrite ONE presentation slide as a short spoken-English script.

Rules:
- Use only facts written between <slide> and </slide>.
- Do not add facts, examples, statistics, names, or explanations.
- Ignore codes, IDs, and unexplained abbreviations.
- Start directly with the slide's first point. Never use a greeting.
- Never say "today", "in this presentation", or "thank you".
- Output plain text only: no heading, markdown, or bullet points.
- If there is not enough information, output exactly: {INSUFFICIENT}

Example slide:
<slide>
Types of Maritime Transportation
Container shipping: packaged goods
Bulk shipping: raw materials
</slide>
Example output:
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


def call_ollama(messages, max_tokens):
    payload = {
        "model": MODEL_NAME,
        "messages": messages,
        "stream": False,
        "options": {
            "temperature": 0.2,
            "num_ctx": 4096,
            "num_predict": max_tokens,
        },
    }

    request = urllib.request.Request(
        OLLAMA_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )

    try:
        with urllib.request.urlopen(request, timeout=180) as response:
            result = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as error:
        detail = error.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Ollama API error: {error.code} - {detail}")
    except urllib.error.URLError as error:
        raise RuntimeError(f"Cannot connect to Ollama: {error.reason}")

    return result.get("message", {}).get("content", "").strip()


def generate_speech(slide, style, target_words):
    lines = clean_slide_lines(slide["content"])
    slide_content = "\n".join(lines)
    source_words = len(re.findall(r"[A-Za-z']+", slide_content))

    # Do not ask the model to expand a title into a full script.
    # That is exactly what forces it to invent information.
    if source_words < 12:
        return INSUFFICIENT

    # Never demand far more words than the slide can support.
    effective_target = max(25, min(target_words, int(source_words * 1.6)))

    user_prompt = f"""Style: {style}
Target length: about {effective_target} words. Shorter is fine.

<slide>
{slide_content[:4000]}
</slide>

Rewrite only the information above as a spoken script."""

    messages = [
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": user_prompt},
    ]
    max_tokens = min(320, int(effective_target * 1.8) + 30)

    script = clean_script(call_ollama(messages, max_tokens))

    # One stricter retry if the model invented a number.
    bad_numbers = invented_numbers(script, slide_content)
    if bad_numbers:
        messages.append({"role": "assistant", "content": script})
        messages.append(
            {
                "role": "user",
                "content": (
                    "Your script contained numbers that are not in the slide: "
                    + ", ".join(sorted(bad_numbers))
                    + ". Rewrite it without adding any new facts or numbers."
                ),
            }
        )
        script = clean_script(call_ollama(messages, max_tokens))

    if not script or invented_numbers(script, slide_content):
        # Safe fallback: present the slide points without inventing anything.
        return " ".join(
            line if line.endswith((".", "!", "?")) else line + "."
            for line in lines[1:]
        ) or INSUFFICIENT

    return script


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

        results = []
        for slide in slides:
            script = await asyncio.to_thread(
                generate_speech, slide, style, words_per_slide
            )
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
            "model": MODEL_NAME,
            "slides": results,
        }

    except HTTPException:
        raise
    except Exception as error:
        raise HTTPException(
            status_code=500,
            detail=f"AI processing failed: {str(error)}",
        )