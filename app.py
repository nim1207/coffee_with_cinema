import os, io, uuid
from datetime import datetime
from flask import (Flask, render_template, request,
                   jsonify, session, send_file)
import requests

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
    REPORTLAB_OK = True
except ImportError:
    REPORTLAB_OK = False

try:
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

app = Flask(__name__)
app.secret_key = os.urandom(24)

OLLAMA_URL = "http://localhost:11434/api/generate"
MODEL      = "granite4:micro"

# Server-side store — bypasses 4KB cookie limit
content_store = {}


# ─────────────────────────────────────────────────────────────────────────────
def generate_with_ollama(prompt: str, max_tokens: int = 4000) -> str:
    try:
        resp = requests.post(
            OLLAMA_URL,
            json={
                "model": MODEL,
                "prompt": prompt,
                "stream": False,
                "options": {
                    "temperature": 0.82,   # raised: more vivid, less mechanical
                    "num_predict": max_tokens,
                    "top_p": 0.92,         # nucleus sampling for richer vocab
                    "repeat_penalty": 1.15 # prevent looping / repetition
                }
            },
            timeout=300   # raised to 5 min — needed for 6000-token screenplay
        )
        resp.raise_for_status()
        result = resp.json().get("response", "").strip()
        return result if result else "Error: Model returned an empty response."
    except requests.exceptions.ConnectionError:
        return "Error: Cannot reach Ollama. Make sure `ollama serve` is running."
    except requests.exceptions.Timeout:
        return "Error: Generation timed out. Try shortening your story or restarting Ollama."
    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 404:
            return f"Error: Model not found. Run: ollama pull {MODEL}"
        return f"Error: HTTP {e.response.status_code} from Ollama."
    except Exception as exc:
        return f"Error: {exc}"


# ─────────────────────────────────────────────────────────────────────────────
# IMPROVED SCREENPLAY GENERATION — 3-step chain
# Step A: Build an emotional story outline (acts + beats)
# Step B: Write the full screenplay using that outline
# Step C: Write characters & sound using the final screenplay
# This stops the model from rushing to THE END after 2 pages.
# ─────────────────────────────────────────────────────────────────────────────

def build_screenplay(storyline: str) -> str:

    # ── Step A: Emotional outline ──────────────────────────────────────────
    outline_prompt = f"""You are a story architect who specialises in emotionally resonant screenplays.

STORY CONCEPT:
{storyline}

Create a DETAILED 3-act emotional outline for this story. For each act, list:
- The core dramatic question of the act
- 3-4 scenes with: setting, what happens PHYSICALLY, and what the character FEELS inside
- The emotional turning point that ends the act
- The subtext (what characters WANT to say but don't)

Make it feel human. Real. Include moments of silence, doubt, and unexpected tenderness.

EMOTIONAL OUTLINE:"""

    outline = generate_with_ollama(outline_prompt, max_tokens=1500)

    # ── Step B: Full screenplay using the outline ──────────────────────────
    screenplay_prompt = f"""You are an award-winning screenwriter (think Tarantino's structure, Nolan's subtext, Linklater's dialogue).

ORIGINAL STORY CONCEPT:
{storyline}

EMOTIONAL OUTLINE TO FOLLOW:
{outline}

Now write the COMPLETE, FULL-LENGTH screenplay. This must be AT LEAST 10 scenes long and feel like a real short film — not a summary.

═══ STRICT FORMATTING RULES ═══
- Open with FADE IN:
- Scene headings: INT./EXT. LOCATION — TIME OF DAY  (ALL CAPS)
- Action lines: Vivid, present tense, 3–6 sentences. Describe what the camera SEES and FEELS.
  Include: body language, micro-expressions, environmental mood, sensory details (smell, sound, texture).
- Character names: ALL CAPS, centered above dialogue
- Parentheticals: Use (beat), (quietly), (breaking), (can't look at him), etc. — make us feel the subtext
- Dialogue: Natural, layered, never on-the-nose. Characters talk AROUND what they really mean.
  Give each character a unique voice and speech rhythm.
- Silences matter. Use (SILENCE) or (A long pause.) as dramatic beats.
- Transitions: CUT TO:, SMASH CUT TO:, DISSOLVE TO: — use them meaningfully
- End with FADE OUT. / THE END

═══ EMOTIONAL REQUIREMENTS ═══
- Every scene must have a clear WANT (what the character pursues) and OBSTACLE (what blocks them)
- Include at least ONE scene of pure silence / non-verbal emotion
- Include at least ONE scene where a character says the opposite of what they feel
- The climax must feel EARNED — connect back to something established in Act 1
- The final image must land emotionally — leave the audience with a feeling, not just a fact

WRITE THE COMPLETE SCREENPLAY NOW. DO NOT SUMMARISE. DO NOT SKIP SCENES.

FADE IN:"""

    screenplay = generate_with_ollama(screenplay_prompt, max_tokens=6000)

    # Prepend FADE IN: if model dropped it
    if not screenplay.strip().startswith("FADE IN:"):
        screenplay = "FADE IN:\n\n" + screenplay

    return screenplay


# ─────────────────────────────────────────────────────────────────────────────
# ROUTES
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/health")
def health():
    try:
        r = requests.get("http://localhost:11434/api/tags", timeout=5)
        models = [m["name"] for m in r.json().get("models", [])]
        model_ready = any(MODEL in m for m in models)
        return jsonify({"ollama": "running", "model_pulled": model_ready,
                        "available_models": models})
    except Exception as e:
        return jsonify({"ollama": "not running", "error": str(e)}), 503


@app.route("/set_username", methods=["POST"])
def set_username():
    username = (request.json.get("username") or "Guest").strip() or "Guest"
    session["username"] = username
    return jsonify({"success": True, "username": username})


@app.route("/get_username")
def get_username():
    return jsonify({"username": session.get("username", "Guest")})


@app.route("/generate_content", methods=["POST"])
def generate_content():
    storyline = (request.json.get("storyline") or "").strip()
    if not storyline:
        return jsonify({"error": "No storyline provided"}), 400
    storyline = storyline[:3000]

    # ── Screenplay (3-step chain) ──────────────────────────────────────────
    screenplay = build_screenplay(storyline)

    # ── Character profiles ─────────────────────────────────────────────────
    characters_prompt = f"""You are a master of character psychology — think the character depth of Breaking Bad or The Wire.

STORY: {storyline}

SCREENPLAY EXCERPT (first 2000 chars):
{screenplay[:2000]}

Write DEEP, SPECIFIC character profiles. Not generic descriptions — real psychological portraits.

For EACH main character write:
━━━━━━━━━━━━━━━━━━━━━━━━━━━
CHARACTER NAME & ROLE
━━━━━━━━━━━━━━━━━━━━━━━━━━━
AGE & WORLD: Where do they come from? What shaped them?
PHYSICALITY: How do they carry themselves? What does their body language reveal?
THE MASK: How they present themselves to the world
THE WOUND: Their core psychological injury / fear
THE LIE: The false belief they've built their life around
THE WANT: What they're consciously pursuing in this story
THE NEED: What they actually need to grow (often opposite of want)
VOICE: How they speak — rhythm, vocabulary, what they avoid saying
ARC: Who they are at the start → the moment of change → who they are at the end
RELATIONSHIP DYNAMICS: How they push/pull against the other characters

Make us fall in love with — or be haunted by — each one.

CHARACTER PROFILES:"""

    characters = generate_with_ollama(characters_prompt, max_tokens=3500)

    # ── Sound design ───────────────────────────────────────────────────────
    sound_prompt = f"""You are a BAFTA-winning sound designer (think Walter Murch on Apocalypse Now, Ren Klyce on Fight Club).

SCREENPLAY (first 2500 chars):
{screenplay[:2500]}

Create a SCENE-BY-SCENE emotional sound design plan. Sound should TELL THE STORY, not decorate it.

For EACH scene provide:
━━━━━━━━━━━━━━━━━━━━━━
[SCENE HEADING — copy exactly]
━━━━━━━━━━━━━━━━━━━━━━
EMOTIONAL REGISTER: What feeling should this scene leave the audience with?
MUSIC: Genre + specific instruments + tempo + key emotional quality (not just "sad piano" — be specific: "solo cello, sul ponticello bowing, D minor, like a question with no answer")
SOUND DESIGN: 3–4 hyper-specific sound effects (not "footsteps" — "leather soles on wet gravel, slightly too slow, like someone not ready to leave")
AMBIENCE: The world's texture — what is the silence made of?
DIALOGUE TREATMENT: Mic placement, reverb, filters — and WHY they serve the emotion
MUSIC CUE: Exact moment music enters, peaks, and exits
TRANSITION: How sound bridges this scene into the next

SOUND DESIGN PLAN:"""

    sound_design = generate_with_ollama(sound_prompt, max_tokens=3500)

    # ── Store server-side ──────────────────────────────────────────────────
    store_id = session.get("store_id") or str(uuid.uuid4())
    session["store_id"] = store_id
    content_store[store_id] = {
        "storyline":    storyline,
        "screenplay":   screenplay,
        "characters":   characters,
        "sound_design": sound_design,
    }

    return jsonify({"success": True})


@app.route("/get_generated_content")
def get_generated_content():
    store_id = session.get("store_id", "")
    data     = content_store.get(store_id, {})
    return jsonify({
        "storyline":    data.get("storyline",    ""),
        "screenplay":   data.get("screenplay",   ""),
        "characters":   data.get("characters",   ""),
        "sound_design": data.get("sound_design", ""),
    })


@app.route("/download/<fmt>", methods=["POST"])
def download(fmt):
    data         = request.json or {}
    content_type = data.get("content_type", "document")
    content      = data.get("content", "")
    timestamp    = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name    = f"{content_type}_{timestamp}"

    if fmt == "txt":
        buf = io.BytesIO(content.encode("utf-8"))
        buf.seek(0)
        return send_file(buf, as_attachment=True,
                         download_name=f"{base_name}.txt",
                         mimetype="text/plain")

    elif fmt == "pdf":
        if not REPORTLAB_OK:
            return jsonify({"error": "Run: pip install reportlab"}), 500
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=letter,
                                leftMargin=72, rightMargin=72,
                                topMargin=72, bottomMargin=72)
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            "CWCTitle", parent=styles["Heading1"],
            fontSize=22, textColor="darkblue",
            spaceAfter=24, alignment=TA_CENTER)
        body_style = ParagraphStyle(
            "CWCBody", parent=styles["BodyText"],
            fontSize=11, fontName="Courier",
            leading=16, spaceAfter=4, alignment=TA_JUSTIFY)
        elements = [
            Paragraph(content_type.replace("_", " ").upper(), title_style),
            Spacer(1, 16)
        ]
        for line in content.split("\n"):
            safe = (line.replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;"))
            elements.append(Paragraph(safe or "&nbsp;", body_style))
        doc.build(elements)
        buf.seek(0)
        return send_file(buf, as_attachment=True,
                         download_name=f"{base_name}.pdf",
                         mimetype="application/pdf")

    elif fmt == "docx":
        if not DOCX_OK:
            return jsonify({"error": "Run: pip install python-docx"}), 500
        buf  = io.BytesIO()
        wdoc = Document()
        h    = wdoc.add_heading(content_type.replace("_", " ").title(), 0)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        wdoc.add_paragraph()
        for line in content.split("\n"):
            p = wdoc.add_paragraph(line)
            for run in p.runs:
                run.font.size = Pt(11)
                run.font.name = "Courier New"
        wdoc.save(buf)
        buf.seek(0)
        return send_file(
            buf, as_attachment=True,
            download_name=f"{base_name}.docx",
            mimetype=("application/vnd.openxmlformats-"
                      "officedocument.wordprocessingml.document"))

    return jsonify({"error": "Unknown format"}), 400


if __name__ == "__main__":
    print("\n✅ Coffee with Cinema — Enhanced v3")
    print("   Open:   http://localhost:5000")
    print("   Health: http://localhost:5000/health")
    print("   ⚠️  Generation now takes 2–4 min for a full screenplay.\n")
    app.run(debug=True, port=5000)
