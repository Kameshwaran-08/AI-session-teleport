from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
import xlwings as xw
import re
import os

app = Flask(__name__)
CORS(app)

BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "AI_Session_Teleportation.xlsx")
HTML_FILE  = "AI_session_teleport.html"


@app.route("/")
def index():
    return send_from_directory(BASE_DIR, HTML_FILE)

@app.route("/<path:filename>")
def static_files(filename):
    if filename == "process":
        return jsonify({"error": "Use POST /process"}), 405
    return send_from_directory(BASE_DIR, filename)


# ─────────────────────────────────────────────────────────────────────────────
# SPEAKER DETECTION  —  simple strict alternation
# Rule: blank line = speaker switch. First block = User, then AI, then User...
# No heuristics. No scoring. Just alternation.
# ─────────────────────────────────────────────────────────────────────────────

def detect_and_parse(conversation: str):
    """Split on blank lines, assign User/AI alternating, User always first."""
    blocks = [b.strip() for b in re.split(r"\n\s*\n", conversation.strip()) if b.strip()]
    messages = []
    for i, block in enumerate(blocks):
        speaker = "User" if i % 2 == 0 else "AI"
        # Flatten any internal newlines into a single message
        text = " ".join(line.strip() for line in block.splitlines() if line.strip())
        messages.append((speaker, text))
    return messages, "alternating"


# ─────────────────────────────────────────────────────────────────────────────
# CONTEXT EXTRACTION
# Picks the single best-matching user message per category using weighted
# keyword scoring — prevents every field from dumping the entire conversation.
# ─────────────────────────────────────────────────────────────────────────────

GOAL_STRONG = [
    "my goal is", "the goal is", "i want to build", "i'm building",
    "i want to create", "i want to develop", "we want to build",
    "our goal", "the objective", "the purpose", "the vision",
    "i'm working on a", "i am building", "trying to build",
]
GOAL_WEAK = [
    "platform", "product", "startup", "marketplace", "saas",
    "app", "software", "solution", "service", "idea", "concept",
]

STAGE_STRONG = [
    "currently in", "we are in", "i am in", "percent complete",
    "% complete", "percent done", "percent finished",
    "phase right now", "stage right now", "development phase",
    "in the early", "in the late", "in the mid",
    "working on it", "in progress", "almost done", "halfway",
]
STAGE_WEAK = [
    "complete", "finished", "started", "testing", "deploying",
    "building", "designing", "coding", "reviewing",
]

TASK_STRONG = [
    "i need to", "i still need", "i have to", "we need to",
    "still need to", "need to finish", "need to complete",
    "need to build", "need to implement", "need to set up",
    "remaining tasks", "pending tasks", "next steps are",
    "left to do", "have to finish", "have to build",
    "must complete", "must finish", "must implement",
]
TASK_WEAK = [
    "finish", "complete", "implement", "set up", "write",
    "fix", "integrate", "deploy", "launch",
]

CONSTRAINT_STRONG = [
    "biggest constraint", "main constraint", "our constraint",
    "biggest blocker", "main blocker", "biggest challenge",
    "budget is", "runway is", "only have", "tight budget",
    "deadline is", "hard deadline", "weeks away", "days away",
    "blocked by", "blocking us", "blocking me", "can't proceed",
    "waiting on", "depends on", "pci-dss", "compliance requirement",
    "three serious", "three main", "three real", "three big",
    "two serious", "two main", "two real", "two big",
    "four serious", "four main", "four real", "four big",
]
CONSTRAINT_WEAK = [
    "budget", "deadline", "blocker", "risk", "challenge",
    "limit", "dependency", "compliance", "security", "legal",
    "runway", "weeks", "approval", "waiting",
]


def keyword_score(text: str, strong: list, weak: list) -> int:
    t = text.lower()
    score = 0
    for kw in strong:
        if kw in t:
            score += 3
    for kw in weak:
        if kw in t:
            score += 1
    return score


def best_match(user_msgs: list, strong: list, weak: list):
    scored = [(keyword_score(m, strong, weak), m) for m in user_msgs]
    scored = [(s, m) for s, m in scored if s > 0]
    if not scored:
        return None
    return max(scored, key=lambda x: x[0])[1]


def extract_context(messages: list) -> dict:
    user_msgs = [msg for speaker, msg in messages if speaker == "User"]

    # Each category picks the best message, then removes it from the pool
    # so the same message cannot win multiple categories.
    pool = list(user_msgs)

    def pick(strong, weak):
        match = best_match(pool, strong, weak)
        if match and match in pool:
            pool.remove(match)
        return match

    goal        = pick(GOAL_STRONG,       GOAL_WEAK)
    stage       = pick(STAGE_STRONG,      STAGE_WEAK)
    tasks       = pick(TASK_STRONG,       TASK_WEAK)
    constraints = pick(CONSTRAINT_STRONG, CONSTRAINT_WEAK)

    return {
        "goal":              goal        or "Not specified",
        "stage":             stage       or "Not specified",
        "tasks":             tasks       or "No pending tasks detected",
        "constraints":       constraints or "No constraints detected",
        "goal_found":        goal        is not None,
        "stage_found":       stage       is not None,
        "tasks_found":       tasks       is not None,
        "constraints_found": constraints is not None,
    }


def compute_quality(ctx: dict, total_messages: int):
    categories_found = sum([
        ctx["goal_found"], ctx["stage_found"],
        ctx["tasks_found"], ctx["constraints_found"]
    ])
    # Score = purely based on categories found
    # 1 category = 25%, 2 = 50%, 3 = 75%, 4 = 100%
    score  = round((categories_found / 4) * 100)
    status = "High" if score >= 70 else ("Medium" if score >= 40 else "Low")
    return score, status


def build_packet(ctx: dict, quality_score: int, status: str, total_messages: int) -> str:
    return "\n".join([
        "AI SESSION TELEPORT PACKET",
        "\u2500" * 54,
        "You are continuing an ongoing AI session. Resume exactly where we left off.",
        "",
        "PROJECT GOAL:",
        ctx["goal"],
        "",
        "CURRENT STAGE:",
        ctx["stage"],
        "",
        "PENDING TASKS:",
        ctx["tasks"],
        "",
        "CONSTRAINTS & BLOCKERS:",
        ctx["constraints"],
        "",
        "\u2500" * 54,
        f"Session Quality: {status} ({quality_score}%) | {total_messages} messages parsed",
    ])


# ─────────────────────────────────────────────────────────────────────────────
# EXCEL WRITE-BACK
# ─────────────────────────────────────────────────────────────────────────────

def write_to_excel(messages, ctx, quality_score, status, packet_text):
    excel_app = xw.App(visible=False)
    wb = excel_app.books.open(EXCEL_FILE)
    try:
        user_count = sum(1 for s, _ in messages if s == "User")
        ai_count   = sum(1 for s, _ in messages if s == "AI")

        raw = wb.sheets["Raw_Conversation"]
        raw.range("A3:B1000").clear_contents()
        for i, (speaker, msg) in enumerate(messages):
            raw.range(f"A{i + 3}").value = speaker
            raw.range(f"B{i + 3}").value = msg

        cx = wb.sheets["Context_Extraction"]
        cx.range("B2").value = ctx["goal"]
        cx.range("B3").value = ctx["stage"]
        cx.range("B4").value = ctx["tasks"]
        cx.range("B5").value = ctx["constraints"]
        cx.range("C2").value = user_count
        cx.range("C3").value = ai_count
        cx.range("C4").value = len(messages)
        cx.range("C5").value = len(messages)

        met = wb.sheets["Metrics"]
        met.range("B2").value  = "Yes" if ctx["goal_found"]        else "No"
        met.range("B3").value  = "Yes" if ctx["stage_found"]       else "No"
        met.range("B4").value  = "Yes" if ctx["tasks_found"]       else "No"
        met.range("B5").value  = "Yes" if ctx["constraints_found"] else "No"
        met.range("B6").value  = len(messages)
        met.range("B7").value  = user_count
        met.range("B8").value  = ai_count
        met.range("B9").value  = sum([ctx["goal_found"], ctx["stage_found"],
                                      ctx["tasks_found"], ctx["constraints_found"]])
        met.range("B10").value = quality_score
        met.range("B11").value = status

        pkt = wb.sheets["Teleport_Packet"]
        for i, line in enumerate(packet_text.split("\n")):
            pkt.range(f"A{i + 1}").value = line

        wb.save()
    finally:
        wb.close()
        excel_app.quit()


# ─────────────────────────────────────────────────────────────────────────────
# API ROUTE
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/process", methods=["POST"])
def process():
    data         = request.get_json()
    conversation = (data.get("rawConversation") or "").strip()

    if not conversation:
        return jsonify({"error": "No conversation received"}), 400

    messages, detection_mode = detect_and_parse(conversation)
    if not messages:
        return jsonify({"error": "Could not parse any messages"}), 400

    ctx                   = extract_context(messages)
    quality_score, status = compute_quality(ctx, len(messages))
    packet_text           = build_packet(ctx, quality_score, status, len(messages))

    try:
        write_to_excel(messages, ctx, quality_score, status, packet_text)
    except Exception as e:
        print(f"[WARN] Excel write failed: {e}")

    return jsonify({
        "detectionMode": detection_mode,
        "metrics": {
            "qualityScore":   quality_score,
            "teleportStatus": status,
        },
        "goal":           ctx["goal"],
        "stage":          ctx["stage"],
        "tasks":          ctx["tasks"],
        "constraints":    ctx["constraints"],
        "teleportPacket": packet_text,
    })


if __name__ == "__main__":
    print(f"\n  \u2705  Open your browser at:  http://localhost:5000/\n")
    app.run(debug=True, port=5000)