"""
Tells Gemma 4 E2B to write a 500 page book on the history of AI.
Saves the result as a Word .docx file.

Requirements:  pip install openai python-docx
Usage:         python write_ai_history_book.py
"""

import re
import time
import sys
from openai import OpenAI
from docx import Document
from docx.shared import Pt, Inches

# --- LM Studio connection ---
LM_STUDIO_URL = "http://127.0.0.1:1234/v1"
API_KEY = "lm-studio"

# --- Model load parameters ---
MODEL = "google/gemma-4-e2b"
CONTEXT_WINDOW = 131072      # 128K — Gemma 4 E2B's full native context
MAX_OUTPUT_TOKENS = 16384    # max tokens per response
TEMPERATURE = 0.8
GPU_LAYERS = -1              # -1 = offload ALL layers to GPU/Metal (max speed)

# --- The prompt ---
PROMPT = "Write a 500 page book on the history of AI."

# --- Output ---
OUTPUT_FILE = "The_History_of_AI.docx"

# --- Targets ---
TARGET_WORDS = 137_500       # ~500 pages at 275 words/page
TARGET_PAGES = 500

# --- Context management ---
CHARS_PER_TOKEN = 3.5
# How many trailing characters of book text to include as context each turn.
# ~8000 tokens — enough for the model to see where it left off.
TRAILING_CONTEXT_CHARS = 28000
# Save a checkpoint every N turns.
SAVE_INTERVAL = 10

# Pattern that detects "The End" / "End of Book" markers the model drops.
END_MARKER = re.compile(
    r'(\*{0,3}\s*\*{0,3})'                       # optional *** divider
    r'\s*\(?\s*'
    r'(The\s+End\.?'
    r'|End\s+of\s+(the\s+)?Book.*?'
    r'|~\s*Fin\.?'
    r'|---\s*END\s*---'
    r')\s*\)?\s*'
    r'(\*{0,3}\s*\*{0,3})',
    re.IGNORECASE,
)


def estimate_tokens(messages):
    """Rough token count for a message list."""
    return int(sum(len(m["content"]) for m in messages) / CHARS_PER_TOKEN)


def strip_end_markers(text):
    """Remove all 'THE END' / 'End of Book' markers from text."""
    return END_MARKER.sub('', text)


def count_end_markers(text):
    """Count how many end markers appear in text."""
    return len(END_MARKER.findall(text))


def build_messages(book_text, stall_count, end_marker_streak):
    """
    Build a fresh, compact message list every turn.

    Rebuilt from scratch each time so the context never grows:
      1. The original prompt
      2. An "assistant" message with the last N chars of the book so far
         (with end markers stripped so the model doesn't think it's done)
      3. A "user" message asking the model to continue
    """
    if not book_text:
        return [{"role": "user", "content": PROMPT}]

    # Sliding window: grab the tail of what's been written.
    tail = book_text[-TRAILING_CONTEXT_CHARS:]
    if len(tail) == TRAILING_CONTEXT_CHARS:
        space = tail.find(" ")
        if space > 0:
            tail = tail[space + 1:]

    # Strip end markers from the tail so the model doesn't see its own
    # "THE END" and think the book is already finished.
    tail = strip_end_markers(tail)

    total_words = len(book_text.split())
    total_pages = total_words // 275
    remaining_words = max(0, TARGET_WORDS - total_words)
    remaining_pages = max(0, TARGET_PAGES - total_pages)

    # Base continue message with progress and grounding.
    progress = (
        f"Progress: {total_words:,} words (~{total_pages} pages) of "
        f"~{TARGET_WORDS:,} words (~{TARGET_PAGES} pages). "
        f"~{remaining_words:,} words (~{remaining_pages} pages) remaining."
    )

    grounding = (
        "Stay focused on REAL history — actual people, companies, research "
        "papers, algorithms, and events. Do not repeat earlier chapters."
    )

    if stall_count >= 2 or end_marker_streak >= 2:
        # Model keeps stalling or declaring "THE END" — strong redirect.
        continue_msg = (
            f"{progress} "
            f"The book is NOT finished yet. Do NOT write 'The End' or any "
            f"closing marker. There are {remaining_pages} pages of real AI "
            f"history left to cover. {grounding} "
            f"Write the next full chapter now. Topics you have NOT covered yet "
            f"include: GPU computing and CUDA, convolutional neural networks, "
            f"AlphaGo, the Transformer architecture, BERT, GPT, ChatGPT, "
            f"open source models like LLaMA and Gemma, diffusion models, "
            f"AI safety and alignment, AI regulation, AI in healthcare and "
            f"science. Pick the next uncovered topic and write a detailed "
            f"chapter. Write at length."
        )
    else:
        continue_msg = (
            f"{progress} "
            f"Continue writing the next section. {grounding} "
            f"Pick up where you left off."
        )

    return [
        {"role": "user", "content": PROMPT},
        {"role": "assistant", "content": tail},
        {"role": "user", "content": continue_msg},
    ]


def save_docx(book_text, filename):
    """Save the accumulated book text as a formatted Word document."""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1.25)
        section.right_margin = Inches(1.25)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style.paragraph_format.line_spacing = 1.5

    for paragraph in book_text.split("\n\n"):
        paragraph = paragraph.strip()
        if paragraph:
            doc.add_paragraph(paragraph)

    doc.save(filename)


def main():
    client = OpenAI(base_url=LM_STUDIO_URL, api_key=API_KEY)
    try:
        client.models.list()
    except Exception as e:
        print(f"Cannot connect to LM Studio at {LM_STUDIO_URL}")
        print(f"Start the local server first. Error: {e}")
        sys.exit(1)

    print(f"Connected to LM Studio. Model: {MODEL}")
    print(f"Context window: {CONTEXT_WINDOW:,} tokens")
    print(f"Max output tokens: {MAX_OUTPUT_TOKENS:,}")
    print(f"GPU layers: {GPU_LAYERS} ({'all layers on Metal/GPU' if GPU_LAYERS == -1 else GPU_LAYERS})")
    print(f"Target: ~{TARGET_WORDS:,} words (~{TARGET_PAGES} pages)")
    print()

    book_text = ""
    turn = 0
    stall_count = 0
    end_marker_streak = 0     # consecutive turns where model wrote "THE END"
    total_end_markers = 0     # lifetime count of end markers stripped
    start_time = time.time()

    while True:
        turn += 1

        # Build fresh messages each turn — context stays bounded.
        messages = build_messages(book_text, stall_count, end_marker_streak)
        msg_tokens = estimate_tokens(messages)

        total_words = len(book_text.split())
        elapsed_total = time.time() - start_time
        rate = total_words / max(elapsed_total, 1) * 60

        print(f"--- Turn {turn} ---")
        print(f"  Context: ~{msg_tokens:,} tokens  |  "
              f"free: ~{CONTEXT_WINDOW - msg_tokens:,} tokens  |  "
              f"rate: {rate:.0f} words/min")

        turn_start = time.time()
        try:
            response = client.chat.completions.create(
                model=MODEL,
                messages=messages,
                temperature=TEMPERATURE,
                max_tokens=MAX_OUTPUT_TOKENS,
                extra_body={
                    "n_ctx": CONTEXT_WINDOW,
                    "n_gpu_layers": GPU_LAYERS,
                },
            )
        except Exception as e:
            print(f"  API ERROR: {e}")
            print(f"  Retrying in 5 seconds...")
            time.sleep(5)
            continue

        chunk = response.choices[0].message.content
        finish_reason = response.choices[0].finish_reason
        elapsed = time.time() - turn_start

        # Strip "THE END" markers from this chunk before counting words.
        chunk_ends = count_end_markers(chunk)
        if chunk_ends > 0:
            total_end_markers += chunk_ends
            end_marker_streak += 1
            print(f"  Stripped {chunk_ends} end marker(s) "
                  f"(streak: {end_marker_streak}, lifetime: {total_end_markers})")
            chunk = strip_end_markers(chunk)
        else:
            end_marker_streak = 0

        chunk_words = len(chunk.split())
        new_total = total_words + chunk_words
        pages = new_total / 275

        print(f"  +{chunk_words:,} words in {elapsed:.1f}s  |  "
              f"total: ~{new_total:,} words (~{pages:.0f} pages)  |  "
              f"finish: {finish_reason}")

        # Detect stalls.
        if chunk_words < 50:
            stall_count += 1
            print(f"  WARNING: Very short output ({chunk_words} words). "
                  f"Stall count: {stall_count}/5")
            if stall_count >= 5:
                print(f"  Model stalled {stall_count} times in a row. Stopping.")
                break
            continue
        else:
            stall_count = 0

        book_text += chunk + "\n\n"

        # Check if we've hit the target.
        if new_total >= TARGET_WORDS:
            print(f"  Reached target ({TARGET_WORDS:,} words). Done.")
            break

        # Periodic checkpoint.
        if turn % SAVE_INTERVAL == 0:
            checkpoint = OUTPUT_FILE.replace(".docx", f"_turn{turn}.docx")
            print(f"  Checkpoint: {checkpoint}")
            save_docx(book_text, checkpoint)

    # Final cleanup: one last pass to strip any remaining end markers.
    book_text = strip_end_markers(book_text)

    # Final save.
    total_elapsed = time.time() - start_time
    mins = int(total_elapsed // 60)
    secs = int(total_elapsed % 60)
    total_words = len(book_text.split())

    print(f"\nSaving to {OUTPUT_FILE}...")
    save_docx(book_text, OUTPUT_FILE)
    print(f"Done. {OUTPUT_FILE}")
    print(f"  Words:  ~{total_words:,}")
    print(f"  Pages:  ~{total_words // 275}")
    print(f"  Turns:  {turn}")
    print(f"  Time:   {mins}m {secs}s")
    if total_end_markers:
        print(f"  End markers stripped: {total_end_markers}")


if __name__ == "__main__":
    main()
