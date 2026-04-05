# AI History Book Generator

Sends one prompt to Gemma 4 E2B via LM Studio: **"Write a 500 page book on the history of AI."** Then lets the model figure it out.

## How It Works

1. Connects to LM Studio's local API
2. Sends the prompt
3. Gemma writes until it stops or hits the output token limit
4. Script sends a grounded "Continue" with progress stats and a reminder to stay on real history
5. Repeats until ~137,500 words (~500 pages) are reached
6. Saves everything as a Word `.docx`

The context never fills up — each turn rebuilds messages from scratch using a sliding window of the last ~8K tokens of book text. This means it can run for hundreds of turns without stalling.

## Requirements

```bash
pip install openai python-docx
```

## Setup

```bash
# 1. Open LM Studio
open -a "LM Studio"

# 2. Load Gemma with full GPU and 128K context
lms load google/gemma-4-e2b --gpu max --context-length 131072 -y

# 3. Start the API server
lms server start

# 4. Run the script
python write_ai_history_book.py
```

## Configuration

All at the top of the file:

| Variable | Default | What it does |
|----------|---------|--------------|
| `LM_STUDIO_URL` | `http://127.0.0.1:1234/v1` | LM Studio server |
| `MODEL` | `gemma-4-e2b` | Model name |
| `CONTEXT_WINDOW` | `131072` | Full 128K native context |
| `MAX_OUTPUT_TOKENS` | `16384` | Max tokens per API call |
| `TEMPERATURE` | `0.8` | Creativity |
| `GPU_LAYERS` | `-1` | All layers on Metal/GPU |
| `TARGET_WORDS` | `137500` | ~500 pages at 275 words/page |
| `PROMPT` | `"Write a 500 page book on the history of AI."` | The only instruction Gemma gets |
| `OUTPUT_FILE` | `The_History_of_AI.docx` | Output filename |
| `SAVE_INTERVAL` | `10` | Checkpoint every N turns |

## What the first run produced

- 91 turns, ~100K words, ~363 pages in ~47 minutes on M1 Max 32GB
- The model drifted into speculative philosophy around chapter 35

The updated script fixes this with:
- **Higher word target** (137,500 words = 500 pages, up from 100K)
- **Grounding in every continue message** — reminds the model to stay on real history, people, papers, and events
- **Anti-repetition** — tells the model not to repeat earlier chapters
- **Checkpoints save to separate files** (not the main output)
- **Words-per-minute rate** shown each turn
- **Total elapsed time** reported at the end

## Output

`The_History_of_AI.docx` — Times New Roman 12pt, 1.5 line spacing, 1.25" margins.
