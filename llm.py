"""
automated_assessment_generator.py

- Uses OpenRouter Chat API to generate two new math questions similar to given base questions.
- Preserves LaTeX.
- Creates simple images for geometry/packing questions.
- Produces a .docx file in the "Question Output Format".
- Initializes a local git repo and commits files.
"""

from dotenv import load_dotenv
load_dotenv()

import os
from pathlib import Path

from openai import OpenAI
from docx import Document
from docx.shared import Inches
import matplotlib.pyplot as plt
from matplotlib.patches import Circle

# ---- CONFIG ----
OUTPUT_DIR = Path("assessment_output")
DOCX_FILENAME = OUTPUT_DIR / "Math_Assessment_Generated.docx"
NUM_QUESTIONS = 2

# Create OpenRouter client
client = OpenAI(
    base_url="https://openrouter.ai/api/v1",
    api_key=os.environ.get("OPENAI_API_KEY")
)
# ----------------

PROMPT_TEMPLATE = """
You are tasked with creating NEW math questions that are *similar* to the two base questions described below.
Requirements:
1. Generate {n} questions in the exact "Question Output Format" shown at the end.
2. Preserve LaTeX math (any math should appear in $...$ or \\[ ... \\] as appropriate).
3. If a question requires an image, include a short image hint block like:
   @image_hint top_view_packing circles rows=2 cols=3 radius=2
4. Choose appropriate subject/unit/topic from the provided curriculum hierarchy.
5. For each MCQ include 4-5 options and mark the correct one using the @@option syntax (exactly one).
6. Keep difficulty either 'easy' or 'moderate' or 'hard'.
7. Make the questions self-contained and math-correct.

Base Questions summary:
1) Counting outfits: a shirt/pants color table, ask how many combinations are possible.
2) Top view of tightly packed balls (circle packing) - find rectangular package dimensions.

Now produce {n} distinct questions (mix style: combinatorics & geometry/packing), in the exact output block format below (DON'T include extra commentary).
Use this format exactly:

@title <title line>
@description <short description>

@question <question text - may include LaTeX>
@instruction <instruction text>
@difficulty <easy|moderate|hard>
@Order <1..n>

@option <option1>
@option <option2>
@@option <correct option exactly as text>
@option <option4>
@option <option5 optional>

@explanation
<explanation text>

@subject <from curriculum>
@unit <unit from curriculum>
@topic <topic from curriculum>

@plusmarks 1

If you include an image hint, write something like:
@image_hint <filename_hint> <type> <parameters...>

END.
"""

# ---- Generate questions from LLM ----
def generate_questions_from_llm(n=2, model="openai/gpt-4o-mini"):
    prompt = PROMPT_TEMPLATE.format(n=n)
    resp = client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": "You are a helpful, precise generator of math assessment items."},
            {"role": "user", "content": prompt}
        ],
        temperature=0.2,
        max_tokens=1200
    )
    return resp.choices[0].message.content

# ---- Split LLM output ----
def split_into_question_blocks(llm_text):
    blocks = []
    parts = llm_text.split("@title")
    for p in parts:
        p = p.strip()
        if p:
            blocks.append("@title " + p)
    return blocks

# ---- Draw image for packing hints ----
def draw_packing_image(rows, cols, radius, filename):
    diam = 2 * radius
    width = cols * diam
    height = rows * diam

    fig, ax = plt.subplots(figsize=(width/2, height/2), dpi=200)
    ax.set_xlim(0, width)
    ax.set_ylim(0, height)
    ax.set_aspect('equal')
    ax.axis('off')

    for r in range(rows):
        for c in range(cols):
            cx = (c + 0.5) * diam
            cy = height - (r + 0.5) * diam
            circ = Circle((cx, cy), radius=radius*0.98, fill=False, linewidth=2)
            ax.add_patch(circ)

    rect = plt.Rectangle((0, 0), width, height, fill=False, linestyle='--', linewidth=2)
    ax.add_patch(rect)

    plt.tight_layout(pad=0)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    outpath = OUTPUT_DIR / filename
    plt.savefig(outpath, bbox_inches='tight', pad_inches=0.02)
    plt.close(fig)
    return outpath

# ---- Create Word doc with questions ----
def create_docx_from_blocks(blocks, docx_path):
    doc = Document()
    for i, block in enumerate(blocks, start=1):
        lines = block.splitlines()
        processed_lines = []
        for line in lines:
            if line.strip().startswith("@image_hint"):
                parts = line.strip().split()
                hint_name = parts[1] if len(parts) > 1 else f"image_{i}"
                typ = parts[2] if len(parts) > 2 else "circles"
                params = {}
                for kv in parts[3:]:
                    if "=" in kv:
                        k, v = kv.split("=", 1)
                        try:
                            params[k] = int(v)
                        except:
                            try:
                                params[k] = float(v)
                            except:
                                params[k] = v
                if typ == "circles":
                    rows = int(params.get("rows", 2))
                    cols = int(params.get("cols", 3))
                    radius = float(params.get("radius", 2))
                    filename = f"{hint_name}.png"
                    imgpath = draw_packing_image(rows, cols, radius, filename)
                    doc.add_paragraph()
                    doc.add_picture(str(imgpath), width=Inches(4.5))
                    doc.add_paragraph()
            else:
                processed_lines.append(line)
        joined = "\n".join(processed_lines).strip()
        for para in joined.split("\n\n"):
            doc.add_paragraph(para.strip())
        doc.add_page_break()
    doc.save(docx_path)
    print(f"Saved Word document to: {docx_path}")

# ---- Git init helper ----
def git_init_and_commit(target_dir, commit_message="Initial commit: generated assessment"):
    try:
        import git
    except ImportError:
        print("GitPython not installed. Skipping git init.")
        return
    repo = git.Repo.init(target_dir)
    repo.index.add([str(p.relative_to(target_dir)) for p in Path(target_dir).iterdir()])
    repo.index.commit(commit_message)
    print("Local git repo initialized and committed.")
    print("Run these commands to push to GitHub:")
    print("  git remote add origin https://github.com/<username>/<repo>.git")
    print("  git branch -M main")
    print("  git push -u origin main")

# ---- Main ----
def main():
    if not os.environ.get("OPENAI_API_KEY"):
        print("ERROR: OPENAI_API_KEY not set in environment or .env file.")
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("Requesting LLM to generate questions...")
    llm_text = generate_questions_from_llm(n=NUM_QUESTIONS)
    raw_out = OUTPUT_DIR / "llm_raw_output.txt"
    raw_out.write_text(llm_text, encoding="utf-8")
    print("Saved raw LLM output to", raw_out)

    blocks = split_into_question_blocks(llm_text)
    if not blocks:
        print("No question blocks parsed. Check raw output.")
        return

    create_docx_from_blocks(blocks, DOCX_FILENAME)

    try:
        git_init_and_commit(OUTPUT_DIR)
    except Exception as e:
        print("Git init/commit skipped:", str(e))

    print("\nAll done. Open the Word file:", DOCX_FILENAME)

if __name__ == "__main__":
    main()
