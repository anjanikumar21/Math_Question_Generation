r"""
math.py

- Uses Ollama (local) to generate 2 math questions in JSON format.
- Uses Stable Diffusion on GPU (float16) to create images from image_prompt.
- Saves final Word (.docx) file in @... format with embedded images.

Before running:
1. Install Ollama and pull a model, e.g. `ollama pull mistral:latest`
2. Install PyTorch with CUDA for your GPU: https://pytorch.org/get-started/locally/
3. Install dependencies:
   pip install diffusers transformers accelerate safetensors xformers python-docx pillow
4. If Stable Diffusion model requires it, set HF_TOKEN environment variable.
"""

import os
import re
import json
import subprocess
import shutil
import sys
from pathlib import Path
from docx import Document
from docx.shared import Inches
from PIL import Image, ImageDraw, ImageFont

# Try to import GPU + SD libs
try:
    import torch
    from diffusers import StableDiffusionPipeline, DPMSolverMultistepScheduler
    SD_AVAILABLE = True
except Exception:
    SD_AVAILABLE = False

# -------- CONFIG --------
OLLAMA_MODEL = "mistral:latest"
SD_MODEL_ID = "runwayml/stable-diffusion-v1-5"
OUTPUT_DOCX = "LLM_Generated_Math_Questions_SD.docx"
IMAGE_DIR = Path("generated_images")
HF_TOKEN = os.environ.get("HF_TOKEN")
# ------------------------

def check_ollama_available():
    return shutil.which("ollama") is not None

def run_ollama_prompt(prompt: str, model: str = OLLAMA_MODEL, timeout: int = 180):
    if not check_ollama_available():
        raise EnvironmentError("Ollama CLI not found. Install from https://ollama.ai")
    cmd = ["ollama", "run", model, prompt]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout)
    if proc.returncode != 0:
        raise RuntimeError(f"Ollama error (rc {proc.returncode}):\n{proc.stderr}")
    return proc.stdout

def get_curriculum_text():
    return r"""Quantitative Math | Problem Solving | Numbers and Operations
Quantitative Math | Problem Solving | Algebra
Quantitative Math | Problem Solving | Geometry
Quantitative Math | Problem Solving | Probability and Statistics
Quantitative Math | Problem Solving | Data Analysis
Quantitative Math | Algebra | Algebraic Word Problems
Quantitative Math | Algebra | Interpreting Variables
Quantitative Math | Algebra | Polynomial Expressions (FOIL/Factoring)
Quantitative Math | Algebra | Rational Expressions
Quantitative Math | Algebra | Exponential Expressions (Product rule, negative exponents)
Quantitative Math | Algebra | Quadratic Equations & Functions (Finding roots/solutions, graphing)
Quantitative Math | Algebra | Functions Operations
Quantitative Math | Geometry and Measurement | Area & Volume
Quantitative Math | Geometry and Measurement | Perimeter
Quantitative Math | Geometry and Measurement | Lines, Angles, & Triangles
Quantitative Math | Geometry and Measurement | Right Triangles & Trigonometry
Quantitative Math | Geometry and Measurement | Circles (Area, circumference)
Quantitative Math | Geometry and Measurement | Coordinate Geometry
Quantitative Math | Geometry and Measurement | Slope
Quantitative Math | Geometry and Measurement | Transformations (Dilating a shape)
Quantitative Math | Geometry and Measurement | Parallel & Perpendicular Lines
Quantitative Math | Geometry and Measurement | Solid Figures (Volume of Cubes)
Quantitative Math | Numbers and Operations | Basic Number Theory
Quantitative Math | Numbers and Operations | Prime & Composite Numbers
Quantitative Math | Numbers and Operations | Rational Numbers
Quantitative Math | Numbers and Operations | Order of Operations
Quantitative Math | Numbers and Operations | Estimation
Quantitative Math | Numbers and Operations | Fractions, Decimals, & Percents
Quantitative Math | Numbers and Operations | Sequences & Series
Quantitative Math | Numbers and Operations | Computation with Whole Numbers
Quantitative Math | Numbers and Operations | Operations with Negatives
Quantitative Math | Data Analysis & Probability | Interpretation of Tables & Graphs
Quantitative Math | Data Analysis & Probability | Trends & Inferences
Quantitative Math | Data Analysis & Probability | Probability (Basic, Compound Events)
Quantitative Math | Data Analysis & Probability | Mean, Median, Mode, & Range
Quantitative Math | Data Analysis & Probability | Weighted Averages
Quantitative Math | Data Analysis & Probability | Counting & Arrangement Problems
Quantitative Math | Reasoning | Word Problems
"""

def build_llm_prompt(curriculum_text: str) -> str:
    return rf"""
You are a math question generator.

STRICT RULES:
- Output ONLY a valid JSON array with exactly 2 objects.
- Keys must be exactly: title, description, question, instruction, difficulty, order, options, correct_index, explanation, subject, unit, topic, plusmarks, image_prompt.
- Do NOT prefix keys with '@' inside JSON.
- Escape all backslashes in LaTeX with double backslashes (\\).
- Do NOT add extra commentary outside the JSON.

Content:
- Question 1: combinations/counting style problem.
- Question 2: geometry/packing/dimensions problem.
- Use LaTeX for formulas where needed.
- Choose subject/unit/topic strictly from this list:

{curriculum_text}
"""

def robust_json_load(raw_text: str):
    first = raw_text.find('[')
    last = raw_text.rfind(']')
    if first == -1 or last == -1:
        raise ValueError("No JSON array found.")
    chunk = raw_text[first:last+1]
    try:
        return json.loads(chunk)
    except json.JSONDecodeError:
        fixed = re.sub(r'\\([A-Za-z])', r'\\\\\1', chunk)
        return json.loads(fixed)

def normalize_keys(q: dict):
    """Ensure keys match exactly what we expect, strip @ if present, lowercase for internal use."""
    new_q = {}
    for k, v in q.items():
        nk = k.lstrip('@').lower()
        new_q[nk] = v
    return new_q

def ensure_image_dir():
    IMAGE_DIR.mkdir(exist_ok=True)

def sd_generate_image(prompt: str, out_path: Path, steps: int = 20):
    if not SD_AVAILABLE:
        raise RuntimeError("Stable Diffusion not available.")
    device = torch.device("cuda" if torch.cuda.is_available() else "cpu")
    pipe = StableDiffusionPipeline.from_pretrained(
        SD_MODEL_ID, torch_dtype=torch.float16, safety_checker=None, use_auth_token=HF_TOKEN
    )
    pipe.scheduler = DPMSolverMultistepScheduler.from_config(pipe.scheduler.config)
    pipe.enable_attention_slicing()
    pipe = pipe.to(device)
    try:
        pipe.enable_xformers_memory_efficient_attention()
    except:
        pass
    image = pipe(prompt, num_inference_steps=steps).images[0]
    image.save(out_path)
    return str(out_path)

def write_docx_from_questions(questions, out_docx=OUTPUT_DOCX):
    doc = Document()
    for q in sorted(questions, key=lambda x: int(x.get("order", 1))):
        doc.add_paragraph(f"@title {q['title']}")
        doc.add_paragraph(f"@description {q['description']}")
        doc.add_paragraph(f"@question {q['question']}")
        doc.add_paragraph(f"@instruction {q['instruction']}")
        doc.add_paragraph(f"@difficulty {q['difficulty']}")
        doc.add_paragraph(f"@Order {q['order']}")
        for i, opt in enumerate(q["options"]):
            if i == q["correct_index"]:
                doc.add_paragraph(f"@@option {opt}")
            else:
                doc.add_paragraph(f"@option {opt}")
        doc.add_paragraph(f"@explanation {q['explanation']}")
        doc.add_paragraph(f"@subject {q['subject']}")
        doc.add_paragraph(f"@unit {q['unit']}")
        doc.add_paragraph(f"@topic {q['topic']}")
        doc.add_paragraph(f"@plusmarks {q['plusmarks']}")
        if "_local_image_path" in q:
            doc.add_picture(q["_local_image_path"], width=Inches(3))
    doc.save(out_docx)

def main():
    if not check_ollama_available():
        print("Ollama CLI not found.")
        sys.exit(1)

    if SD_AVAILABLE:
        print("CUDA:", torch.cuda.is_available(), torch.cuda.get_device_name(0) if torch.cuda.is_available() else "No GPU")

    curriculum = get_curriculum_text()
    prompt = build_llm_prompt(curriculum)
    raw = run_ollama_prompt(prompt)

    # Parse and normalize
    questions = robust_json_load(raw)
    questions = [normalize_keys(q) for q in questions]

    # Generate images
    ensure_image_dir()
    for q in questions:
        img_prompt = q.get("image_prompt", "")
        if img_prompt:
            try:
                img_file = IMAGE_DIR / f"q{q['order']}.png"
                sd_generate_image(img_prompt, img_file)
                q["_local_image_path"] = str(img_file)
            except Exception as e:
                print(f"Image generation failed for Q{q['order']}: {e}")

    write_docx_from_questions(questions, OUTPUT_DOCX)
    print(f"Saved DOCX: {OUTPUT_DOCX}")

if __name__ == "__main__":
    main()
