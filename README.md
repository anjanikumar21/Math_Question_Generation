# LLM-Based Math Question Generator

## Overview
This project uses a **local LLM** (via Ollama) to generate math questions in JSON format, then automatically creates a **Word document** with formatted questions and corresponding **diagrams/images**.

Images are generated using **Stable Diffusion** (if available) or a **Pillow fallback** for quick diagrams.

## Features
- Local inference — **no API key required**
- Generates math questions with metadata (title, description, options, explanation, etc.)
- Rule-based **image prompt generation** (only question-related visuals)
- **GPU acceleration** for Stable Diffusion if available
- Saves results in a `.docx` file with embedded images

## Requirements
- Python 3.10+
- [Ollama](https://ollama.com/) installed with the model `llama3` (or change in script)
- Optional: NVIDIA GPU for Stable Diffusion

## Installation
```bash
pip install torch torchvision torchaudio --index-url https://download.pytorch.org/whl/cu118
pip install python-docx pillow
pip install diffusers transformers accelerate safetensors
```

## Usage
1. Start Ollama and ensure the `llama3` model is available.
2. Place `math.py` in your working directory.
3. Run:
```bash
python math.py
```
4. The script will:
   - Ask Ollama for JSON-formatted math questions
   - Generate relevant images for each question
   - Save everything in `LLM_Generated_Math_Questions.docx`
   - Save images in `generated_images/`

## Example Output
- `LLM_Generated_Math_Questions.docx` — formatted math questions with images
- `generated_images/` — individual PNG files for each question

## Notes
- If Stable Diffusion is not installed, the script will use a basic Pillow diagram generator.
- You can tweak **NUM_QUESTIONS** in the script to generate more or fewer questions.
- The image prompts are generated based on the content of each question to ensure relevance.

---
**Author:** Anjani Kumar