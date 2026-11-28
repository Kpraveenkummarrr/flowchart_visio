# Flowchart & Diagram to Editable Visio (`.vsdx`) Converter

Offline-capable tool that converts flowchart, architecture, and UML images (PNG/JPEG) into editable Microsoft Visio (`.vsdx`) diagrams, with both a Desktop GUI and CLI.

## Features

- **Multiple Analysis Engines:**
  - `opencv` — 100% offline Computer Vision (OpenCV + RapidOCR) for detecting shapes, arrows, and text.
  - `ollama` — Local Vision-Language Model (VLM) via Ollama (`http://127.0.0.1:11434`).
  - `gemini` / `openai` — Optional cloud VLM engines (requires API key).
  - `auto` — Automatically selects the best available engine.
- **Diagram Modes:** `auto`, `flowchart`, or `architecture`.
- **Editable `.vsdx` Output:** Uses Microsoft Visio COM automation (`pywin32`) when available, with an automatic pure-Python `.vsdx` generator fallback.
- **Icon Extraction & Debug Preview:** Optionally extracts/embeds inner icons (`--icons`) and saves a `_debug.png` overlay.
- **Desktop GUI & CLI:** Run with no arguments for the Tkinter GUI, or pass arguments for single-file / batch-folder CLI conversion.

## Requirements

- Python 3.10+ (tested on Python 3.12)
- Packages:
  - `opencv-python`
  - `numpy`
  - `rapidocr-onnxruntime`
  - `pywin32` (optional, for Windows Visio COM automation)
  - `pyinstaller` (optional, for building a standalone `.exe`)

Install dependencies:

```powershell
pip install opencv-python numpy rapidocr-onnxruntime pywin32
```

## Usage

### Desktop GUI

Run without arguments:

```powershell
python flowchart_to_visio.py
```

### CLI

```powershell
python flowchart_to_visio.py <input_image_or_folder> [options]
```

#### Options

| Option | Description |
| :--- | :--- |
| `-o`, `--output` | Output folder path |
| `--icons` | Detect and embed inner icons |
| `--no-debug` | Disable `_debug.png` overlay image |
| `--mode {auto,flowchart,architecture}` | Diagram detection mode (default: `auto`) |
| `--engine {auto,opencv,ollama,gemini,openai}` | Analysis engine (default: `auto`) |
| `--api-key API_KEY` | API key for `gemini` or `openai` engines |
| `--ollama` | Use local Ollama vision model instead of OpenCV |
| `--model MODEL` | Ollama/VLM model name (default: `moondream:latest`) |
| `--ollama-max-dim OLLAMA_MAX_DIM` | Max image dimension in px sent to Ollama VLM (default: `640`) |

#### Examples

```powershell
# Offline OpenCV + RapidOCR (recommended for flowcharts)
python flowchart_to_visio.py diagram.png --engine opencv

# Batch convert a folder
python flowchart_to_visio.py ./samples -o ./output --engine opencv

# Using local Ollama
python flowchart_to_visio.py diagram.png --engine ollama --model moondream:latest
```
