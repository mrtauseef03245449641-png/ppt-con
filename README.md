# Jupyter Notebook to PowerPoint Converter

Convert Jupyter notebooks (`.ipynb` files) into professional PowerPoint presentations with optional AI enhancement.

## Features

- Converts markdown cells to content slides
- Converts code cells to dedicated code slides with syntax highlighting
- Extracts slide titles from markdown headings (`#`)
- **AI Enhancement**: Uses Ollama to analyze notebook content and generate a summary slide with title, description, and key topics
- Professional blue theme with styled headers and backgrounds
- Customizable output location

## Installation

```bash
pip install -e .
```

Or install dependencies directly:

```bash
pip install nbformat nbconvert python-pptx requests
```

## Requirements

- Python 3.11+
- nbformat >= 5.10.4
- nbconvert >= 7.17.0
- python-pptx >= 1.0.2
- requests (for AI features)
- [Ollama](https://ollama.ai/) (optional, for AI enhancement)

## Usage

Convert a notebook to PowerPoint:

```bash
python main.py notebook.ipynb
```

Specify output file:

```bash
python main.py notebook.ipynb -o presentation.pptx
```

Disable AI enhancement:

```bash
python main.py notebook.ipynb --no-ai
```

Use a specific Ollama model:

```bash
python main.py notebook.ipynb -m llama3.2
```

Verbose output:

```bash
python main.py notebook.ipynb -v
```

## Command-Line Options

- `input` - Path to the input `.ipynb` file (required)
- `-o, --output` - Path for the output `.pptx` file
- `--no-ai` - Disable AI enhancement
- `-m, --model` - Ollama model to use (default: qwen3.5:cloud)
- `-v, --verbose` - Enable verbose output

## How It Works

1. **Reads** the Jupyter notebook using `nbformat`
2. **Analyzes** content with Ollama (if AI enabled) to generate summary
3. **Processes** each cell:
   - Markdown cells become content slides (first heading becomes slide title)
   - Code cells become dedicated code slides with monospace formatting and syntax highlighting
4. **Creates** a PowerPoint with styled title slide and header bars
5. **Adds** an AI-generated summary slide with title, description, and key topics
6. **Saves** the presentation as `.pptx` file

## Example

Given a notebook with:
```markdown
# Introduction
This is my presentation

```python
print("Hello")
```
```

Output: A presentation with title slide, content slide, code slide, and AI summary slide.

## AI Enhancement

When Ollama is running locally, the converter will:
- Analyze the notebook content
- Generate a descriptive title (max 5 words)
- Create a brief summary (max 2 sentences)
- Extract key topics (3-5 keywords)
- Add a summary slide at the end of the presentation

If Ollama is not available, the converter will continue without AI features.