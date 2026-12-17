# md2ppt

Convert Markdown files to PowerPoint presentations, with optional AI-powered refinement.

## Installation

```bash
python -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Configuration

Basic conversion works offline. For interactive mode, create a dedicated md2ppt
key in [Gateway Admin](https://gateway-admin.aitools.corp.fisherpaykel.com/keys).
Set `MD2PPT_GATEWAY_KEY` in the environment or a private `.env` file.
Alternatively, store the key alone in `~/.config/md2ppt/gateway.key` with mode 600.
The default model is `claude-sonnet-5-5`.

## Usage

Basic conversion:

```bash
python md2ppt.py slides.md
```

Interactive mode (AI asks questions to refine your presentation):

```bash
python md2ppt.py slides.md -i
```

Specify output file:

```bash
python md2ppt.py slides.md -o presentation.pptx
```

Use a different model:

```bash
python md2ppt.py slides.md -i -m gemini-3.8-flash
```

## Markdown Format

- `#` H1 headings create new slides
- `##` H2 becomes a subtitle (if first element) or section header
- `-` or `*` for bullet points (nesting supported)
- Regular paragraphs become slide text

### Example

```markdown
# Welcome to md2ppt
## A Markdown to PowerPoint Converter

# Features

- Simple markdown syntax
- Automatic slide creation
- Bullet point support
  - Nested bullets work too
  - Up to 3 levels deep

# How It Works

## Headings Create Slides

- H1 (`#`) creates a new slide
- H2 (`##`) becomes a subtitle
- Bullet points become slide content

# Get Started

- Install dependencies: `pip install -r requirements.txt`
- Run: `python md2ppt.py your_file.md`
- Open the generated `.pptx` file
```
