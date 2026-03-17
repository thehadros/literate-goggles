# PowerPoint Creator

Generate polished `.pptx` presentations from YAML or JSON spec files — no PowerPoint required.

## Features

- **5 slide layouts**: title, content (bullets or body text), two-column, image, blank
- **5 built-in themes**: default, dark, corporate, minimal, vibrant
- **Custom themes**: override any colour or font size via YAML/JSON
- **Speaker notes**: add notes to any slide with `notes:`
- **CLI** or use as a Python library
- **Per-slide background** overrides

---

## Installation

```bash
pip install -r requirements.txt
```

---

## Quick start

### 1. Build from a spec file

```bash
python -m pptx_creator build examples/company_update.yaml -o output.pptx
python -m pptx_creator build examples/tech_talk.json -o tech_talk.pptx
```

### 2. Generate a demo presentation

```bash
python -m pptx_creator demo -o demo.pptx --theme vibrant
```

### 3. List available themes

```bash
python -m pptx_creator themes
```

---

## Spec file format

### Top-level keys

| Key      | Type          | Description                          |
|----------|---------------|--------------------------------------|
| `title`  | string        | Presentation title (file metadata)   |
| `author` | string        | Author name (file metadata)          |
| `theme`  | string / dict | Theme preset name or custom object   |
| `slides` | list          | Ordered list of slide specs          |

### Slide layouts

#### `title`
```yaml
- layout: title
  title: "My Presentation"
  subtitle: "An optional subtitle"
```

#### `content`
```yaml
- layout: content
  title: "Slide Title"
  bullets:
    - "First point"
    - "Second point"
    - "    Sub-point (indent with 4 spaces)"
  # Or use body text instead of bullets:
  # body: "Free-form paragraph text."
  notes: "Speaker notes go here."
```

#### `two_column`
```yaml
- layout: two_column
  title: "Compare Options"
  left_title: "Option A"
  left_bullets:
    - "Advantage 1"
    - "Advantage 2"
  right_title: "Option B"
  right_bullets:
    - "Advantage 1"
    - "Advantage 2"
```

#### `image`
```yaml
- layout: image
  title: "Architecture Diagram"
  image_path: "assets/diagram.png"  # relative or absolute path
  caption: "Figure 1 — System architecture"
```

#### `blank`
```yaml
- layout: blank
  title: "Thank You"
  body: "Optional body text"
```

### Custom theme

```yaml
theme:
  background: "#1E1E1E"
  title_color: "#FFFFFF"
  body_color: "#CCCCCC"
  accent: "#61AFEF"
  title_font_size: 36
  body_font_size: 20
  font_name: "Calibri"
```

### Available theme presets

| Name        | Background | Title       | Accent      |
|-------------|-----------|-------------|-------------|
| `default`   | `#FFFFFF`  | `#1F4E79`   | `#2E75B6`   |
| `dark`      | `#1E1E1E`  | `#FFFFFF`   | `#61AFEF`   |
| `corporate` | `#F5F5F5`  | `#003366`   | `#CC0000`   |
| `minimal`   | `#FFFFFF`  | `#111111`   | `#888888`   |
| `vibrant`   | `#FFFFFF`  | `#E63946`   | `#457B9D`   |

---

## Python API

```python
from pptx_creator import Theme, create_presentation

slides = [
    {"layout": "title", "title": "Hello World", "subtitle": "My first deck"},
    {
        "layout": "content",
        "title": "Key Points",
        "bullets": ["Point one", "Point two", "    Sub-point"],
    },
    {"layout": "blank", "title": "Thanks!", "body": "Any questions?"},
]

create_presentation(
    slides=slides,
    output_path="hello.pptx",
    theme=Theme.preset("vibrant"),
    title="Hello World",
    author="Me",
)
```

---

## CLI reference

```
Usage: python -m pptx_creator [OPTIONS] COMMAND [ARGS]...

Commands:
  build   Build a presentation from a YAML or JSON spec file.
  demo    Generate a demo presentation showcasing all slide layouts.
  themes  List available built-in theme presets.

build options:
  -o, --output PATH   Output .pptx file path.  [default: presentation.pptx]
  --theme TEXT        Theme preset name.
  --title TEXT        Presentation title (overrides spec).
  --author TEXT       Author name stored in file properties.
```
