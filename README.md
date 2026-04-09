# MD2PPTX - AI-Powered Markdown to PowerPoint Converter

A multi-agent pipeline that converts Markdown (`.md`) files into structured, visually stunning, professional `.pptx` presentations using AI-powered content analysis and the provided Slide Master templates.

## Architecture

```
MD File → [Parser] → StructuredDoc
        → [Content Analyst (Claude AI)] → StorylinePlan
        → [Layout Engine] → SlideBlueprints
        → [Chart Generator] → Native OOXML Charts
        → [Infographic Generator] → PPTX Shapes
        → [PPTX Renderer] → draft.pptx
        → [Quality Checker (Claude AI)] → final.pptx
```

### Multi-Agent Pipeline

The system uses a **multi-agent architecture** where each stage is an autonomous module:

1. **Markdown Parser** - Regex-based parsing that extracts structure (headings, bullets, tables, numerical data, citations) into a typed `StructuredDocument`.

2. **Content Analyst Agent (Claude AI)** - Analyzes the document and creates a 10-15 slide storyline plan using Claude API with `tool_use` for structured JSON output. Decides slide types, content distribution, chart/infographic placement, and key messages.

3. **Layout Engine** - Maps the storyline to grid-snapped positions using a fixed grid system with consistent margins, columns, and vertical zones.

4. **Chart Generator** - Creates native OOXML charts (bar, column, line, pie, doughnut, area) via python-pptx's chart API. Charts inherit theme colors and are fully editable in PowerPoint.

5. **Infographic Generator** - Programmatically creates process flows, timelines, comparisons, and stat cards as native PPTX shapes (not images).

6. **PPTX Renderer** - Assembles the final presentation using the Slide Master template, applying theme colors, fonts, and backgrounds consistently.

7. **Quality Checker Agent** - Validates the output against presentation design guidelines (slide count, text density, visual variety, content coverage).

### Key Design Decisions

- **Native OOXML charts** instead of image-based: Charts inherit theme colors, are editable in PowerPoint, and work across Google Slides and LibreOffice.
- **Template auto-detection**: Adapter pattern handles all 3 provided Slide Master variants.
- **Grid system**: All elements snap to a fixed grid with consistent margins and spacing.
- **Infographic-first approach**: AI decides if content should be visualized; shapes are generated programmatically.
- **No external images**: All visual elements are native PPTX shapes - no copyright concerns.

## Setup Instructions

### Prerequisites
- Python 3.10+
- An Anthropic API key (for Claude AI content analysis)

### Installation

```bash
# Clone the repository
git clone <repo-url>
cd md2pptx

# Install dependencies
pip install -r requirements.txt

# Set your Anthropic API key
export ANTHROPIC_API_KEY="sk-ant-..."
```

## Run Steps

### Single File Conversion
```bash
python -m md2pptx convert input.md -t template.pptx -o output.pptx -v
```

### Batch Conversion (All Test Cases)
```bash
python -m md2pptx batch "Test Cases/" -t template.pptx --output-dir outputs/ -v
```

### CLI Options
```
python -m md2pptx convert <input.md> [options]

Arguments:
  input.md              Path to the input markdown file

Options:
  -t, --template PATH   Path to the Slide Master PPTX template (required)
  -o, --output PATH     Output PPTX file path (default: {stem}_output.pptx)
  -v, --verbose         Show detailed progress
  --api-key KEY         Anthropic API key (default: ANTHROPIC_API_KEY env var)
```

## Project Structure

```
md2pptx/
├── cli.py                    # CLI entry point (argparse)
├── main.py                   # Pipeline orchestrator
├── config.py                 # Grid constants, EMU measurements
├── models.py                 # Pydantic data models
├── agents/
│   ├── content_analyst.py    # Claude AI: storyline + slide distribution
│   └── quality_checker.py    # Claude AI: validate against guidelines
├── parser/
│   ├── markdown_parser.py    # Markdown → StructuredDocument
│   ├── table_extractor.py    # Pipe-delimited table parsing
│   └── data_detector.py      # Find chart-worthy numerical data
├── layout/
│   ├── engine.py             # Map storyline → positioned blueprints
│   ├── grid.py               # Grid system (margins, columns, zones)
│   └── template_adapter.py   # Abstracts 3 template formats
├── charts/
│   ├── chart_builder.py      # Native OOXML charts via python-pptx
│   └── data_transformer.py   # Normalize data for charting
├── infographics/
│   ├── process_flow.py       # Step-by-step flows with numbered badges
│   ├── timeline.py           # Chronological timelines
│   ├── comparison.py         # Side-by-side comparison cards
│   ├── stat_cards.py         # Big number / KPI highlight cards
│   └── icon_shapes.py        # Numbered circles, geometric icons
├── renderer/
│   ├── pptx_renderer.py      # Final PPTX assembly
│   ├── shape_factory.py      # Reusable shape creation helpers
│   ├── text_formatter.py     # Rich text, bullets, hierarchy
│   └── color_manager.py      # Theme-aware color resolution
└── utils/
    ├── emu_helpers.py         # EMU/Inches/Pt conversions
    └── text_utils.py          # Truncation, line counting
```

## Slide Flow

Every presentation follows this structured flow:
1. **Title Slide** - Document title and subtitle
2. **Executive Summary** - Key highlights as stat cards
3. **Section Content** - Organized by topic with infographics
4. **Data Slides** - Charts and tables from numerical data
5. **Conclusion** - Key takeaways with numbered points
6. **Thank You** - Closing slide

## Technology Stack

| Component | Technology | Purpose |
|-----------|-----------|---------|
| Language | Python 3.12 | Core implementation |
| PPTX Generation | python-pptx | Native PowerPoint file creation |
| AI Analysis | Anthropic Claude API | Content analysis & quality checking |
| Data Models | Pydantic | Typed data structures & validation |
| Charts | OOXML (native) | Theme-aware, editable charts |

## Dependencies

- `python-pptx>=1.0.0` - PowerPoint file generation
- `anthropic>=0.70.0` - Claude AI API client
- `pydantic>=2.0.0` - Data model validation
- `Pillow>=10.0.0` - Image processing support
