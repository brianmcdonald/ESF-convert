# esf-convert

Convert ECHO Single Form (ESF) XML files to Markdown or Word documents.

## Web Interface

Use the converter directly in your browser - no installation required:

**[Launch Web App](https://esf-convert.brianmcdonald.me)**
The web app runs entirely client-side using WebAssembly. Your files are never uploaded to any server.

## Installation

```bash
uv tool install esf-convert
```

## Usage

```bash
# Convert to Word document (default)
esf-convert form.xml

# Convert to Markdown
esf-convert form.xml -f md

# Specify output file (format auto-detected from extension)
esf-convert form.xml -o report.md

# Explicit format with custom output name
esf-convert form.xml -f md -o my-report

# Leave out the form's own tips and instructions
esf-convert form.xml --no-guidelines
```

### Options

| Option | Description |
|--------|-------------|
| `-o, --output` | Output file path (default: input filename with .docx extension) |
| `-f, --format` | Output format: `docx` (Word, default) or `md` (Markdown). Auto-detected from output extension if not specified. |
| `--no-guidelines` | Leave out the tips and instructions that the form prints with each field. |

## Features

- **Structured output** - Chapters, sections, and subsections with proper heading hierarchy
- **Complete report structure** - Preserves numbered sections even when their response is blank, including final-report fields
- **Field tips** - Form guidelines/tips displayed in italics below each field heading (optional)
- **Tables** - Beneficiary figures, transfer modalities, costs, funding and contact persons as real tables, with the form's own column headers and units
- **Rich text** - Bold, italics, lists and tables in answers are kept, in Word as well as in Markdown
- **Completeness check** - Every filled-in field is traced to the output, and you are warned about any that is missing
- **Choice labels** - Codes are converted to the text shown in the form, using the dictionaries inside the XML file
- **Outcome indicators** - Section 7.2 indicators with definition, baseline, target, and progress values
- **Results** - Section 7.3 results with indicators and activities
- **Final-report details** - Achieved values, final sources and totals, indicator reports, activity reports, and result conclusions
- **Metadata** - Reference numbers, dates, document type (YAML frontmatter in Markdown, table in DOCX)

## Development

Requires Python 3.10+.

```bash
uv run python -m unittest discover -s tests
```

`tests/data/full_form.xml` is a complete form in which every answer, person, organisation and reference is invented. Never add a real form to this repository.

