#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#     "lxml>=5.0.0",
#     "python-docx>=1.1.0",
# ]
# ///
"""
ESF (ECHO Single Form) XML to Markdown/DOCX Converter

Usage:
    esf-convert <input.xml> [-o output.docx] [-f md|docx] [--no-guidelines]

Options:
    -o, --output      Specify output filename (default: input filename with .docx extension)
    -f, --format      Output format: docx (Word document, default) or md (markdown)
    --no-guidelines   Leave out the form's own tips and instructions

How it works: ``parse_esf_xml`` turns the XML into a dictionary,
``build_document`` turns that into a list of headings, paragraphs, list items
and tables, and ``generate_markdown`` / ``generate_docx`` only have to write
those few block types out.
"""

import argparse
import html
import json
import re
import sys
from dataclasses import dataclass, field, replace
from html.parser import HTMLParser
from io import BytesIO
from pathlib import Path

from docx import Document
from lxml import etree


class ESFError(ValueError):
    """The input is not an ESF export that can be converted."""


# ---------------------------------------------------------------------------
# Rich text: HTML answers -> blocks
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class Run:
    """A piece of text with one style."""
    text: str
    bold: bool = False
    italic: bool = False
    underline: bool = False


@dataclass
class Heading:
    level: int  # 0 is the document title, 1 a chapter
    text: str


@dataclass
class Paragraph:
    runs: list[Run]


@dataclass
class ListItem:
    runs: list[Run]
    ordered: bool = False
    depth: int = 1
    number: int = 1


@dataclass
class Table:
    """Rows of cells. The first row is the header."""
    rows: list[list[list[Run]]]


def runs_text(runs: list[Run]) -> str:
    return ''.join(run.text for run in runs)


def block_text(block) -> str:
    if isinstance(block, Heading):
        return block.text
    if isinstance(block, Table):
        return '\n'.join(runs_text(cell) for row in block.rows for cell in row)
    return runs_text(block.runs)


HTML_TAGS = (
    'a|abbr|b|big|blockquote|body|br|center|code|col|colgroup|dd|del|div|dl|dt|em|font|'
    'h[1-6]|head|hr|html|i|img|ins|li|ol|p|pre|s|script|section|small|span|strike|strong|'
    r'style|sub|sup|table|tbody|td|tfoot|th|thead|tr|tt|u|ul|[a-z]\w*:\w+'
)
TAG = rf'</?(?:{HTML_TAGS})(?=[\s/>])[^<>]*>'
# A "<" that does not open a tag is text, as in "children <5 years".
LITERAL_LESS_THAN = re.compile(rf'<(?!!--)(?!{TAG[1:]})', re.IGNORECASE)
# Characters that XML, and therefore Word, cannot store.
ILLEGAL_CHARACTERS = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]')

BOLD_TAGS = {'b', 'strong', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'}
ITALIC_TAGS = {'i', 'em'}
BLOCK_TAGS = {
    'p', 'div', 'dl', 'dt', 'blockquote', 'section', 'pre', 'hr', 'center',
    'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
}


class RichTextParser(HTMLParser):
    """Collect the blocks of an HTML fragment."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.blocks = []
        self.runs = []
        self.bold = self.italic = self.underline = self.hidden = 0
        self.lists = []  # [ordered, items so far] for each open list
        self.item = None  # the ListItem that the next text belongs to
        self.table = None
        self.table_depth = 0
        self.in_cell = False

    def handle_starttag(self, tag, attrs):
        if tag in ('script', 'style'):
            self.hidden += 1
        elif tag == 'br':
            self.add_text('\n')
        elif tag == 'table':
            self.table_depth += 1
            if self.table_depth == 1:
                self.end_block()
                self.table = []
        elif tag == 'tr' and self.table_depth == 1:
            self.end_cell()
            self.table.append([])
        elif tag in ('td', 'th') and self.table_depth == 1:
            self.end_cell()
            self.in_cell = True
        elif tag in ('ul', 'ol'):
            self.end_block()
            self.lists.append([tag == 'ol', 0])
        elif tag in ('li', 'dd'):
            self.end_block()
            ordered = False
            number = 1
            if tag == 'li' and self.lists:
                self.lists[-1][1] += 1
                ordered, number = self.lists[-1]
            self.item = ListItem([], ordered, max(len(self.lists), 1), number)
            if self.in_cell:
                self.add_text(f'{number}. ' if ordered else '- ')
        elif tag in BLOCK_TAGS:
            self.end_block()
        if tag in BOLD_TAGS:
            self.bold += 1
        elif tag in ITALIC_TAGS:
            self.italic += 1
        elif tag == 'u':
            self.underline += 1

    def handle_endtag(self, tag):
        if tag in ('script', 'style'):
            self.hidden = max(self.hidden - 1, 0)
        elif tag == 'table' and self.table_depth:
            self.table_depth -= 1
            if self.table_depth == 0:
                self.end_table()
        elif tag in ('td', 'th', 'tr') and self.table_depth == 1:
            self.end_cell()
        elif tag in ('ul', 'ol'):
            self.end_block()
            if self.lists:
                self.lists.pop()
            self.item = None
        elif tag in ('li', 'dd'):
            self.end_block()
            self.item = None
        elif tag in BLOCK_TAGS:
            self.end_block()
        if tag in BOLD_TAGS:
            self.bold = max(self.bold - 1, 0)
        elif tag in ITALIC_TAGS:
            self.italic = max(self.italic - 1, 0)
        elif tag == 'u':
            self.underline = max(self.underline - 1, 0)

    def handle_data(self, data):
        if self.hidden:
            return
        if not data.strip():
            data = ' '  # line breaks between tags only format the source
        self.add_text(data)

    def add_text(self, text):
        self.runs.append(Run(text, self.bold > 0, self.italic > 0, self.underline > 0))

    def end_block(self):
        if self.in_cell:
            if runs_text(self.runs).strip():
                self.add_text('\n')
            return
        for runs in split_paragraphs(self.runs):
            if self.item is not None:
                self.blocks.append(replace(self.item, runs=runs))
                self.item = None
            else:
                self.blocks.append(Paragraph(runs))
        self.runs = []

    def end_cell(self):
        if self.in_cell:
            if not self.table:
                self.table.append([])
            self.table[-1].append(tidy_runs(self.runs))
            self.runs = []
            self.item = None
            self.in_cell = False

    def end_table(self):
        self.end_cell()
        rows = [row for row in self.table if any(row)]
        if rows:
            width = max(len(row) for row in rows)
            self.blocks.append(Table([row + [[]] * (width - len(row)) for row in rows]))
        self.table = None

    def close(self):
        super().close()
        if self.table is not None:
            self.end_table()
        self.end_block()


def tidy_runs(runs: list[Run]) -> list[Run]:
    """Join runs of the same style and remove surplus whitespace."""
    tidy = []
    ends_with = '\n'  # what the text so far ends with; drops leading whitespace
    for run in runs:
        text = re.sub(r'[^\S\n]+', ' ', run.text)
        text = re.sub(r' ?\n ?', '\n', text)
        if ends_with in ' \n':
            text = text.lstrip(' ')
        if not text:
            continue
        ends_with = text[-1]
        if tidy and replace(tidy[-1], text='') == replace(run, text=''):
            tidy[-1] = replace(tidy[-1], text=tidy[-1].text + text)
        else:
            tidy.append(replace(run, text=text))
    while tidy and not tidy[0].text.strip():
        tidy.pop(0)
    while tidy and not tidy[-1].text.strip():
        tidy.pop()
    if tidy:
        tidy[0] = replace(tidy[0], text=tidy[0].text.lstrip())
        tidy[-1] = replace(tidy[-1], text=tidy[-1].text.rstrip())
    return tidy


def split_paragraphs(runs: list[Run]) -> list[list[Run]]:
    """Split runs into paragraphs wherever there is an empty line."""
    paragraphs = [[]]
    for run in tidy_runs(runs):
        first, *others = re.split(r'\n{2,}', run.text)
        paragraphs[-1].append(replace(run, text=first))
        for text in others:
            paragraphs.append([replace(run, text=text)])
    return [tidy for tidy in map(tidy_runs, paragraphs) if tidy]


def parse_rich_text(content: str) -> list:
    """Convert the HTML of an answer, label or tip to a list of blocks."""
    if not content:
        return []
    content = ILLEGAL_CHARACTERS.sub('', content)
    parser = RichTextParser()
    parser.feed(LITERAL_LESS_THAN.sub('&lt;', content))
    parser.close()
    return parser.blocks


def plain_text(content: str) -> str:
    """Return the text of an HTML fragment without its formatting."""
    return '\n'.join(block_text(block) for block in parse_rich_text(content))


# ---------------------------------------------------------------------------
# Reading the form
# ---------------------------------------------------------------------------

CHOICE_TYPES = {'DROPDOWN', 'INPUT-RADIO', 'INPUT-CHECKBOXES', 'INPUT-MC', 'AUTOCOMPLETE'}
NUMBER_TYPE = 'INPUT-AUTONUMERIC'

OUTCOME_INDICATOR_FIELDS = {
    'SOITYP': 'type',
    'SOISD': 'definition',
    'SOIS': 'source',
    'SOIVB': 'baseline',
    'SOIV': 'target',
    'SOIVIr': 'progress',
    'SOIVFr': 'achieved',
    'SOICo': 'comments',
    'SOIIr': 'interim_update',
    'SOIFr': 'final_report',
}
RESULT_INDICATOR_FIELDS = {
    'RITYP': 'type',
    'RIKR': 'standard_indicator',
    'RISD': 'definition',
    'RIS': 'source',
    'RISFr': 'source_final',
    'RIB': 'baseline',
    'RIT': 'target',
    'RITIr': 'progress',
    'RITFr': 'achieved',
    'RIPC': 'comments',
}
ACTIVITY_FIELDS = {
    'RASD': 'short_description',
    'RALD': 'detailed_description',
    'RAFr': 'final_report',
}
RESULT_FIELDS = {
    'RT': 'title',
    'RS': 'sector',
    'RSSN': 'subsector',
    'RAm': 'amount',
    'RAmFr': 'final_amount',
    'RICo': 'comments_on_indicators',
    'RIIr': 'indicators_interim_update',
    'RIFr': 'indicators_final_report',
    'RIr': 'activities_interim_update',
    'RFr': 'final_report',
}


def format_number(value: str) -> str:
    """Format a number as 1,234.56, whichever separators it was written with."""
    value = value.strip()
    if value in ('', '.'):
        return ''
    number = value.replace(' ', '')
    if ',' in number and '.' in number:
        # The separator that comes last is the decimal one.
        thousands, decimal = ('.', ',') if number.rfind(',') > number.rfind('.') else (',', '.')
        number = number.replace(thousands, '').replace(decimal, '.')
    elif re.fullmatch(r'-?\d{1,3}(,\d{3})+', number):
        number = number.replace(',', '')  # fields have at most two decimals
    elif re.fullmatch(r'-?\d{1,3}(\.\d{3}){2,}', number):
        number = number.replace('.', '')
    else:
        number = number.replace(',', '.')
    if not re.fullmatch(r'-?(\d+\.?\d*|\.\d+)', number):
        return value
    amount = float(number)
    return f'{amount:,.0f}' if amount == int(amount) else f'{amount:,.2f}'


class FormSchema:
    """What the XML says about its own fields.

    Every export carries the labels, tips, types, units and dropdown
    dictionaries of the form it was made with, so none are hardcoded here.
    """

    def __init__(self, root: etree._Element | None = None):
        self.labels = {}
        self.fields = {}
        self.columns = {}
        self.dictionaries = {}
        self.sources = {}  # position of every element, to trace answers
        self.unknown_codes = []
        if root is None:
            return
        for label in root.iter('label'):
            if label.get('ref'):
                text = (label.text or '').replace('<![CDATA[', '').replace(']]>', '')
                self.labels[label.get('ref')] = text.strip()
        for ref in root.iter('ref'):
            data = ref.find('data')
            if ref.get('ref') and data is not None:
                self.fields[ref.get('ref')] = dict(data.attrib)
                self.columns[ref.get('ref')] = [
                    self.labels.get(column.get('label', ''), '')
                    for column in ref.findall('cols/data')
                ]
        for dictionary in root.iter('dic'):
            self.dictionaries[dictionary.get('ref')] = {
                (option.findtext('val') or '').strip(): (option.findtext('txt') or '').strip()
                for option in dictionary.findall('data')
            }
        self.sources = {elem: index for index, elem in enumerate(root.iter('element'))}

    def type(self, ref: str) -> str:
        return self.fields.get(ref, {}).get('type', '')

    def label(self, ref: str) -> str:
        return self.labels.get(self.fields.get(ref, {}).get('label', ref), '')

    def guideline(self, ref: str) -> str:
        return self.labels.get(self.fields.get(ref, {}).get('guideline', ''), '')

    def raw_answer(self, elem: etree._Element) -> str:
        """Return what was filled in, or '' for the form's own empty values."""
        ref = elem.get('ref', '')
        value = (elem.text or '').strip()
        if value in ('', '.') or '{{' in value:
            return ''
        if value == '-1' and self.type(ref) != NUMBER_TYPE:
            return ''  # "Please select"
        # Heading fields use 1 as an internal visibility flag.
        if value == '1' and (
            self.type(ref) == 'LABEL'
            or ref.lower().startswith('heading')
            or ref.endswith('_HEAD')
        ):
            return ''
        return value

    def answer(self, elem: etree._Element) -> str:
        """Return an answer the way the form shows it to the reader."""
        ref = elem.get('ref', '')
        value = self.raw_answer(elem)
        if not value:
            return ''
        if self.type(ref) in CHOICE_TYPES:
            choice = self.choice(ref, value)
            if choice is None:
                self.unknown_codes.append((ref, value))
                return value
            return html.escape(choice, quote=False)
        if self.type(ref) == NUMBER_TYPE:
            number = format_number(value)
            symbol = self.labels.get(self.fields[ref].get('symbol', ''), '')
            return f'{number}%' if symbol == '%' else f'{symbol}{number}'
        return value

    def choice(self, ref: str, value: str) -> str | None:
        """Translate one or more dictionary codes, or return None."""
        options = self.dictionaries.get(self.fields[ref].get('dic', ''), {})
        if value in options:
            return options[value]
        # Codes can contain a separator themselves ("AFG;1"), so take the
        # longest code that fits at each step.
        parts = re.split(r'\s*([,;|])\s*', value)
        chosen = []
        while parts:
            for end in range(len(parts), 0, -1):
                code = ''.join(parts[:end])
                if code in options:
                    chosen.append(options[code])
                    parts = parts[end + 1:]
                    break
            else:
                return None
        return '; '.join(chosen)


def is_template(node: etree._Element) -> bool:
    return node.tag == 'tpl' or '{{' in node.get('uid', '')


def child_elements(node: etree._Element):
    """Yield the fields directly inside a chapter or row, skipping templates."""
    for child in node:
        if not isinstance(child.tag, str) or is_template(child):
            continue
        if child.tag == 'element':
            yield child
        else:
            yield from child_elements(child)


def container_rows(elem: etree._Element) -> list[list[etree._Element]]:
    """Return the fields of each concrete row of a table or repeater."""
    data = elem.find('data')
    if data is None:
        return []
    rows = [list(child_elements(row)) for row in data.findall('row') if not is_template(row)]
    if not rows:
        rows = [list(child_elements(data))]
    return [row for row in rows if row]


def answered_elements(node: etree._Element, schema: FormSchema):
    """Yield every filled-in field below a chapter, at any depth."""
    for elem in child_elements(node):
        if elem.find('data') is not None:
            yield from answered_elements(elem, schema)
        elif schema.raw_answer(elem):
            yield elem


def extract_section_number(label: str) -> tuple[str, str]:
    """Split "1.4.2 Title" or "1. Title" into number and title."""
    label = label.strip()
    match = re.match(r'(\d{1,2}(?:\.\d{1,2})+\.?|\d{1,2}\.)(?:\s+|$)(.*)', label, re.DOTALL)
    if match:
        return match.group(1).rstrip('.'), match.group(2).strip()
    return '', label


def split_label(label: str) -> tuple[str, str]:
    """Split a label into its title and the instructions that follow it."""
    parts = re.split(r'<br\s*/?>', label, maxsplit=1, flags=re.IGNORECASE)
    title = ' '.join(plain_text(parts[0]).split())
    if len(parts) == 2 and title:
        return title, parts[1] if plain_text(parts[1]) else ''
    return ' '.join(plain_text(label).split()), ''


def is_numbered(label: str) -> bool:
    return bool(extract_section_number(split_label(label)[0])[0])


def parse_table(elem: etree._Element, schema: FormSchema) -> list[list[dict]]:
    """Read a table field into rows of cells, header first."""
    ref = elem.get('ref', '')
    rows = []
    for fields in container_rows(elem):
        row = []
        for cell in fields:
            content = schema.answer(cell)
            if not content and schema.type(cell.get('ref', '')) == 'LABEL':
                content = schema.label(cell.get('ref', ''))
            row.append({'content': content, 'source': schema.sources.get(cell)})
        rows.append(row)
    if not rows:
        return []
    if schema.type(ref) == 'TABLE':
        rows.insert(0, [{'content': label} for label in schema.columns.get(ref, [])])

    # The form pads its tables with empty rows and columns.
    width = max(len(row) for row in rows)
    rows = [row + [{'content': ''}] * (width - len(row)) for row in rows]
    empty = [[not plain_text(cell['content']) for cell in row] for row in rows]
    columns = [i for i in range(width) if not all(row[i] for row in empty)]
    return [
        [row[i] for i in columns]
        for index, row in enumerate(rows)
        if index == 0 or not all(empty[index])
    ]


def parse_fields(elem: etree._Element, schema: FormSchema, nested: bool = False) -> list[dict]:
    """Turn one form field, with everything inside it, into printable elements.

    Numbered fields are report sections and are kept even when blank; other
    fields only appear when they were filled in.
    """
    ref = elem.get('ref', '')
    label = schema.label(ref)
    numbered = is_numbered(label)
    element = {
        'ref': ref,
        'label': label,
        'content': '',
        'guideline': schema.guideline(ref),
        'source': schema.sources.get(elem),
    }

    if elem.find('data') is None:
        element['content'] = schema.answer(elem)
        element['inline'] = nested and not numbered
        is_instruction = schema.type(ref) == 'LABEL' and 'head' not in ref.lower()
        if not numbered and is_instruction and not element['content']:
            element.update(content=label, label='', note=True)
            return [element] if (elem.text or '').strip() == '1' else []
        flagged = (elem.text or '').strip() == '1' and not element['content']
        return [element] if numbered or element['content'] or (flagged and label) else []

    if schema.type(ref) in ('STATIC-TABLE', 'TABLE'):
        element['table'] = parse_table(elem, schema)
        return [element] if numbered or element['table'] else []

    # Anything else with rows is a repeater, such as sectors or partners.
    elements = [element] if numbered else []
    rows = container_rows(elem)
    title = extract_section_number(split_label(label)[0])[1]
    title = re.sub(r'\s*\([^)]*\)', '', title).strip()
    for number, row in enumerate(rows, 1):
        fields = [item for child in row for item in parse_fields(child, schema, nested=True)]
        if title and fields and (len(rows) > 1 or any(item.get('inline') for item in fields)):
            elements.append({
                'ref': ref, 'label': '', 'content': '', 'guideline': '',
                'group': f'{title} ({number} of {len(rows)})', 'group_number': number,
            })
        elements.extend(fields)
    return elements


def parse_items(container: etree._Element, fields: dict, schema: FormSchema) -> list[dict]:
    """Parse repeated items, such as indicators, that have a fixed layout."""
    items = []
    for row in container_rows(container):
        item = {'sources': {}}
        for elem in row:
            key = fields.get(elem.get('ref', ''))
            if key:
                item[key] = schema.answer(elem)
                item['sources'][key] = schema.sources.get(elem)
        if any(item.get(key) for key in fields.values()):
            items.append(item)
    return items


def parse_result_chapter(chapter: etree._Element, schema: FormSchema | None = None) -> dict:
    """Parse a RESULT chapter (section 7.3)."""
    schema = schema or FormSchema()
    result = {key: '' for key in RESULT_FIELDS.values()}
    result.update(indicators=[], activities=[], sources={})

    def read(node):
        for elem in child_elements(node):
            ref = elem.get('ref', '')
            if ref == 'RI':
                result['indicators'] += parse_items(elem, RESULT_INDICATOR_FIELDS, schema)
            elif ref == 'RA':
                result['activities'] += parse_items(elem, ACTIVITY_FIELDS, schema)
            elif ref in RESULT_FIELDS:
                key = RESULT_FIELDS[ref]
                result[key] = schema.answer(elem)
                result['sources'][key] = schema.sources.get(elem)
            elif elem.find('data') is not None:
                read(elem)

    read(chapter)
    return result


def parse_esf_xml(xml_source: Path | bytes) -> dict:
    """Parse ESF XML from a file path or bytes.

    Args:
        xml_source: Either a Path to an XML file or XML content as bytes.

    Returns:
        Parsed data dictionary with metadata, chapters, results and answers.

    Raises:
        ESFError: If the input is not an ESF export.
    """
    content = xml_source if isinstance(xml_source, bytes) else Path(xml_source).read_bytes()
    parser = etree.XMLParser(recover=True)
    try:
        root = etree.fromstring(content, parser)
    except etree.XMLSyntaxError as error:
        raise ESFError(f'this is not a valid XML file ({error.msg})') from error
    if root is None:
        raise ESFError('this is not a valid XML file')
    if next(root.iter('chapter'), None) is None:
        raise ESFError('this XML file is not an ECHO Single Form export (it has no chapters)')

    warnings = []
    if len(parser.error_log):
        warnings.append(
            f'The XML is damaged at line {parser.error_log[0].line}, '
            'so some content may be missing.'
        )

    schema = FormSchema(root)

    metadata = {}
    vars_elem = root.find('.//vars')
    if vars_elem is not None:
        for child in vars_elem:
            if isinstance(child.tag, str) and plain_text(child.text or ''):
                metadata[child.tag] = plain_text(child.text)
    project = root if root.tag == 'project' else root.find('.//project')
    if project is not None:
        if project.get('version'):
            metadata['xml_version'] = project.get('version')
        if project.get('export_date'):
            metadata['export_date'] = project.get('export_date')

    chapters = []
    results = []
    answers = []
    for chapter in root.iter('chapter'):
        if chapter.get('template') == 'TRUE':
            continue

        name = chapter.get('name', '')
        title = schema.labels.get(chapter.get('label', ''), f'Chapter {name}')
        for elem in answered_elements(chapter, schema):
            ref = elem.get('ref', '')
            answers.append({
                'source': schema.sources[elem],
                'ref': ref,
                'label': split_label(schema.label(ref))[0],
                'chapter': split_label(title)[0],
                'value': schema.raw_answer(elem),
                'is_text': schema.type(ref) not in CHOICE_TYPES | {NUMBER_TYPE},
            })

        if chapter.get('group') == 'RESULT':
            result = parse_result_chapter(chapter, schema)
            if any(value for key, value in result.items() if key != 'sources'):
                results.append(result)
            continue

        elements = []
        outcome_indicators = []
        for elem in child_elements(chapter):
            if elem.get('ref') == 'SOI':
                outcome_indicators += parse_items(elem, OUTCOME_INDICATOR_FIELDS, schema)
            else:
                elements += parse_fields(elem, schema)

        if title or elements or outcome_indicators:
            chapters.append({
                'label_ref': chapter.get('label', ''),
                'name': name,
                'title': title,
                'group': chapter.get('group', ''),
                'group_label': schema.labels.get(chapter.get('default_label', ''), ''),
                'elements': elements,
                'outcome_indicators': outcome_indicators,
            })

    for ref, value in schema.unknown_codes:
        label = split_label(schema.label(ref))[0] or ref
        warnings.append(f'"{label}" is shown as the code {value}: the form has no text for it.')

    return {
        'metadata': metadata,
        'labels': schema.labels,
        'chapters': chapters,
        'results': results,
        'answers': answers,
        'warnings': warnings,
    }


# ---------------------------------------------------------------------------
# Building the document
# ---------------------------------------------------------------------------

@dataclass
class ReportDocument:
    """The converted form, independent of the output format."""
    include_guidelines: bool = True
    indent: int = 0  # extra heading levels, for chapters repeated per country
    blocks: list = field(default_factory=list)
    printed: dict = field(default_factory=dict)  # answer source -> printed text

    def record(self, source: int | None, blocks: list):
        if source is not None:
            text = '\n'.join(block_text(block) for block in blocks)
            self.printed[source] = self.printed.get(source, '') + text

    def heading(self, level: int, text: str, source: int | None = None):
        block = Heading(level + self.indent, ' '.join(text.split()))
        self.blocks.append(block)
        self.record(source, [block])

    def text(self, content: str, source: int | None = None):
        blocks = parse_rich_text(content)
        self.blocks += blocks
        self.record(source, blocks)

    def guideline(self, content: str):
        if not self.include_guidelines:
            return
        for block in parse_rich_text(content):
            if not isinstance(block, Table):
                block.runs = [replace(run, italic=True) for run in block.runs]
            self.blocks.append(block)

    def field(self, label: str, content: str, source: int | None = None, bullet: bool = False):
        """Add "Label: value", with longer values below the label."""
        blocks = parse_rich_text(content)
        self.record(source, blocks)
        label = label.rstrip(' :')
        runs = [Run(label if label.endswith('?') else f'{label}:', bold=True)]
        if len(blocks) == 1 and isinstance(blocks[0], Paragraph):
            runs += [Run(' ')] + blocks.pop().runs
        self.blocks.append(ListItem(runs) if bullet else Paragraph(runs))
        self.blocks += blocks

    def table(self, rows: list[list[dict]]):
        table = Table([])
        for row in rows:
            cells = []
            for cell in row:
                blocks = parse_rich_text(cell['content'])
                self.record(cell.get('source'), blocks)
                runs = []
                for block in blocks:
                    if runs:
                        runs.append(Run('\n'))
                    if isinstance(block, ListItem):
                        runs.append(Run(f'{block.number}. ' if block.ordered else '- '))
                    if isinstance(block, Table):
                        runs.append(Run(block_text(block)))
                    else:
                        runs += block.runs
                cells.append(runs)
            table.rows.append(cells)
        self.blocks.append(table)


def add_item_fields(document: ReportDocument, item: dict, fields: list[tuple], bullet=False):
    """Add the filled-in fields of an item, and blank ones marked to be kept."""
    for key, label, keep_blank in fields:
        if item.get(key) or keep_blank:
            document.field(label, item.get(key, ''), item.get('sources', {}).get(key), bullet)


def add_item_section(document: ReportDocument, item: dict, key: str, title: str, keep_blank=False):
    if item.get(key) or keep_blank:
        document.heading(4, title)
        document.text(item.get(key, ''), item.get('sources', {}).get(key))


def add_elements(document: ReportDocument, elements: list[dict]):
    level = group_level = 1
    for element in elements:
        source = element.get('source')
        if element['ref'] == 'AT':
            continue  # already used as the document title
        if element.get('group'):
            if element['group_number'] == 1:
                group_level = min(level + 1, 4)
            document.heading(group_level, element['group'])
            continue
        if element.get('note'):
            document.guideline(element['content'])
            continue

        title, instructions = split_label(element['label'])
        if element.get('inline') and title and not element.get('table'):
            document.field(title, element['content'], source)
            continue

        section, title = extract_section_number(title)
        if section:
            level = min(len(section.split('.')), 3)
            document.heading(level, f'{section}. {title}')
        elif title and not title.startswith('['):
            document.heading(2, title)
        elif title:
            document.field(title, element['content'], source)
            continue

        document.guideline(instructions)
        document.guideline(element.get('guideline', ''))
        document.text(element['content'], source)
        if element.get('table'):
            document.table(element['table'])


def add_outcome_indicators(document: ReportDocument, indicators: list[dict]):
    document.heading(2, '7.2. Outcome Indicators')
    for number, indicator in enumerate(indicators, 1):
        document.heading(3, f'Outcome Indicator {number}')
        add_item_fields(document, indicator, [
            ('type', 'Indicator', False),
            ('definition', 'Definition', False),
            ('source', 'Source', False),
            ('baseline', 'Baseline', False),
            ('target', 'Target', False),
            ('progress', 'Progress', False),
            ('achieved', 'Achieved Value', True),
            ('comments', 'Comments', False),
            ('interim_update', 'Interim Update', False),
            (
                'final_report',
                '[FIN] Report on indicator, baseline, progress, target and achieved value',
                True,
            ),
        ])


def add_results(document: ReportDocument, results: list[dict]):
    document.heading(2, '7.3. Results')
    for number, result in enumerate(results, 1):
        title = plain_text(result['title']) or '(no title)'
        document.heading(3, f'Result {number}: {title}', result.get('sources', {}).get('title'))
        add_item_fields(document, result, [
            ('sector', 'Sector', False),
            ('subsector', 'Subsector', False),
            ('amount', 'Estimated Amount', False),
            ('final_amount', '[FIN] Final Total Amount', True),
        ])

        if result['indicators']:
            document.heading(4, 'Result Indicators')
        for position, indicator in enumerate(result['indicators'], 1):
            # Predefined ECHO indicators may have no definition of their own.
            name = 'definition' if indicator.get('definition') else 'standard_indicator'
            add_item_fields(document, indicator, [(name, f'Indicator {position}', True)])
            standard = [('standard_indicator', 'Standard Indicator', False)]
            add_item_fields(document, indicator, [
                ('type', 'Type / Subsector', False),
                *(standard if name == 'definition' else []),
                ('source', 'Source', False),
                ('source_final', '[FIN] Source', True),
                ('baseline', 'Baseline', False),
                ('target', 'Target', False),
                ('progress', 'Progress', False),
                ('achieved', 'Achieved Value', True),
                ('comments', 'Comments', False),
            ], bullet=True)

        add_item_section(document, result, 'comments_on_indicators', 'Comments on All Indicators')
        add_item_section(
            document, result, 'indicators_interim_update', '[INT] Update on All Indicators'
        )
        add_item_section(
            document, result, 'indicators_final_report', '[FIN] Report on All Indicators', True
        )

        if result['activities']:
            document.heading(4, 'Activities')
        for position, activity in enumerate(result['activities'], 1):
            sources = activity.get('sources', {})
            add_item_fields(document, activity, [
                ('short_description', f'Activity {position}', True),
            ])
            document.text(
                activity.get('detailed_description', ''), sources.get('detailed_description')
            )
            add_item_fields(document, activity, [
                ('final_report', '[FIN] Report on the Activity', True),
            ])

        add_item_section(
            document, result, 'activities_interim_update', '[INT] Update on All Activities'
        )
        add_item_section(
            document, result, 'final_report', '[FIN] General Conclusions on This Result', True
        )


def repeated_chapter_title(chapter: dict, number: int, total: int) -> str:
    """Name one copy of a repeated chapter, such as "Country 2 of 6: Kenya"."""
    title = f"{plain_text(chapter.get('group_label', '')) or 'Country'} {number} of {total}"
    answers = {element['ref']: plain_text(element['content']) for element in chapter['elements']}
    country = answers.get('AreaGeo_CTR') or answers.get('AreaGeo_NAM')
    return f'{title}: {country}' if country else title


def build_document(data: dict, include_guidelines: bool = True) -> ReportDocument:
    """Lay out parsed ESF data as a list of blocks."""
    document = ReportDocument(include_guidelines)

    elements = [element for chapter in data['chapters'] for element in chapter['elements']]
    title = next((e for e in elements if e['ref'] == 'AT' and plain_text(e['content'])), None)
    if title:
        document.heading(0, plain_text(title['content']), title.get('source'))
    else:
        document.heading(0, 'ECHO Single Form')

    results = data['results']
    previous_group = ''
    for chapter in data['chapters']:
        # A form for several countries repeats chapter 2 for each of them.
        # Print the chapter once, with the countries below it.
        group = chapter.get('group', '')
        repeats = [c for c in data['chapters'] if group and c.get('group') == group]
        if not group or group != previous_group:
            chapter_title, instructions = split_label(chapter['title'])
            section, name = extract_section_number(chapter_title)
            if name:
                document.heading(1, f'{section}. {name}' if section else name)
            document.guideline(instructions)
        previous_group = group
        if len(repeats) > 1:
            number = next(i for i, c in enumerate(repeats, 1) if c is chapter)
            document.heading(2, repeated_chapter_title(chapter, number, len(repeats)))
            document.indent = 1
        add_elements(document, chapter['elements'])
        document.indent = 0
        if chapter.get('outcome_indicators'):
            add_outcome_indicators(document, chapter['outcome_indicators'])
        if chapter['name'] == 'chapter7' and results:
            add_results(document, results)
            results = []
    if results:
        add_results(document, results)
    return document


def find_missing_answers(data: dict) -> list[dict]:
    """Return every filled-in field that does not make it into the output.

    Each answer is traced by its position in the XML, so a value such as "9"
    is not taken for present because some other field contains a 9. For text
    fields the wording itself is compared as well.
    """
    def words(text):
        return re.sub(r'[\W_]+', '', text)

    printed = build_document(data).printed
    missing = []
    for answer in data.get('answers', []):
        text = words(printed.get(answer['source'], ''))
        expected = ''
        if answer['is_text']:
            expected = re.sub(TAG, ' ', answer['value'], flags=re.IGNORECASE)
            expected = words(ILLEGAL_CHARACTERS.sub('', html.unescape(expected)))
            if not expected:
                continue  # markup or punctuation only
        if not text or expected not in text:
            missing.append(answer)
    return missing


# ---------------------------------------------------------------------------
# Writing Markdown and Word
# ---------------------------------------------------------------------------

# metadata key, name in the YAML frontmatter, name in the Word table
METADATA_FIELDS = [
    ('edoc_ref', 'reference_number', 'Reference Number'),
    ('agreement_num', 'agreement_number', 'Agreement Number'),
    ('doctyp', 'document_type', 'Document Type'),
    ('action_type', 'action_type', 'Action Type'),
    ('partner_type', 'partner_type', 'Partner Type'),
    ('project_cr_dt', 'creation_date', 'Creation Date'),
    ('project_submit_dt', 'submission_date', 'Submission Date'),
    ('xml_version', 'xml_version', None),
    ('export_date', 'export_date', 'Export Date'),
    ('fpa', 'fpa_version', None),
    ('id', 'project_id', None),
]


def yaml_value(value: str) -> str:
    """Quote a value unless YAML would read it back unchanged."""
    value = str(value)
    is_number = re.fullmatch(r'0|[1-9]\d*(\.\d+)?', value)
    is_word = re.fullmatch(r'[A-Za-z][\w /()-]*(?<! )', value)
    is_keyword = value.lower() in ('y', 'n', 'yes', 'no', 'true', 'false', 'on', 'off', 'null')
    if is_number or (is_word and not is_keyword):
        return value
    return json.dumps(value, ensure_ascii=False)


def generate_yaml_frontmatter(metadata: dict) -> str:
    lines = [
        f'{name}: {yaml_value(metadata[key])}'
        for key, name, _ in METADATA_FIELDS if metadata.get(key)
    ]
    return '\n'.join(['---', *lines, '---'])


def markdown_text(runs: list[Run], line_break: str = '  \n') -> str:
    parts = []
    for run in runs:
        marker = '**' * run.bold + '*' * run.italic
        lines = []
        for line in run.text.split('\n'):
            line = re.sub(r'([*`]|<(?=[A-Za-z/!])|(?<!\w)_|_(?!\w))', r'\\\1', line)
            text = line.strip()
            if marker and text:
                # Markers only work directly next to the text they format.
                start = line[:len(line) - len(line.lstrip())]
                end = line[len(line.rstrip()):]
                line = f'{start}{marker}{text}{marker[::-1]}{end}'
            lines.append(line)
        parts.append(line_break.join(lines))
    return ''.join(parts).strip()


def generate_markdown(data: dict, include_guidelines: bool = True) -> str:
    """Generate Markdown from parsed ESF data."""
    output = generate_yaml_frontmatter(data['metadata'])
    previous = None
    for block in build_document(data, include_guidelines).blocks:
        separator = '\n\n'
        if isinstance(block, Heading):
            text = f"{'#' * min(block.level + 1, 6)} {markdown_text([Run(block.text)])}"
        elif isinstance(block, Table):
            rows = [
                '| ' + ' | '.join(
                    markdown_text(cell, '<br>').replace('|', '\\|') for cell in row
                ) + ' |'
                for row in block.rows
            ]
            rows.insert(1, '|' + ' --- |' * len(block.rows[0]))
            text = '\n'.join(rows)
        elif isinstance(block, ListItem):
            marker = f'{block.number}.' if block.ordered else '-'
            indent = '    ' * (block.depth - 1)
            text = markdown_text(block.runs).replace('\n', f'\n{indent}    ')
            text = f'{indent}{marker} {text}'
            if isinstance(previous, ListItem):
                separator = '\n'
        else:
            text = re.sub(r'^(#+ )', r'\\\1', markdown_text(block.runs), flags=re.MULTILINE)
        output += separator + text
        previous = block
    return output + '\n'


class WordWriter:
    """Write blocks to a python-docx document."""

    def __init__(self):
        self.doc = Document()
        self.numbering = {}  # list depth -> numbering of the current list

    def add_runs(self, paragraph, runs: list[Run], bold: bool = False):
        for run in runs:
            added = paragraph.add_run(run.text)
            added.bold = (run.bold or bold) or None
            added.italic = run.italic or None
            added.underline = run.underline or None

    def add_list_item(self, item: ListItem):
        depth = min(item.depth, 3)
        style = 'List Number' if item.ordered else 'List Bullet'
        paragraph = self.doc.add_paragraph(style=f'{style} {depth}' if depth > 1 else style)
        if item.ordered:
            if item.number == 1 or depth not in self.numbering:
                self.numbering[depth] = self.restart_numbering(paragraph.style)
            properties = paragraph._p.get_or_add_pPr().get_or_add_numPr()
            properties.get_or_add_ilvl().val = 0
            properties.get_or_add_numId().val = self.numbering[depth]
        self.add_runs(paragraph, item.runs)

    def restart_numbering(self, style) -> int:
        """Give a list its own numbering; otherwise Word continues the last one."""
        numbering = self.doc.part.numbering_part.element
        current = numbering.num_having_numId(style.element.pPr.numPr.numId.val)
        num = numbering.add_num(current.abstractNumId.val)
        num.add_lvlOverride(ilvl=0).add_startOverride(1)
        return num.numId

    def add_table(self, rows: list[list[list[Run]]], header: bool = True):
        table = self.doc.add_table(rows=len(rows), cols=len(rows[0]))
        table.style = 'Table Grid'
        for index, (table_row, row) in enumerate(zip(table.rows, rows)):
            for cell, runs in zip(table_row.cells, row):
                self.add_runs(cell.paragraphs[0], runs, bold=header and index == 0)
        self.doc.add_paragraph()

    def add(self, block):
        if isinstance(block, Heading):
            self.doc.add_heading(block.text, block.level)
        elif isinstance(block, Table):
            self.add_table(block.rows)
        elif isinstance(block, ListItem):
            self.add_list_item(block)
        else:
            self.add_runs(self.doc.add_paragraph(), block.runs)


def generate_docx(
    data: dict,
    output_path: Path | None = None,
    include_guidelines: bool = True,
) -> bytes | None:
    """Generate a Word document from parsed ESF data.

    Args:
        data: Parsed ESF data dictionary
        output_path: Path to save the document. If None, returns bytes instead.
        include_guidelines: Whether to print the form's own tips.

    Returns:
        None if output_path is provided, otherwise the document as bytes.
    """
    writer = WordWriter()
    title, *blocks = build_document(data, include_guidelines).blocks
    writer.add(title)
    metadata = [
        [[Run(label)], [Run(ILLEGAL_CHARACTERS.sub('', str(data['metadata'][key])))]]
        for key, _, label in METADATA_FIELDS
        if label and data['metadata'].get(key)
    ]
    if metadata:
        writer.add_table(metadata, header=False)
    for block in blocks:
        writer.add(block)

    if output_path:
        writer.doc.save(str(output_path))
        return None
    buffer = BytesIO()
    writer.doc.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------

OUTPUT_SUFFIXES = {'.docx': 'docx', '.md': 'md', '.markdown': 'md'}


def choose_output(
    input_path: Path, output: Path | None, output_format: str | None
) -> tuple[Path, str]:
    """Work out the output path and format, refusing contradictory requests."""
    if output is None:
        output_format = output_format or 'docx'
        output = input_path.with_suffix(f'.{output_format}')
    else:
        implied = OUTPUT_SUFFIXES.get(output.suffix.lower())
        if implied and output_format and implied != output_format:
            raise ESFError(f"'{output.name}' does not match the format '{output_format}'")
        output_format = output_format or implied or 'docx'
        if not implied:
            output = output.with_name(f'{output.name}.{output_format}')
    if output.exists() and output.samefile(input_path):
        raise ESFError('the output file would overwrite the input file')
    return output, output_format


def main():
    parser = argparse.ArgumentParser(
        description='Convert ESF (ECHO Single Form) XML to Markdown or DOCX',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
Examples:
    esf-convert form.xml                    # Output as Word document (default)
    esf-convert form.xml -f md              # Output as Markdown
    esf-convert form.xml -o output.md       # Auto-detects format from extension
    esf-convert form.xml -f md -o report    # Explicit format with custom name
    esf-convert form.xml --no-guidelines    # Leave out the form's own tips
        '''
    )
    parser.add_argument('input', type=Path, help='Input ESF XML file')
    parser.add_argument('-o', '--output', type=Path, help='Output file path')
    parser.add_argument('-f', '--format', choices=['md', 'docx'],
                        help='Output format (default: docx, or inferred from output extension)')
    parser.add_argument('--no-guidelines', action='store_true',
                        help="Leave out the form's own tips and instructions")
    args = parser.parse_args()

    if not args.input.is_file():
        print(f"Error: Input file '{args.input}' not found.", file=sys.stderr)
        sys.exit(1)

    try:
        output_path, output_format = choose_output(args.input, args.output, args.format)
        print(f'Parsing ESF XML: {args.input}')
        data = parse_esf_xml(args.input)
        if output_format == 'docx':
            generate_docx(data, output_path, not args.no_guidelines)
            print(f'Word document generated: {output_path}')
        else:
            markdown = generate_markdown(data, not args.no_guidelines)
            output_path.write_text(markdown, encoding='utf-8')
            print(f'Markdown file generated: {output_path}')
    except (ESFError, OSError) as error:
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)

    chapters = data['chapters']
    results = data['results']
    missing = find_missing_answers(data)
    print('\nSummary:')
    print(f'  - Chapters: {len(chapters)}')
    print(f"  - Content elements: {sum(len(c['elements']) for c in chapters)}")
    print(f"  - Outcome indicators (7.2): {sum(len(c['outcome_indicators']) for c in chapters)}")
    print(f'  - Results (7.3): {len(results)}')
    print(f"  - Result indicators: {sum(len(r['indicators']) for r in results)}")
    print(f"  - Activities: {sum(len(r['activities']) for r in results)}")
    print(f"  - Filled-in fields exported: {len(data['answers']) - len(missing)}"
          f" of {len(data['answers'])}")

    for warning in data['warnings']:
        print(f'Warning: {warning}', file=sys.stderr)
    if missing:
        print('Warning: these filled-in fields are missing or incomplete in the output:',
              file=sys.stderr)
        for answer in missing:
            print(f"  - {answer['chapter']}: {answer['label'] or answer['ref']}"
                  f" ({answer['ref']})", file=sys.stderr)


if __name__ == '__main__':
    main()
