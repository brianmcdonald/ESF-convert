from contextlib import redirect_stderr, redirect_stdout
from copy import deepcopy
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
import re
import unittest
from unittest.mock import patch

from docx import Document
from lxml import etree

from esf_convert.cli import (
    ESFError,
    ListItem,
    Paragraph,
    Run,
    Table,
    extract_section_number,
    find_missing_answers,
    format_number,
    generate_docx,
    generate_markdown,
    generate_yaml_frontmatter,
    main,
    markdown_text,
    parse_esf_xml,
    parse_result_chapter,
    parse_rich_text,
    plain_text,
)

# A complete form in the layout ECHO exports, with every field filled in.
# All answers, people, organisations and references in it are invented.
FULL_FORM = Path(__file__).parent / "data" / "full_form.xml"


def form(fields="", labels="", refs="", dictionaries="", group=""):
    """Build a one-chapter form."""
    return f"""
    <project>
      <labels><label ref="c">1. Chapter</label>{labels}</labels>
      <dictionnaries>{dictionaries}</dictionnaries>
      <refs>{refs}</refs>
      <chapters><chapter label="c" name="chapter1" group="{group}">{fields}</chapter></chapters>
    </project>
    """.encode()


def docx_text(content):
    document = Document(BytesIO(content))
    lines = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        lines += [cell.text for row in table.rows for cell in row.cells]
    return "\n".join(lines)


class EsfConversionTests(unittest.TestCase):
    def test_empty_and_nested_numbered_sections_are_preserved(self):
        xml = b"""
        <project>
          <labels>
            <label ref="chapter1-label">1. General Information</label>
            <label ref="nsfr-label">1.4.2 [FIN] Executive summary of the action's achievements</label>
            <label ref="nsfr-guideline">Update the summary with the achievements of the Action.</label>
            <label ref="nested-label">2.4.3 [FIN] Total amount (for this sector)</label>
            <label ref="select-label">5.3.3 [FIN] If yes, please select up to 4 relevant groups</label>
            <label ref="template-label">2.4.99 [FIN] Template-only section</label>
          </labels>
          <refs>
            <ref ref="NSFr"><data label="nsfr-label" guideline="nsfr-guideline"/></ref>
            <ref ref="NestedFr"><data label="nested-label"/></ref>
            <ref ref="SelectFr"><data label="select-label"/></ref>
            <ref ref="TemplateFr"><data label="template-label"/></ref>
          </refs>
          <edoc>
            <chapters>
              <chapter label="chapter1-label" name="chapter1">
                <element ref="NSFr"><![CDATA[]]></element>
                <element ref="SelectFr"><![CDATA[]]></element>
                <element ref="Repeater">
                  <data>
                    <tpl uid="{{Repeater_0}}">
                      <grp><element ref="TemplateFr" uid="{{Repeater_1}}"/></grp>
                    </tpl>
                    <row uid="row-1">
                      <grp><element ref="NestedFr">588500.00</element></grp>
                    </row>
                  </data>
                </element>
              </chapter>
            </chapters>
          </edoc>
        </project>
        """

        data = parse_esf_xml(xml)
        elements = data["chapters"][0]["elements"]

        self.assertEqual(
            [element["ref"] for element in elements],
            ["NSFr", "SelectFr", "NestedFr"],
        )
        self.assertEqual(elements[0]["content"], "")
        self.assertEqual(elements[2]["content"], "588500.00")

        markdown = generate_markdown(data)
        self.assertIn(
            "1.4.2. [FIN] Executive summary of the action's achievements",
            markdown,
        )
        self.assertIn("2.4.3. [FIN] Total amount (for this sector)", markdown)
        self.assertIn("5.3.3. [FIN] If yes, please select", markdown)
        self.assertNotIn("Template-only section", markdown)

        document = Document(BytesIO(generate_docx(data)))
        text = "\n".join(paragraph.text for paragraph in document.paragraphs)
        self.assertIn(
            "1.4.2. [FIN] Executive summary of the action's achievements",
            text,
        )

    def test_final_result_fields_are_parsed_and_rendered(self):
        chapter = etree.fromstring(
            b"""
            <chapter group="RESULT" name="chapter73">
              <element ref="RT">Result A</element>
              <element ref="RESULT_TAB">
                <data>
                  <row uid="result-row"><grp>
                    <element ref="RAm">100</element>
                    <element ref="RAmFr">90</element>
                    <element ref="RI"><data>
                      <row uid="indicator-row"><grp>
                        <element ref="RISD">Indicator A</element>
                        <element ref="RIS">Initial source</element>
                        <element ref="RISFr">Final source</element>
                        <element ref="RIB">0</element>
                        <element ref="RIT">10</element>
                        <element ref="RITIr">5</element>
                        <element ref="RITFr">9</element>
                        <element ref="RIPC">Indicator comments</element>
                      </grp></row>
                    </data></element>
                    <element ref="RA"><data>
                      <row uid="activity-row"><grp>
                        <element ref="RASD">Activity A</element>
                        <element ref="RALD">Activity plan</element>
                        <element ref="RAFr">Activity delivered</element>
                      </grp></row>
                    </data></element>
                  </grp></row>
                </data>
              </element>
              <element ref="RICo">Indicator overview</element>
              <element ref="RIIr">Interim indicator update</element>
              <element ref="RIFr">Final indicator report</element>
              <element ref="RIr">Interim activity update</element>
              <element ref="RFr">Final result conclusions</element>
            </chapter>
            """
        )

        result = parse_result_chapter(chapter)
        self.assertEqual(result["final_amount"], "90")
        self.assertEqual(result["indicators"][0]["source_final"], "Final source")
        self.assertEqual(result["indicators"][0]["achieved"], "9")
        self.assertEqual(result["activities"][0]["final_report"], "Activity delivered")
        self.assertEqual(result["indicators_final_report"], "Final indicator report")
        self.assertEqual(result["final_report"], "Final result conclusions")

        data = {
            "metadata": {},
            "chapters": [
                {
                    "name": "chapter7",
                    "title": "7. Logic of the Intervention",
                    "elements": [],
                    "outcome_indicators": [
                        {
                            "definition": "Outcome indicator A",
                            "achieved": "8",
                            "final_report": "Outcome delivered",
                        }
                    ],
                }
            ],
            "results": [result],
        }

        markdown = generate_markdown(data)
        for expected in (
            "**Achieved Value:** 8",
            "Outcome delivered",
            "**[FIN] Final Total Amount:** 90",
            "Final source",
            "- **Achieved Value:** 9",
            "Final indicator report",
            "Activity delivered",
            "Final result conclusions",
        ):
            self.assertIn(expected, markdown)
        self.assertNotIn("7.4. Final Report on Results", markdown)

        document = Document(BytesIO(generate_docx(data)))
        text = "\n".join(paragraph.text for paragraph in document.paragraphs)
        for expected in (
            "Achieved Value: 8",
            "Outcome delivered",
            "[FIN] Final Total Amount: 90",
            "Final source",
            "Achieved Value: 9",
            "Final indicator report",
            "Activity delivered",
            "Final result conclusions",
        ):
            self.assertIn(expected, text)


class FullFormTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = parse_esf_xml(FULL_FORM)
        cls.markdown = generate_markdown(cls.data)
        cls.word = docx_text(generate_docx(cls.data))

    def test_every_answer_is_exported(self):
        self.assertGreater(len(self.data["answers"]), 300)
        self.assertEqual(find_missing_answers(self.data), [])
        self.assertEqual(self.data["warnings"], [])

    def test_every_invented_text_is_in_both_formats(self):
        # Read straight from the XML, without relying on the converter.
        invented = r"(?:Invented (?:line|text)|point|Container line) \d+[ab]?"
        source = FULL_FORM.read_text(encoding="utf-8")
        template = re.search(r"<tpl.*?</tpl>", source, re.DOTALL).group()
        unused = set(re.findall(invented, template))
        expected = set(re.findall(invented, source)) - unused
        self.assertEqual(len(unused), 4)
        self.assertGreater(len(expected), 200)
        for output in (self.markdown, self.word):
            self.assertEqual(set(re.findall(invented, output)), expected)

    def test_every_number_is_in_both_formats(self):
        root = etree.parse(str(FULL_FORM)).getroot()
        numbers = {
            ref.get("ref") for ref in root.iter("ref")
            if ref.find("data").get("type") == "INPUT-AUTONUMERIC"
        }
        values = [
            f"{float(elem.text):,.2f}".removesuffix(".00")
            for elem in root.iter("element") if elem.get("ref") in numbers and elem.text
        ]
        self.assertGreater(len(values), 100)
        for value in values:
            self.assertIn(value, self.markdown)
            self.assertIn(value, self.word)

    def test_cost_table_has_headers_and_units(self):
        costs = self.markdown.split("### 13.1.")[1].split("### 13.2.")[0]
        self.assertIn("| Initial budget | Revised budget |", costs)
        self.assertRegex(costs, r"\| Total direct eligible costs \| €[\d,.]+ \| €")
        self.assertRegex(costs, r"\| % of indirect costs \(max 7%\) \| [\d,.]+% \|")

    def test_contact_table_uses_the_form_columns(self):
        contacts = self.markdown.split("### 15.2.")[1].split("## 16.")[0]
        self.assertIn("| Name | Office location | Phone | E-mail |", contacts)
        self.assertEqual(contacts.count("| Invented line"), 8)

    def test_repeated_items_are_told_apart(self):
        self.assertIn("#### Sectors (1 of 2)", self.markdown)
        self.assertIn("#### Sectors (2 of 2)", self.markdown)
        self.assertIn("Partners / Implementing partners (2 of 2)", self.markdown)

    def test_age_groups_are_rows_and_not_headings(self):
        self.assertIn("| 0 - 59 months |", self.markdown)
        self.assertNotRegex(self.markdown, r"(?m)^#+ \d+\. -")

    def test_headings_contain_no_markup(self):
        headings = re.findall(r"(?m)^#+ .*$", self.markdown)
        self.assertGreater(len(headings), 100)
        for heading in headings:
            self.assertNotRegex(heading, r"</?\w+|&\w+;|\*\*")

    def test_word_has_real_formatting(self):
        document = Document(BytesIO(generate_docx(self.data)))
        self.assertNotIn("**", self.word)
        bold = [r.text for p in document.paragraphs for r in p.runs if r.bold]
        self.assertIn("pregnant women", bold)
        lists = {
            p.text: p for p in document.paragraphs if p.style.name.startswith("List Number")
        }
        first, second, restarted = (
            lists[text]._p.pPr.numPr.numId.val
            for text in ("First priority", "Second priority", "Restarted one")
        )
        self.assertEqual(first, second)
        self.assertNotEqual(first, restarted)

    def test_guidelines_are_optional(self):
        tip = "Indicate the eligibility date"
        self.assertIn(tip, self.markdown)
        self.assertIn(tip, self.word)
        markdown = generate_markdown(self.data, include_guidelines=False)
        word = docx_text(generate_docx(self.data, include_guidelines=False))
        for output in (markdown, word):
            self.assertNotIn(tip, output)
            self.assertNotIn("The numeric data introduced in this chapter", output)
            self.assertIn("Start date", output)
        self.assertLess(len(markdown), len(self.markdown))


class MultipleCountryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        root = etree.parse(str(FULL_FORM)).getroot()
        area = next(c for c in root.iter("chapter") if c.get("group") == "AREA")
        for _ in range(5):
            area.addnext(deepcopy(area))
        codes = [
            option.findtext("val")
            for dictionary in root.iter("dic") if dictionary.get("ref") == "2061"
            for option in dictionary.findall("data")
        ]
        countries = [e for e in root.iter("element") if e.get("ref") == "AreaGeo_CTR"]
        for element, code in zip(countries, codes):
            element.text = code
        cls.data = parse_esf_xml(etree.tostring(root))

    def test_chapter_is_printed_once_with_the_countries_below_it(self):
        document = Document(BytesIO(generate_docx(self.data)))
        headings = [
            (int(p.style.name[-1]), p.text)
            for p in document.paragraphs if p.style.name.startswith("Heading")
        ]
        self.assertEqual(
            [text for level, text in headings if level == 1 and text.startswith("2.")],
            ["2. Project Data Overview by Country"],
        )
        countries = [text for level, text in headings if text.startswith("Country ")]
        self.assertEqual(len(set(countries)), 6)
        self.assertRegex(countries[1], r"^Country 2 of 6: \w+")
        levels = {
            prefix: [level for level, text in headings if text.startswith(prefix)]
            for prefix in ("Country ", "2.1. ", "2.1.1. ", "3.1. ")
        }
        self.assertEqual(levels["Country "], [2] * 6)
        self.assertEqual(levels["2.1. "], [3] * 6)
        self.assertEqual(levels["2.1.1. "], [4] * 6)
        self.assertEqual(levels["3.1. "], [2])

    def test_markdown_has_the_same_structure(self):
        markdown = generate_markdown(self.data)
        self.assertEqual(len(re.findall(r"(?m)^## 2\. ", markdown)), 1)
        self.assertEqual(len(re.findall(r"(?m)^### Country \d of 6: ", markdown)), 6)
        self.assertEqual(len(re.findall(r"(?m)^#### 2\.1\. ", markdown)), 6)

    def test_nothing_is_lost(self):
        self.assertEqual(find_missing_answers(self.data), [])

    def test_a_single_country_has_no_extra_level(self):
        markdown = generate_markdown(parse_esf_xml(FULL_FORM))
        self.assertNotIn("Country 1 of 1", markdown)
        self.assertIn("\n### 2.1. ", markdown)


class RichTextTests(unittest.TestCase):
    def test_less_than_signs_survive(self):
        for source, expected in (
            ("<p>Children &lt;5 years, adults &gt;18, and PLW</p>",
             "Children <5 years, adults >18, and PLW"),
            ("Costs < 500 EUR and > 20 staff", "Costs < 500 EUR and > 20 staff"),
            ("Age <5 and women >49", "Age <5 and women >49"),
            ("<b>MUAC</b> <115mm<br/>x", "MUAC <115mm\nx"),
            ("a <= b", "a <= b"),
        ):
            self.assertEqual(plain_text(source), expected)

    def test_accents_survive(self):
        self.assertEqual(plain_text("<p>Ângela in&nbsp;Âncora</p>"), "Ângela in Âncora")

    def test_paragraphs_and_styles(self):
        self.assertEqual(
            parse_rich_text("<p>One <strong>two </strong><em>three</em></p><p></p><p>Four</p>"),
            [
                Paragraph([Run("One "), Run("two ", bold=True), Run("three", italic=True)]),
                Paragraph([Run("Four")]),
            ],
        )
        self.assertEqual(
            markdown_text([Run("One "), Run("two ", bold=True), Run("3 * 4")]),
            "One **two** 3 \\* 4",
        )

    def test_lists(self):
        self.assertEqual(
            parse_rich_text("<ol><li>a</li><li><p>b</p><ul><li>c</li></ul></li></ol><p>d</p>"),
            [
                ListItem([Run("a")], ordered=True, number=1),
                ListItem([Run("b")], ordered=True, number=2),
                ListItem([Run("c")], depth=2),
                Paragraph([Run("d")]),
            ],
        )

    def test_table(self):
        self.assertEqual(
            parse_rich_text("<table><tr><td>A</td><td>B</td></tr><tr><td>C</td></tr></table>"),
            [Table([[[Run("A")], [Run("B")]], [[Run("C")], []]])],
        )

    def test_control_characters_do_not_break_word(self):
        data = parse_esf_xml(form("<element ref='x'>text</element>"))
        data["chapters"][0]["elements"][0]["content"] = "a\x01b"
        self.assertIn("ab", docx_text(generate_docx(data)))


class FormattingTests(unittest.TestCase):
    def test_numbers(self):
        for value, expected in {
            "588500.00": "588,500", "1,234.56": "1,234.56", "1.234,56": "1,234.56",
            "1,234,567.89": "1,234,567.89", "1.234.567": "1,234,567", "1,234": "1,234",
            "12,5": "12.50", "-1.00": "-1", "0": "0", ".": "", "": "",
            "inf": "inf", "nan": "nan", "n/a": "n/a",
        }.items():
            self.assertEqual(format_number(value), expected, value)

    def test_section_numbers(self):
        for label, expected in {
            "7.3 Results": ("7.3", "Results"),
            "10. Implementation": ("10", "Implementation"),
            "1.4.2 [FIN] Summary": ("1.4.2", "[FIN] Summary"),
            "0 - 59 months": ("", "0 - 59 months"),
            "50 years and more": ("", "50 years and more"),
        }.items():
            self.assertEqual(extract_section_number(label), expected)

    def test_frontmatter_values_are_quoted_when_needed(self):
        frontmatter = generate_yaml_frontmatter({
            "edoc_ref": 'A "quoted": value', "agreement_num": "00123",
            "doctyp": "MR", "partner_type": "yes",
        })
        self.assertIn(r'reference_number: "A \"quoted\": value"', frontmatter)
        self.assertIn('agreement_number: "00123"', frontmatter)
        self.assertIn("document_type: MR", frontmatter)
        self.assertIn('partner_type: "yes"', frontmatter)


class ParsingTests(unittest.TestCase):
    DICTIONARY = """
        <dic ref="d"><data><txt>Please select</txt><val>-1</val></data>
        <data><txt>Afghanistan</txt><val>AFG;1</val></data>
        <data><txt>Do not know yet</txt><val>2</val></data></dic>"""
    CHOICE = '<ref ref="x"><data type="DROPDOWN" label="l" dic="d"/></ref>'
    LABEL = '<label ref="l">1.1 Question</label>'

    def choice(self, value):
        return parse_esf_xml(form(
            f"<element ref='x'>{value}</element>", self.LABEL, self.CHOICE, self.DICTIONARY
        ))

    def test_choices_use_the_dictionary_of_the_form(self):
        for value, expected in {
            "2": "Do not know yet", "AFG;1": "Afghanistan", "-1": "",
            "AFG;1;2": "Afghanistan; Do not know yet",
            "2,AFG;1": "Do not know yet; Afghanistan",
        }.items():
            data = self.choice(value)
            self.assertEqual(data["chapters"][0]["elements"][0]["content"], expected)
            self.assertEqual(data["warnings"], [])

    def test_unknown_codes_are_reported(self):
        data = self.choice("99")
        self.assertIn("99", generate_markdown(data))
        self.assertEqual(len(data["warnings"]), 1)

    def test_missing_answers_are_reported(self):
        data = parse_esf_xml(form("<element ref='x'>One two three</element>", self.LABEL))
        self.assertEqual(find_missing_answers(data), [])
        data["chapters"][0]["elements"][0]["content"] = "One three"
        self.assertEqual([a["ref"] for a in find_missing_answers(data)], ["x"])
        data["chapters"][0]["elements"].clear()
        self.assertEqual([a["ref"] for a in find_missing_answers(data)], ["x"])

    def test_answers_with_awkward_labels_are_kept(self):
        data = parse_esf_xml(form(
            "<element ref='x'>Radio</element>",
            '<label ref="l">If other, please specify</label>',
            '<ref ref="x"><data type="RTE" label="l"/></ref>',
        ))
        self.assertIn("Radio", generate_markdown(data))

    def test_results_and_indicators_without_a_title_are_kept(self):
        data = parse_esf_xml(form(
            """<element ref="RESULT_TAB"><data><row uid="1"><grp>
              <element ref="RI"><data><row uid="2"><grp>
                <element ref="RIKR">2</element><element ref="RISD"/><element ref="RIT">7</element>
              </grp></row></data></element>
            </grp></row></data></element>""",
            refs='<ref ref="RIKR"><data type="DROPDOWN" dic="d"/></ref>',
            dictionaries=self.DICTIONARY,
            group="RESULT",
        ))
        markdown = generate_markdown(data)
        self.assertIn("**Indicator 1:** Do not know yet", markdown)
        self.assertIn("**Target:** 7", markdown)
        self.assertEqual(find_missing_answers(data), [])

    def test_declared_encoding_is_respected(self):
        text = form("<element ref='x'>Génève</element>").decode().strip()
        for encoding in ("iso-8859-1", "utf-16"):
            xml = f'<?xml version="1.0" encoding="{encoding}"?>{text}'.encode(encoding)
            self.assertIn("Génève", generate_markdown(parse_esf_xml(xml)))

    def test_invalid_input_is_refused(self):
        for content in (b"", b"not xml", b"<html><body>hi</body></html>"):
            with self.assertRaises(ESFError):
                parse_esf_xml(content)

    def test_damaged_input_gives_a_warning(self):
        data = parse_esf_xml(form("<element ref='x'>text</element>").split(b"</chapter>")[0])
        self.assertIn("damaged", data["warnings"][0])


class CommandLineTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)
        self.input = self.directory / "form.xml"
        self.input.write_bytes(FULL_FORM.read_bytes())

    def run_cli(self, *arguments):
        """Run the command and return its exit code and error output."""
        errors = StringIO()
        argv = ["esf-convert", *map(str, arguments)]
        with patch("sys.argv", argv), redirect_stdout(StringIO()), redirect_stderr(errors):
            try:
                main()
            except SystemExit as error:
                return error.code, errors.getvalue()
        return 0, errors.getvalue()

    def test_output_names(self):
        for arguments, expected in (
            ([], "form.docx"),
            (["-f", "md"], "form.md"),
            (["-o", self.directory / "a.md"], "a.md"),
            (["-o", self.directory / "b.txt"], "b.txt.docx"),
            (["-f", "md", "-o", self.directory / "report.v2"], "report.v2.md"),
        ):
            self.assertEqual(self.run_cli(self.input, *arguments), (0, ""))
            output = self.directory / expected
            self.assertTrue(output.exists(), expected)
            self.assertEqual(output.read_bytes()[:2] == b"PK", expected.endswith(".docx"))

    def test_input_is_never_overwritten(self):
        original = self.input.read_bytes()
        link = self.directory / "link.md"
        link.symlink_to(self.input)
        code, errors = self.run_cli(self.input, "-o", link)
        self.assertEqual(code, 1)
        self.assertIn("overwrite", errors)
        self.assertEqual(self.input.read_bytes(), original)

    def test_contradictory_format_is_refused(self):
        code, _ = self.run_cli(self.input, "-f", "md", "-o", self.directory / "a.docx")
        self.assertEqual(code, 1)
        self.assertFalse((self.directory / "a.docx").exists())

    def test_invalid_file_gives_a_short_message_and_no_output(self):
        for content in ("not xml", "<html/>"):
            self.input.write_text(content)
            code, errors = self.run_cli(self.input)
            self.assertEqual(code, 1)
            self.assertEqual(len(errors.strip().splitlines()), 1)
            self.assertFalse((self.directory / "form.docx").exists())

    def test_no_guidelines(self):
        self.run_cli(self.input, "-f", "md", "--no-guidelines")
        self.assertNotIn(
            "Indicate the eligibility date", (self.directory / "form.md").read_text("utf-8")
        )


if __name__ == "__main__":
    unittest.main()
