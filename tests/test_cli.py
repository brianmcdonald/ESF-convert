from io import BytesIO
import unittest

from docx import Document
from lxml import etree

from esf_convert.cli import (
    generate_docx,
    generate_markdown,
    parse_esf_xml,
    parse_result_chapter,
)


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


if __name__ == "__main__":
    unittest.main()
