import importlib.util
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import pandas as pd


class PipelineTest(unittest.TestCase):
    def test_creates_complete_report_from_session_workbook(self):
        script = Path(__file__).with_name("Nupo Camp EPI report.py")
        spec = importlib.util.spec_from_file_location("nupo_epi_pipeline", script)
        pipeline = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(pipeline)

        with TemporaryDirectory() as directory:
            input_path = Path(directory) / "input.xlsx"
            output_path = Path(directory) / "output.xlsx"
            source = pd.DataFrame(
                [
                    ["001", "เด็กชาย", "Child", "Family", "2568-12-01", "BCG"],
                    ["002", "เด็กหญิง", "Child2", "Family2", "2568-08-01", "DTP-HB+Hib3"],
                ],
                columns=["HN", "คำนำหน้าชื่อ", "ชื่อ", "สกุล", "ว/ด/ป เกิด", "วัคซีนที่ได้รับ"],
            )
            with pd.ExcelWriter(input_path, engine="openpyxl") as writer:
                source.to_excel(writer, sheet_name="8.1.69", index=False, startrow=1)

            pipeline.combine_sheets(input_path, output_path)

            with pd.ExcelFile(output_path) as workbook:
                self.assertEqual(
                    workbook.sheet_names,
                    ["Combined", "Summary", "yearly_cummu_summary", "Indicator", "alod_cummu_indicator", "Unpivot"],
                )
                combined = pd.read_excel(workbook, sheet_name="Combined")
                self.assertEqual(combined["vaccine"].tolist(), ["BCG", "Penta3"])
                summary = pd.read_excel(workbook, sheet_name="Summary")
                self.assertEqual(summary.loc[0, "Organization"], "Nupo Camp")
                self.assertEqual(summary.loc[0, "BCG_U1"], 1)
                self.assertEqual(summary.loc[0, "Penta3_U1"], 1)
                self.assertEqual(len(pd.read_excel(workbook, sheet_name="Unpivot")), 2)


if __name__ == "__main__":
    unittest.main()
