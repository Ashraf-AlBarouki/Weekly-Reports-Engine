from __future__ import annotations

from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any

RETAILERS = [
    "SDG", "Virgin", "Amazon", "Xcity", "GS", "Emax", "Ecity", "Eros",
    "NS", "Noon", "Jumbo", "NMC", "AAB"
]
REPORT_TYPES = ["Sale", "Stock", "Combined"]

MASTER_RAW_COLUMNS = [
    "Year", "Week", "Week_Number", "Week_Start_Date", "Week_End_Date",
    "Retailer", "Report_Type", "Store_Code", "Store_Name", "City",
    "AMT_Code", "AMT_Description", "Category", "Sub_Cat_1", "Sub_Cat_2", "Sub_Cat_3", "Sub_Cat_4", "Sales_Qty", "Stock_Qty",
    "Source_Code", "Source_AMT_Alias", "Source_PartNumber", "EAN",
    "Source_Model", "Source_File", "Source_Sheet", "Source_Row_Number",
    "Final_Match_Type"
]

MAPPING_ISSUE_COLUMNS = [
    "Year", "Week", "Week_Number", "Week_Start_Date", "Week_End_Date",
    "Retailer", "Report_Type", "Store_Code", "Store_Name", "City",
    "Source_Code", "Source_AMT_Alias", "Source_PartNumber", "EAN",
    "Source_Model", "Source_File", "Source_Sheet", "Source_Row_Number",
    "Sales_Qty", "Stock_Qty", "Final_Match_Type"
]

@dataclass
class ManifestFile:
    file_name: str
    retailer: str = ""
    report_type: str = ""
    enabled: bool = True
    original_name: str = ""
    added_at: str = ""
    notes: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @staticmethod
    def from_dict(data: dict[str, Any]) -> "ManifestFile":
        return ManifestFile(
            file_name=str(data.get("file_name", "")),
            retailer=str(data.get("retailer", "")),
            report_type=str(data.get("report_type", "")),
            enabled=bool(data.get("enabled", True)),
            original_name=str(data.get("original_name", "")),
            added_at=str(data.get("added_at", "")),
            notes=str(data.get("notes", "")),
        )

@dataclass
class WeekManifest:
    week_id: str
    year: int
    week_number: int
    files: list[ManifestFile]

    def to_dict(self) -> dict[str, Any]:
        return {
            "week_id": self.week_id,
            "year": self.year,
            "week_number": self.week_number,
            "files": [f.to_dict() for f in self.files],
        }

    @staticmethod
    def from_dict(data: dict[str, Any]) -> "WeekManifest":
        return WeekManifest(
            week_id=str(data.get("week_id", "")),
            year=int(data.get("year", 0)),
            week_number=int(data.get("week_number", 0)),
            files=[ManifestFile.from_dict(x) for x in data.get("files", [])],
        )

@dataclass
class ProcessResult:
    week_id: str
    output_path: Path
    master_rows: int
    mapping_issue_rows: int
    parser_errors: list[str]
    warnings: list[str]
