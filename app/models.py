"""Pydantic models for the Workbook Risk Mitigator API."""

from typing import Literal
from pydantic import BaseModel


class Finding(BaseModel):
    """A single risk finding from the workbook scan."""
    severity: Literal["High", "Medium", "Low"]
    category: str
    issue: str
    sheet_location: str
    business_risk: str
    recommended_fix: str


class RiskReport(BaseModel):
    """The complete risk report returned by the /scan endpoint."""
    overall_score: int
    risk_level: Literal["Low", "Medium", "High", "Critical"]
    category_scores: dict[str, int]
    findings: list[Finding]
