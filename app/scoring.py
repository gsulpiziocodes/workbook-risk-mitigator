"""Risk scoring logic for the Workbook Risk Mitigator."""

from .models import Finding


# Point deductions by severity
SEVERITY_DEDUCTIONS = {
    "High": 8,
    "Medium": 4,
    "Low": 2,
}

# Risk level thresholds
def get_risk_level(score: int) -> str:
    """Convert numeric score to risk level."""
    if score >= 85:
        return "Low"
    elif score >= 70:
        return "Medium"
    elif score >= 50:
        return "High"
    else:
        return "Critical"


def calculate_overall_score(findings: list[Finding]) -> int:
    """Calculate overall score starting from 100, subtracting for findings."""
    score = 100
    for finding in findings:
        score -= SEVERITY_DEDUCTIONS.get(finding.severity, 0)
    return max(0, score)


def calculate_category_scores(findings: list[Finding]) -> dict[str, int]:
    """Calculate per-category scores."""
    # All categories start at 100
    categories = {
        "Data Integrity Risk": 100,
        "Formula Risk": 100,
        "Lookup Risk": 100,
        "Inventory Risk": 100,
        "Supplier Risk": 100,
        "Planning Risk": 100,
        "Financial Risk": 100,
        "Process Control Risk": 100,
    }
    
    # Map finding categories to our risk categories
    category_mapping = {
        "Data Integrity Risk": ["Data Integrity Risk", "Hidden Data"],
        "Formula Risk": ["Formula Risk", "Formula Error"],
        "Lookup Risk": ["Lookup Risk"],
        "Inventory Risk": ["Inventory Risk"],
        "Supplier Risk": ["Supplier Risk"],
        "Planning Risk": ["Planning Risk"],
        "Financial Risk": ["Financial Risk"],
        "Process Control Risk": ["Process Control Risk", "Structural Risk"],
    }
    
    # Reverse mapping for quick lookup
    finding_to_category = {}
    for main_cat, sub_cats in category_mapping.items():
        for sub in sub_cats:
            finding_to_category[sub] = main_cat
    
    # Deduct points per category
    for finding in findings:
        main_category = finding_to_category.get(finding.category, finding.category)
        if main_category in categories:
            deduction = SEVERITY_DEDUCTIONS.get(finding.severity, 0)
            categories[main_category] = max(0, categories[main_category] - deduction)
    
    return categories
