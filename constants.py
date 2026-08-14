"""
constants.py — Shared constants for all extractor modules.
"""

CONFIDENCE_INSTRUCTION = """

=== CONFIDENCE SCORES ===
You MUST include a "confidence_scores" object in your JSON output.
Score EVERY field 0.0 (no evidence / guessed) to 1.0 (clearly visible / certain).

"confidence_scores": {
  "EmployeeCode": 0.90,
  "ClientEmployeeCode": 0.90,
  "EmployeeName": 0.95,
  "DOJ": 0.40,
  "DOS": 0.10,
  "SAVE": 1.0,
  "APPROVER": 0.85,
  "H": 0.95,
  "PayPeriod": 1.0,
  "ATTRIBUTE_1": 0.95,
  "ATTRIBUTE_2": 0.95,
  "...": "one entry per ATTRIBUTE_N present in the output"
}

Scoring guidance:
- 1.0 : value is explicitly printed/visible in the source
- 0.8–0.9 : clearly inferable from context with high certainty
- 0.5–0.7 : partially visible, inferred, or ambiguous
- 0.1–0.4 : guessed, defaulted, or not present in source
- 0.0 : no evidence at all (field left blank or unknown)"""
