"""
schema.py - Canonical output schema for all timesheet extractors.
Import OUTPUT_SCHEMA and use json.dumps(OUTPUT_SCHEMA) to embed in prompts.
"""

OUTPUT_SCHEMA = {
    "daily_payload": {
        "EmployeeCode": "",
        "ClientEmployeeCode": "",
        "EmployeeName": "",
        "DOJ": "",
        "DOS": "",
        "SAVE": "No",
        "APPROVER": "",
        "H": "0",
        "PayPeriod":""
        # ATTRIBUTE_1 through ATTRIBUTE_31 added dynamically per month.
        # Each key holds a status string: '8', 'WO', 'H', 'PL', 'CO', '4+PL', etc.
    },
}
