import os
import re
import pandas as pd

# === CONFIG ===
BASE_PATH = r"C:\Users\MatijaPipan\OneDrive - IN516HT D.O.O\Projects\Gen-i\2026\Code base ocena"  # <-- CHANGE THIS
OUTPUT_FILE = r"C:\Users\MatijaPipan\OneDrive - IN516HT D.O.O\Projects\Gen-i\2026\Code base ocena\complexity_report.xlsx"

TARGET_FOLDERS = [
    "DW_App",
    "DW_reporting",
    "DW_Staging",
    "DW_Star1",
    "LOAD4DW"
]

# === KEYWORD DEFINITIONS ===
KEYWORDS = {
    "cursor": r"\bCURSOR\b",
    "while": r"\bWHILE\b",
    "try_catch": r"\bTRY\b|\bCATCH\b",
    "dynamic_sql": r"\bEXEC\b|\bsp_executesql\b",
    "temp_tables": r"#\w+",
    "merge": r"\bMERGE\b",
    "transactions": r"\bBEGIN TRAN\b|\bCOMMIT\b|\bROLLBACK\b",
    "error_handling": r"\bRAISERROR\b|\bTHROW\b",
    "mssql_specific": r"@@\w+|\bTOP\b|\bIDENTITY\b|\bNOLOCK\b",
}

OBJECT_TYPES = {
    "procedure": r"\bCREATE\s+PROCEDURE\b",
    "function": r"\bCREATE\s+FUNCTION\b",
    "view": r"\bCREATE\s+VIEW\b",
    "trigger": r"\bCREATE\s+TRIGGER\b",
}

# === FUNCTIONS ===

def detect_object_type(content):
    for obj_type, pattern in OBJECT_TYPES.items():
        if re.search(pattern, content, re.IGNORECASE):
            return obj_type
    return "unknown"


def count_keywords(content):
    counts = {}
    for key, pattern in KEYWORDS.items():
        counts[key] = len(re.findall(pattern, content, re.IGNORECASE))
    return counts


def compute_scores(loc, kw_counts):
    # Size score
    if loc < 100:
        size = 1
    elif loc < 300:
        size = 2
    elif loc < 600:
        size = 3
    else:
        size = 4

    # SQL logic complexity
    sql_logic = min(5, (
        kw_counts["merge"] +
        kw_counts["temp_tables"]
    ) // 2)

    # Procedural complexity
    procedural = min(5, (
        kw_counts["cursor"] +
        kw_counts["while"] +
        kw_counts["try_catch"]
    ))

    # MSSQL-specific
    mssql = min(5, (
        kw_counts["mssql_specific"] +
        kw_counts["dynamic_sql"]
    ) // 2)

    # Dependencies (rough proxy)
    dependencies = min(5, kw_counts["temp_tables"])

    # Redesign indicator
    redesign = min(5, (
        kw_counts["cursor"] +
        kw_counts["dynamic_sql"] +
        kw_counts["transactions"]
    ))

    total_score = (
        size * 1 +
        sql_logic * 2 +
        procedural * 2 +
        mssql * 3 +
        dependencies * 1 +
        redesign * 3
    )

    return size, sql_logic, procedural, mssql, dependencies, redesign, total_score


def classify(score):
    if score <= 10:
        return "Low"
    elif score <= 20:
        return "Medium"
    elif score <= 30:
        return "High"
    else:
        return "Very High"


def process_file(filepath):
    try:
        with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
            content = f.read()

        loc = len(content.splitlines())
        obj_type = detect_object_type(content)
        kw_counts = count_keywords(content)

        size, sql_logic, procedural, mssql, deps, redesign, total = compute_scores(loc, kw_counts)

        return {
            "file": filepath,
            "object_type": obj_type,
            "loc": loc,
            **kw_counts,
            "size_score": size,
            "sql_logic_score": sql_logic,
            "procedural_score": procedural,
            "mssql_score": mssql,
            "dependency_score": deps,
            "redesign_score": redesign,
            "total_score": total,
            "complexity": classify(total)
        }

    except Exception as e:
        return {
            "file": filepath,
            "error": str(e)
        }


# === MAIN ===

results = []

for folder in TARGET_FOLDERS:
    print(folder)
    folder_path = os.path.join(BASE_PATH, folder)

    for root, _, files in os.walk(folder_path):
        for file in files:
            if file.lower().endswith(".sql"):
                full_path = os.path.join(root, file)
                result = process_file(full_path)
                results.append(result)

df = pd.DataFrame(results)

# Save to Excel
df.to_excel(OUTPUT_FILE, index=False)

print(f"Report generated: {OUTPUT_FILE}")