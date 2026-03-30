import os
import re
import pandas as pd

# ============================================================
# CONFIG
# ============================================================
BASE_PATH = r"C:\Users\MatijaPipan\OneDrive - IN516HT D.O.O\Projects\Gen-i\2026\Code base ocena"  # <-- CHANGE THIS
OUTPUT_FILE = r"C:\Users\MatijaPipan\OneDrive - IN516HT D.O.O\Projects\Gen-i\2026\Code base ocena\complexity_report_v3.xlsx"

TARGET_FOLDERS = [
    "DW_App",
    "DW_reporting",
    "DW_Staging",
    "DW_Star1",
    "LOAD4DW"
]

# ============================================================
# OBJECT DETECTION
# Supports multiple CREATE statements per file
# ============================================================
OBJECT_PATTERNS = {
    "procedure": r"\bCREATE\s+PROCEDURE\s+([\[\]\w\.]+)",
    "function": r"\bCREATE\s+FUNCTION\s+([\[\]\w\.]+)",
    "view": r"\bCREATE\s+VIEW\s+([\[\]\w\.]+)",
    "trigger": r"\bCREATE\s+TRIGGER\s+([\[\]\w\.]+)",
}

# ============================================================
# SQL BLOCK / PIPELINE DETECTION
# Detects important SQL structures inside procedures/scripts
# ============================================================
SQL_BLOCK_PATTERNS = {
    "select_into": r"\bSELECT\b[\s\S]*?\bINTO\s+[#\w\.\[\]]+",
    "insert_into": r"\bINSERT\s+INTO\s+[#\w\.\[\]]+",
    "update_stmt": r"\bUPDATE\s+[#\w\.\[\]]+",
    "delete_stmt": r"\bDELETE\s+FROM\s+[#\w\.\[\]]+",
    "merge_stmt": r"\bMERGE\b",
    "cte": r"\bWITH\s+[\[\]\w]+\s+AS\s*\(",
    "truncate_table": r"\bTRUNCATE\s+TABLE\s+[#\w\.\[\]]+",
    "drop_table": r"\bDROP\s+TABLE\s+[#\w\.\[\]]+",
    "create_table": r"\bCREATE\s+TABLE\s+[#\w\.\[\]]+",
}

# ============================================================
# COMPLEXITY KEYWORDS
# T-SQL / procedural / migration-relevant indicators
# ============================================================
KEYWORDS = {
    "cursor": r"\bCURSOR\b",
    "while_loop": r"\bWHILE\b",
    "try_catch": r"\bTRY\b|\bCATCH\b",
    "dynamic_sql": r"\bsp_executesql\b|\bEXEC\s*\(",
    "exec_proc": r"\bEXEC\b|\bEXECUTE\b",
    "temp_tables": r"#\w+",
    "table_variables": r"@\w+\s+TABLE\b",
    "merge": r"\bMERGE\b",
    "transactions": r"\bBEGIN\s+TRAN\b|\bBEGIN\s+TRANSACTION\b|\bCOMMIT\b|\bROLLBACK\b",
    "error_handling": r"\bRAISERROR\b|\bTHROW\b",
    "identity": r"\bIDENTITY\b",
    "nolock": r"\bNOLOCK\b",
    "top": r"\bTOP\s*\(",
    "top_plain": r"\bTOP\s+\d+\b",
    "rowcount": r"@@ROWCOUNT",
    "error_var": r"@@ERROR",
    "xml_usage": r"\bFOR\s+XML\b|\bOPENXML\b|\.nodes\s*\(",
    "json_usage": r"\bOPENJSON\b|\bJSON_VALUE\b|\bJSON_QUERY\b",
    "linked_server": r"\bOPENQUERY\b|\bOPENDATASOURCE\b|\bOPENROWSET\b",
    "pivot_unpivot": r"\bPIVOT\b|\bUNPIVOT\b",
    "case_when": r"\bCASE\b",
    "union": r"\bUNION\b|\bUNION\s+ALL\b",
    "exists": r"\bEXISTS\s*\(",
    "having": r"\bHAVING\b",
    "distinct": r"\bDISTINCT\b",
    "group_by": r"\bGROUP\s+BY\b",
    "order_by": r"\bORDER\s+BY\b",
    "join": r"\bJOIN\b",
    "left_join": r"\bLEFT\s+JOIN\b",
    "right_join": r"\bRIGHT\s+JOIN\b",
    "full_join": r"\bFULL\s+JOIN\b",
    "inner_join": r"\bINNER\s+JOIN\b",
    "subquery": r"\(\s*SELECT\b",
    "window_functions": r"\bOVER\s*\(",
    "recursive_cte_hint": r"\bUNION\s+ALL\b",
    "if_else": r"\bIF\b|\bELSE\b",
    "return_stmt": r"\bRETURN\b",
    "set_nocount": r"\bSET\s+NOCOUNT\s+ON\b",
    "isnull": r"\bISNULL\s*\(",
    "coalesce": r"\bCOALESCE\s*\(",
    "convert_cast": r"\bCAST\s*\(|\bCONVERT\s*\(",
    "datediff": r"\bDATEDIFF\s*\(",
    "dateadd": r"\bDATEADD\s*\(",
    "getdate": r"\bGETDATE\s*\(",
}

# ============================================================
# HELPER FUNCTIONS
# ============================================================
def strip_comments(sql_text: str) -> str:
    sql_text = re.sub(r"/\*[\s\S]*?\*/", "", sql_text)
    sql_text = re.sub(r"--.*?$", "", sql_text, flags=re.MULTILINE)
    return sql_text


def normalize_whitespace(text: str) -> str:
    return re.sub(r"[ \t]+", " ", text)


def count_lines_of_code(text: str) -> int:
    lines = text.splitlines()
    non_empty = [line for line in lines if line.strip()]
    return len(non_empty)


def extract_objects(content: str):
    matches = []

    for obj_type, pattern in OBJECT_PATTERNS.items():
        for match in re.finditer(pattern, content, re.IGNORECASE):
            matches.append({
                "object_type": obj_type,
                "object_name": match.group(1),
                "start": match.start()
            })

    matches = sorted(matches, key=lambda x: x["start"])

    objects = []

    if not matches:
        objects.append({
            "object_type": "script",
            "object_name": "N/A",
            "content": content
        })
        return objects

    for i, match in enumerate(matches):
        start = match["start"]
        end = matches[i + 1]["start"] if i + 1 < len(matches) else len(content)

        objects.append({
            "object_type": match["object_type"],
            "object_name": match["object_name"],
            "content": content[start:end]
        })

    return objects


def count_keywords(content: str):
    counts = {}
    for key, pattern in KEYWORDS.items():
        counts[key] = len(re.findall(pattern, content, flags=re.IGNORECASE))
    return counts


def detect_sql_blocks(content: str):
    counts = {}
    for key, pattern in SQL_BLOCK_PATTERNS.items():
        counts[key] = len(re.findall(pattern, content, flags=re.IGNORECASE))
    return counts


def extract_table_references(content: str):
    patterns = [
        r"\bFROM\s+([#\[\]\w\.]+)",
        r"\bJOIN\s+([#\[\]\w\.]+)",
        r"\bINTO\s+([#\[\]\w\.]+)",
        r"\bUPDATE\s+([#\[\]\w\.]+)",
        r"\bDELETE\s+FROM\s+([#\[\]\w\.]+)",
        r"\bMERGE\s+([#\[\]\w\.]+)",
    ]

    refs = []
    for pattern in patterns:
        refs.extend(re.findall(pattern, content, flags=re.IGNORECASE))

    cleaned = []
    for ref in refs:
        ref = ref.strip()
        ref = re.sub(r"\s+", " ", ref)
        if ref:
            cleaned.append(ref)

    unique_refs = sorted(set(cleaned))
    return unique_refs


def score_size(loc: int) -> int:
    if loc < 50:
        return 1
    elif loc < 150:
        return 2
    elif loc < 300:
        return 3
    elif loc < 600:
        return 4
    else:
        return 5


def score_sql_logic(kw, blocks) -> int:
    raw = (
        kw["join"] * 0.2 +
        kw["subquery"] * 0.8 +
        kw["window_functions"] * 1.2 +
        kw["case_when"] * 0.15 +
        kw["group_by"] * 0.5 +
        kw["having"] * 1.0 +
        kw["pivot_unpivot"] * 1.5 +
        kw["xml_usage"] * 1.5 +
        kw["json_usage"] * 1.0 +
        blocks["cte"] * 1.2 +
        blocks["merge_stmt"] * 1.5
    )
    return min(5, max(0, round(raw)))


def score_procedural(kw, blocks) -> int:
    raw = (
        kw["cursor"] * 2.0 +
        kw["while_loop"] * 1.5 +
        kw["try_catch"] * 1.0 +
        kw["if_else"] * 0.5 +
        kw["transactions"] * 1.0 +
        kw["dynamic_sql"] * 2.0 +
        kw["exec_proc"] * 0.2
    )
    return min(5, max(0, round(raw)))


def score_mssql_specific(kw) -> int:
    raw = (
        kw["identity"] * 1.5 +
        kw["nolock"] * 1.0 +
        kw["top"] * 1.0 +
        kw["top_plain"] * 1.0 +
        kw["rowcount"] * 1.5 +
        kw["error_var"] * 1.5 +
        kw["linked_server"] * 2.0 +
        kw["table_variables"] * 1.5 +
        kw["dynamic_sql"] * 1.0 +
        kw["error_handling"] * 1.0
    )
    return min(5, max(0, round(raw)))


def score_dependencies(table_refs) -> int:
    count = len(table_refs)
    if count <= 2:
        return 1
    elif count <= 5:
        return 2
    elif count <= 10:
        return 3
    elif count <= 20:
        return 4
    else:
        return 5


def score_redesign_need(kw, blocks) -> int:
    raw = (
        kw["cursor"] * 2.0 +
        kw["while_loop"] * 1.5 +
        kw["dynamic_sql"] * 2.0 +
        kw["linked_server"] * 3.0 +
        kw["transactions"] * 1.0 +
        kw["table_variables"] * 1.0 +
        blocks["select_into"] * 0.3 +
        blocks["insert_into"] * 0.2 +
        blocks["truncate_table"] * 0.5 +
        blocks["drop_table"] * 0.5
    )
    return min(5, max(0, round(raw)))


def score_pipeline_complexity(blocks) -> int:
    raw = (
        blocks["select_into"] * 1.0 +
        blocks["insert_into"] * 0.8 +
        blocks["update_stmt"] * 0.8 +
        blocks["delete_stmt"] * 0.8 +
        blocks["cte"] * 1.2 +
        blocks["truncate_table"] * 0.8 +
        blocks["create_table"] * 0.8
    )
    return min(5, max(0, round(raw / 2)))


def classify_complexity(total_score: int) -> str:
    if total_score <= 10:
        return "Low"
    elif total_score <= 20:
        return "Medium"
    elif total_score <= 30:
        return "High"
    else:
        return "Very High"


def classify_migration_type(obj_type: str, kw: dict, blocks: dict, total_score: int) -> str:
    if kw["linked_server"] > 0:
        return "D - Architecture redesign"

    if kw["cursor"] > 0 or kw["while_loop"] > 0 or kw["dynamic_sql"] > 0:
        return "C - Procedural rewrite"

    if kw["transactions"] > 0 or kw["table_variables"] > 0 or blocks["select_into"] > 1:
        return "B - Syntax + logic adjustment"

    if obj_type in ("view", "function") and total_score <= 12:
        return "A - Syntax rewrite"

    if total_score <= 10:
        return "A - Syntax rewrite"

    return "B - Syntax + logic adjustment"


def compute_total_score(size, sql_logic, procedural, mssql_specific, dependencies, redesign, pipeline):
    return round(
        size * 1 +
        sql_logic * 2 +
        procedural * 2 +
        mssql_specific * 3 +
        dependencies * 1 +
        redesign * 3 +
        pipeline * 1
    )


def estimate_md_range(
    size_score: int,
    sql_logic_score: int,
    procedural_score: int,
    mssql_specific_score: int,
    dependency_score: int,
    redesign_score: int,
    pipeline_score: int,
    migration_type: str
):
    min_weights = {
        "size_score": 0.10,
        "sql_logic_score": 0.15,
        "procedural_score": 0.20,
        "mssql_specific_score": 0.20,
        "dependency_score": 0.08,
        "redesign_score": 0.25,
        "pipeline_score": 0.12,
    }

    max_weights = {
        "size_score": 0.20,
        "sql_logic_score": 0.30,
        "procedural_score": 0.45,
        "mssql_specific_score": 0.40,
        "dependency_score": 0.15,
        "redesign_score": 0.60,
        "pipeline_score": 0.25,
    }

    scores = {
        "size_score": size_score,
        "sql_logic_score": sql_logic_score,
        "procedural_score": procedural_score,
        "mssql_specific_score": mssql_specific_score,
        "dependency_score": dependency_score,
        "redesign_score": redesign_score,
        "pipeline_score": pipeline_score,
    }

    md_min = sum(scores[k] * min_weights[k] for k in scores)
    md_max = sum(scores[k] * max_weights[k] for k in scores)

    if migration_type.startswith("A"):
        md_min *= 0.85
        md_max *= 0.90
    elif migration_type.startswith("B"):
        md_min *= 1.00
        md_max *= 1.00
    elif migration_type.startswith("C"):
        md_min *= 1.20
        md_max *= 1.35
    elif migration_type.startswith("D"):
        md_min *= 1.50
        md_max *= 2.00

    md_min = max(0.25, round(md_min, 2))
    md_max = max(md_min, round(md_max, 2))

    return md_min, md_max


def process_object(file_path: str, folder_name: str, object_data: dict):
    content_raw = object_data["content"]
    content_no_comments = strip_comments(content_raw)
    content = normalize_whitespace(content_no_comments)

    loc = count_lines_of_code(content_no_comments)
    keyword_counts = count_keywords(content)
    block_counts = detect_sql_blocks(content)
    table_refs = extract_table_references(content)

    size_score = score_size(loc)
    sql_logic_score = score_sql_logic(keyword_counts, block_counts)
    procedural_score = score_procedural(keyword_counts, block_counts)
    mssql_score = score_mssql_specific(keyword_counts)
    dependency_score = score_dependencies(table_refs)
    redesign_score = score_redesign_need(keyword_counts, block_counts)
    pipeline_score = score_pipeline_complexity(block_counts)

    total_score = compute_total_score(
        size_score,
        sql_logic_score,
        procedural_score,
        mssql_score,
        dependency_score,
        redesign_score,
        pipeline_score
    )

    complexity = classify_complexity(total_score)
    migration_type = classify_migration_type(
        object_data["object_type"],
        keyword_counts,
        block_counts,
        total_score
    )

    md_min, md_max = estimate_md_range(
        size_score=size_score,
        sql_logic_score=sql_logic_score,
        procedural_score=procedural_score,
        mssql_specific_score=mssql_score,
        dependency_score=dependency_score,
        redesign_score=redesign_score,
        pipeline_score=pipeline_score,
        migration_type=migration_type
    )

    result = {
        "folder": folder_name,
        "file_path": file_path,
        "file_name": os.path.basename(file_path),
        "object_name": object_data["object_name"],
        "object_type": object_data["object_type"],
        "loc": loc,

        **block_counts,
        **keyword_counts,

        "table_reference_count": len(table_refs),
        "table_references": "; ".join(table_refs[:100]),

        "size_score": size_score,
        "sql_logic_score": sql_logic_score,
        "procedural_score": procedural_score,
        "mssql_specific_score": mssql_score,
        "dependency_score": dependency_score,
        "redesign_score": redesign_score,
        "pipeline_score": pipeline_score,
        "total_score": total_score,
        "complexity": complexity,
        "migration_type": migration_type,
        "md_min": md_min,
        "md_max": md_max,
    }

    return result


def process_file(file_path: str, folder_name: str):
    results = []

    try:
        with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
            content = f.read()

        objects = extract_objects(content)

        for obj in objects:
            result = process_object(file_path, folder_name, obj)
            results.append(result)

    except Exception as e:
        results.append({
            "folder": folder_name,
            "file_path": file_path,
            "file_name": os.path.basename(file_path),
            "object_name": "ERROR",
            "object_type": "ERROR",
            "loc": None,
            "total_score": None,
            "complexity": None,
            "migration_type": None,
            "md_min": None,
            "md_max": None,
            "error": str(e)
        })

    return results


def main():
    all_results = []

    for folder in TARGET_FOLDERS:
        folder_path = os.path.join(BASE_PATH, folder)

        if not os.path.exists(folder_path):
            print(f"Skipping missing folder: {folder_path}")
            continue

        print(f"Scanning folder: {folder_path}")

        for root, _, files in os.walk(folder_path):
            for file in files:
                if file.lower().endswith(".sql"):
                    full_path = os.path.join(root, file)
                    file_results = process_file(full_path, folder)
                    all_results.extend(file_results)

    if not all_results:
        print("No SQL files found.")
        return

    df = pd.DataFrame(all_results)

    sort_cols = [col for col in ["total_score", "folder", "file_name", "object_name"] if col in df.columns]
    ascending = [False, True, True, True][:len(sort_cols)]
    df = df.sort_values(by=sort_cols, ascending=ascending)

    summary_rows = []

    total_objects = len(df)
    summary_rows.append({"metric": "Total objects", "value": total_objects})

    if "object_type" in df.columns:
        for obj_type, cnt in df["object_type"].value_counts().items():
            summary_rows.append({"metric": f"Object type: {obj_type}", "value": cnt})

    if "complexity" in df.columns:
        for comp, cnt in df["complexity"].value_counts().items():
            summary_rows.append({"metric": f"Complexity: {comp}", "value": cnt})

    if "migration_type" in df.columns:
        for mig, cnt in df["migration_type"].value_counts().items():
            summary_rows.append({"metric": f"Migration type: {mig}", "value": cnt})

    if "md_min" in df.columns:
        summary_rows.append({"metric": "Total MD min", "value": round(df["md_min"].fillna(0).sum(), 2)})

    if "md_max" in df.columns:
        summary_rows.append({"metric": "Total MD max", "value": round(df["md_max"].fillna(0).sum(), 2)})

    summary_df = pd.DataFrame(summary_rows)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="object_scoring")
        summary_df.to_excel(writer, index=False, sheet_name="summary")

    print(f"Report generated: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()