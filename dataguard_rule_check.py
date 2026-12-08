"""Read-only rule comparison and Monday.com message generation."""
from pathlib import Path
import json

RECIPIENT = "@TTA/000 전임"
CC = "@CW 장제영 팀장"
SENDER = "최가윤"

def load_comparison(root):
    """Read extracted cell differences; do not consult or write approval overlays."""
    root = Path(root).resolve()
    catalog = root / "catalog.json"
    if not catalog.is_file():
        return [], []
    projects = json.loads(catalog.read_text(encoding="utf-8"))["projects"]
    metadata, rows = [], []
    for pid, project in sorted(projects.items()):
        groups = project.get("groups", {})
        if not groups:
            raise ValueError(f"{pid}번 사업에 등록된 구문규칙 그룹이 없습니다.")
        metadata.append({"project_id": pid, "name": project.get("name", ""),
                         "workbook": project.get("source_workbook", ""), "groups": len(groups)})
        for gid, meta in sorted(groups.items(), key=lambda item: int(item[0])):
            path = (root / meta["file"]).resolve()
            if not path.is_relative_to(root):
                raise ValueError(f"규칙 그룹 경로가 사전 밖입니다: {meta['file']}")
            group = json.loads(path.read_text(encoding="utf-8"))
            source = group["source"]
            differences = source["sheet_differences"]
            if not isinstance(differences, list):
                raise ValueError(f"{pid}/{gid} 비교 결과 형식 오류")
            if source.get("sheet_values_equal") != (not differences):
                raise ValueError(f"{pid}/{gid} 비교 결과 정합성 오류")
            by_cell = {cell: (rule.get("path", ""), setting)
                       for rule in group.get("rules", [])
                       for setting, cell in rule.get("source", {}).get("settings_cells", {}).items()}
            for diff in differences:
                cell = diff["cell"]
                field, setting = by_cell.get(cell, ("", "규칙과 연결되지 않은 셀"))
                rows.append({"project_id": pid, "group_id": str(gid),
                    "group_name": group.get("dataset_group_name", ""),
                    "workbook": source.get("workbook_name") or project.get("source_workbook", ""),
                    "company_sheet": source["company_rule_sheet"],
                    "inspection_sheet": source["inspection_rule_sheet"],
                    "cell": cell, "path": field, "setting": setting,
                    "company": diff.get("company"), "inspection": diff.get("inspection"),
                    "status": "TTA 확인 필요"})
    return metadata, rows

def display_value(value):
    if value is None:
        return "(빈 셀)"
    if isinstance(value, str) and not value:
        return "(빈 문자열)"
    return str(value)

def monday_message(project, rows):
    """One message per project, including every difference; empty when none."""
    if not project or not rows:
        return ""
    if any(r["project_id"] != project["project_id"] for r in rows):
        raise ValueError("다른 사업의 불일치 항목이 포함되어 있습니다.")
    lines = [
        f"{RECIPIENT}님, 안녕하세요.",
        "",
        f"({project['project_id']}) {project['name']} 검사결과서를 기준으로 보완결과서 작성 전 구문규칙을 확인하던 중, 구축기업 구문규칙과 검사 구문규칙 간 불일치 {len(rows)}건(셀 기준)이 확인되어 문의드립니다.",
        f"검사결과서: {project['workbook']}",
        "",
    ]
    for i, row in enumerate(rows, 1):
        field = f" / 항목: {row['path']}" if row["path"] else ""
        lines.extend([
            f"{i}. 그룹 {row['group_id']} ({row['group_name']}){field}",
            f"   - 구축기업 구문규칙: [{row['company_sheet']}] {row['cell']} = {display_value(row['company'])}",
            f"   - 검사 구문규칙: [{row['inspection_sheet']}] {row['cell']} = {display_value(row['inspection'])}",
        ])
    lines.extend(["", "해당 불일치 사항 및 보완결과서 작성 시 적용할 구문규칙을 확인 부탁드립니다.",
                  "감사합니다.", f"{SENDER} 드림", "", f"CC. {CC}"])
    return "\n".join(lines)
