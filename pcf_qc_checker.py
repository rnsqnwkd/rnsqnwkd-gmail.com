import os
import sys
from datetime import datetime
import glob
import math
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment

# ==========================================
# [현장 QC 기준 설정]
# ==========================================
MIN_PIPE_LENGTH_MM = 4.0  # 이 길이(mm) 미만인 직관은 단관(Short Pipe) 경고
MAJOR_COMPONENTS = {
    "PIPE", "ELBOW", "TEE", "FLANGE", "VALVE",
    "REDUCER-CONCENTRIC", "REDUCER-ECCENTRIC", "CAP", "OLET",
}


def read_pcf_lines(file_path: str) -> list[str]:
    for enc in ("utf-8-sig", "cp949", "latin-1"):
        try:
            with open(file_path, "r", encoding=enc) as f:
                return f.readlines()
        except UnicodeDecodeError:
            continue
    return []


def calc_3d_distance(p1: tuple, p2: tuple) -> float:
    return math.sqrt((p2[0] - p1[0]) ** 2 + (p2[1] - p1[1]) ** 2 + (p2[2] - p1[2]) ** 2)


def inspect_single_pcf(file_path: str) -> list[dict]:
    lines = read_pcf_lines(file_path)
    file_name = os.path.basename(file_path)
    issues = []

    pipeline_ref = "Unknown"
    main_spec = None
    main_insul = None

    current_comp = None
    in_pipeline_header = False

    def evaluate_component(comp: dict):
        nonlocal main_spec, main_insul
        if not comp:
            return
        ctype = comp["type"]
        if ctype not in MAJOR_COMPONENTS:
            return

        # 1) 최소 단관(Short Pipe) 체크
        if ctype == "PIPE" and len(comp["end_points"]) >= 2:
            dist = round(calc_3d_distance(comp["end_points"][0], comp["end_points"][1]), 1)
            if 0 < dist < MIN_PIPE_LENGTH_MM:
                issues.append({
                    "파일명": file_name,
                    "Line Number": pipeline_ref,
                    "오류 유형": "단관 경고(Short Pipe)",
                    "심각도": "높음",
                    "부속 타입": ctype,
                    "상세 내용": f"배관 길이 {dist}mm (기준 {MIN_PIPE_LENGTH_MM}mm 미만)",
                    "줄 번호": comp["line_no"],
                })

        # 2) 스펙 혼용 체크
        c_spec = comp.get("spec")
        if c_spec:
            if main_spec is None:
                main_spec = c_spec
            elif c_spec != main_spec:
                issues.append({
                    "파일명": file_name,
                    "Line Number": pipeline_ref,
                    "오류 유형": "스펙 불일치(Spec Mismatch)",
                    "심각도": "긴급",
                    "부속 타입": ctype,
                    "상세 내용": f"라인 메인 스펙({main_spec})과 다름 → {c_spec}",
                    "줄 번호": comp["line_no"],
                })

        # 3) 보온 혼용 체크
        c_insul = comp.get("insul")
        if main_insul and c_insul and c_insul != main_insul:
            issues.append({
                "파일명": file_name,
                "Line Number": pipeline_ref,
                "오류 유형": "보온 불일치(Insul Mismatch)",
                "심각도": "보통",
                "부속 타입": ctype,
                "상세 내용": f"라인 보온({main_insul})과 다름 → {c_insul}",
                "줄 번호": comp["line_no"],
            })

        # 4) ITEM-CODE 누락 체크
        if not comp.get("item_code"):
            issues.append({
                "파일명": file_name,
                "Line Number": pipeline_ref,
                "오류 유형": "속성 누락(No Item-Code)",
                "심각도": "높음",
                "부속 타입": ctype,
                "상세 내용": "ITEM-CODE 속성이 비어 있음",
                "줄 번호": comp["line_no"],
            })

        # 5) 밸브 TAG 누락 체크
        if ctype == "VALVE" and not comp.get("tag"):
            issues.append({
                "파일명": file_name,
                "Line Number": pipeline_ref,
                "오류 유형": "밸브 태그 누락(No Tag)",
                "심각도": "보통",
                "부속 타입": ctype,
                "상세 내용": "VALVE 객체에 TAG 속성 누락",
                "줄 번호": comp["line_no"],
            })

    for idx, raw_line in enumerate(lines, start=1):
        if not raw_line.strip():
            continue

        # 들여쓰기가 없으면 새 섹션/부속 시작
        is_indented = raw_line[0].isspace()
        text = raw_line.strip()
        parts = text.split()
        key = parts[0].upper()

        if not is_indented:
            evaluate_component(current_comp)
            current_comp = None
            in_pipeline_header = False

            if key == "PIPELINE-REFERENCE":
                pipeline_ref = " ".join(parts[1:]) if len(parts) > 1 else "Unknown"
                in_pipeline_header = True
            elif key in MAJOR_COMPONENTS:
                current_comp = {
                    "type": key,
                    "line_no": idx,
                    "end_points": [],
                    "spec": None,
                    "insul": None,
                    "item_code": None,
                    "tag": None,
                }
        else:
            val = " ".join(parts[1:]) if len(parts) > 1 else ""
            if in_pipeline_header:
                if key == "PIPING-SPEC":
                    main_spec = val
                elif key == "INSULATION-SPEC":
                    main_insul = val
            elif current_comp is not None:
                if key == "END-POINT" and len(parts) >= 4:
                    try:
                        pt = (float(parts[1]), float(parts[2]), float(parts[3]))
                        current_comp["end_points"].append(pt)
                    except ValueError:
                        pass
                elif key == "PIPING-SPEC":
                    current_comp["spec"] = val
                elif key == "INSULATION-SPEC":
                    current_comp["insul"] = val
                elif key == "ITEM-CODE":
                    current_comp["item_code"] = val
                elif key == "TAG":
                    current_comp["tag"] = val

    evaluate_component(current_comp)
    return issues


def run_folder_qc(folder_path: str):
    pcf_files = glob.glob(os.path.join(folder_path, "**", "*.pcf"), recursive=True)
    if not pcf_files:
        raise ValueError("선택한 폴더(하위 폴더 포함)에 .pcf 파일이 없습니다.")

    all_issues = []
    for pcf in pcf_files:
        all_issues.extend(inspect_single_pcf(pcf))

    today = datetime.now().strftime("%Y%m%d_%H%M")
    out_path = os.path.join(folder_path, f"{today}_PCF_QC_Report.xlsx")

    if not all_issues:
        df_issues = pd.DataFrame(columns=["파일명", "Line Number", "오류 유형", "심각도", "부속 타입", "상세 내용", "줄 번호"])
        df_summary = pd.DataFrame([{"오류 유형": "검출된 오류 없음", "건수": 0}])
    else:
        df_issues = pd.DataFrame(all_issues)
        df_summary = df_issues.groupby(["오류 유형", "심각도"]).size().reset_index(name="건수")

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df_summary.to_excel(writer, sheet_name="Summary", index=False)
        df_issues.to_excel(writer, sheet_name="QC_Issues", index=False)

    # 엑셀 서식 적용
    wb = load_workbook(out_path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    urgent_fill = PatternFill("solid", fgColor="FFC7CE")
    high_fill = PatternFill("solid", fgColor="FFEB9C")

    for name in wb.sheetnames:
        ws = wb[name]
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center")

        if name == "QC_Issues":
            for r in range(2, ws.max_row + 1):
                sev = ws.cell(row=r, column=4).value
                if sev == "긴급":
                    ws.cell(row=r, column=4).fill = urgent_fill
                elif sev == "높음":
                    ws.cell(row=r, column=4).fill = high_fill

        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

    wb.save(out_path)
    return out_path, len(pcf_files), len(all_issues)


if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()

    target_folder = filedialog.askdirectory(title="검수할 PCF 파일이 들어있는 폴더를 선택하세요")
    if not target_folder:
        sys.exit()

    try:
        out_path, file_cnt, issue_cnt = run_folder_qc(target_folder)
        messagebox.showinfo(
            "PCF QC 완료",
            f"총 {file_cnt}개 PCF 파일 검수 완료!\n검출된 오류: {issue_cnt}건\n\n저장 위치:\n{out_path}",
        )
    except Exception as e:
        messagebox.showerror("오류 발생", str(e))