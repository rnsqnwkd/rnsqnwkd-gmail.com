import os
import sys
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment

# ==========================================
# [현장 맞춤 설정] 엑셀의 실제 컬럼명으로 수정하세요
# ==========================================
KEY_COL = "Line Number"  # 기준이 되는 고유 키 컬럼
COMPARE_COLS = ["Size", "Spec", "Insulation", "Fluid"]  # 비교할 속성 컬럼들


def load_table(file_path: str) -> pd.DataFrame:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".csv":
        try:
            df = pd.read_csv(file_path, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(file_path, encoding="cp949")
    else:
        df = pd.read_excel(file_path)

    # 컬럼명 앞뒤 공백 제거
    df.columns = [str(c).strip() for c in df.columns]
    return df


def compare_reports(before_path: str, after_path: str):
    df_before = load_table(before_path)
    df_after = load_table(after_path)

    # 필수 컬럼 존재 여부 확인
    required = [KEY_COL] + COMPARE_COLS
    for name, df in [("기준 파일", df_before), ("비교 파일", df_after)]:
        missing = [c for c in required if c not in df.columns]
        if missing:
            raise ValueError(f"{name}에 다음 컬럼이 없습니다: {missing}\n코드 상단의 KEY_COL, COMPARE_COLS를 확인하세요.")

    # 데이터 정규화 (공백 제거, 빈 값 통일, 동일 라인 중복 제거)
    for df in (df_before, df_after):
        for c in required:
            df[c] = df[c].fillna("").astype(str).str.strip()

    df_b = df_before[required].drop_duplicates(subset=[KEY_COL])
    df_a = df_after[required].drop_duplicates(subset=[KEY_COL])

    # Outer Merge로 전체 대조
    merged = pd.merge(
        df_b, df_a, on=KEY_COL, how="outer", suffixes=("_기준", "_수정후"), indicator=True
    )

    results = []
    for _, row in merged.iterrows():
        merge_flag = row["_merge"]
        line_no = row[KEY_COL]

        if merge_flag == "left_only":
            status = "삭제(DELETED)"
            diff_detail = "수정 후 모델에서 누락됨"
        elif merge_flag == "right_only":
            status = "신규(NEW)"
            diff_detail = "수정 후 모델에 신규 추가됨"
        else:
            diffs = []
            for c in COMPARE_COLS:
                v_before = row[f"{c}_기준"]
                v_after = row[f"{c}_수정후"]
                if v_before != v_after:
                    diffs.append(f"{c}: [{v_before or '빈값'}] → [{v_after or '빈값'}]")
            if diffs:
                status = "속성 불일치(MODIFIED)"
                diff_detail = " | ".join(diffs)
            else:
                status = "일치(OK)"
                diff_detail = "-"

        record = {
            KEY_COL: line_no,
            "검수 상태": status,
            "변경·불일치 내역": diff_detail,
        }
        for c in COMPARE_COLS:
            record[f"{c}_기준"] = row.get(f"{c}_기준", "")
            record[f"{c}_수정후"] = row.get(f"{c}_수정후", "")
        results.append(record)

    res_df = pd.DataFrame(results)
    diff_only_df = res_df[res_df["검수 상태"] != "일치(OK)"]
    summary_df = res_df.groupby("검수 상태").size().reset_index(name="라인 수")

    # 결과 엑셀 저장 (비교 파일과 같은 폴더)
    out_dir = os.path.dirname(after_path)
    today = datetime.now().strftime("%Y%m%d_%H%M")
    out_path = os.path.join(out_dir, f"{today}_Line_Compare_Result.xlsx")

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        diff_only_df.to_excel(writer, sheet_name="Diff_Only", index=False)
        res_df.to_excel(writer, sheet_name="Full_Comparison", index=False)

    # 엑셀 서식 및 상태별 색상 강조
    wb = load_workbook(out_path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    fills = {
        "삭제(DELETED)": PatternFill("solid", fgColor="FFC7CE"),
        "속성 불일치(MODIFIED)": PatternFill("solid", fgColor="FFEB9C"),
        "신규(NEW)": PatternFill("solid", fgColor="C6EFCE"),
    }

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center")

        if sheet_name in ("Diff_Only", "Full_Comparison"):
            for r in range(2, ws.max_row + 1):
                st = ws.cell(row=r, column=2).value
                if st in fills:
                    ws.cell(row=r, column=2).fill = fills[st]
                    ws.cell(row=r, column=3).fill = fills[st]

        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

    wb.save(out_path)
    return out_path, len(diff_only_df), len(res_df)


if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()

    before_file = filedialog.askopenfilename(
        title="1단계: 기준 파일 선택 (수정 전 리포트 또는 P&ID Line List)",
        filetypes=[("Excel/CSV Files", "*.xlsx *.xls *.csv")],
    )
    if not before_file:
        sys.exit()

    after_file = filedialog.askopenfilename(
        title="2단계: 비교 파일 선택 (수정 후 3Dx 리포트)",
        filetypes=[("Excel/CSV Files", "*.xlsx *.xls *.csv")],
    )
    if not after_file:
        sys.exit()

    try:
        out_path, diff_cnt, total_cnt = compare_reports(before_file, after_file)
        messagebox.showinfo(
            "비교 완료",
            f"전체 {total_cnt}개 라인 중 변경/불일치 {diff_cnt}건 검출!\n\n저장 위치:\n{out_path}",
        )
    except Exception as e:
        messagebox.showerror("오류 발생", str(e))
        