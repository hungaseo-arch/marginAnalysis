"""
Margin Analysis Report Generator (standalone script)

판매/구매 데이터를 합쳐 마진을 산출하고 Excel + PDF 보고서를 생성합니다.
실행: .venv\\Scripts\\python.exe generate_report.py
"""
import datetime
import os
import platform
import pandas as pd
import openpyxl  # noqa: F401  (pd.ExcelWriter 의 openpyxl 엔진용)
from fpdf import FPDF


# =============================================================================
# 설정
# =============================================================================
START_DATE = '2026-06-01'
END_DATE   = '2026-06-30'

SALES_FILE    = "6.2.1 Delivery Status(List Only).xlsx"
PURCHASE_FILE = "9.2 Inventory_Ledger_For_Costing.xlsx"
LOGO_FILE     = 'ASCENDO_Blue.png'
EXCEL_OUT     = 'margin_raw_rev.xlsx'

def resolve_fonts() -> tuple[str, str]:
    """실행 중인 OS에 맞는 한글 폰트(Regular, Bold) 경로를 반환.

    - Windows : 맑은 고딕 (malgun.ttf / malgunbd.ttf)
    - macOS   : Apple SD 산돌고딕 Neo (Bold 별도 파일이 없어 Regular로 대체)
    - 기타/Linux : 나눔고딕이 설치돼 있으면 사용
    Bold 파일이 없으면 Regular 경로로 대체합니다.
    """
    system = platform.system()
    if system == "Windows":
        reg  = r"C:\Windows\Fonts\malgun.ttf"
        bold = r"C:\Windows\Fonts\malgunbd.ttf"
    elif system == "Darwin":  # macOS
        reg  = "/System/Library/Fonts/AppleSDGothicNeo.ttc"
        bold = "/System/Library/Fonts/AppleSDGothicNeo.ttc"
    else:  # Linux 등
        reg  = "/usr/share/fonts/truetype/nanum/NanumGothic.ttf"
        bold = "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf"

    if not os.path.exists(reg):
        raise FileNotFoundError(
            f"한글 폰트를 찾을 수 없습니다: {reg}\n"
            f"현재 OS({system})에 맞는 폰트 경로를 resolve_fonts()에서 수정하세요."
        )
    if not os.path.exists(bold):   # Bold 없으면 Regular로 대체
        bold = reg
    return reg, bold


FONT_REG, FONT_BOLD = resolve_fonts()

SALES_COL  = "Discounted Amount (IDR)"
MARGIN_COL = "Margin(IDR)"

# 포맷팅 대상 컬럼
INT_COLS = ["Q'ty", "Sales(IDR)", "Margin(IDR)"]
PCT_COLS = ["Margin(%)", "Sales Ratio(%)", "Margin Ratio(%)"]


# =============================================================================
# 데이터 로딩
# =============================================================================
def _pick_data_sheet(path: str) -> str:
    """원본 데이터 시트명을 선택.

    엑셀에 피벗/요약 시트(예: 'Sheet1')가 앞에 추가돼 있어도
    실제 데이터 시트('6.2.1 ...')를 골라 읽도록 함. 없으면 첫 시트 사용.
    """
    names = pd.ExcelFile(path).sheet_names
    for name in names:
        if name.startswith("6.2.1"):
            return name
    return names[0]


def load_sales(path: str, start: str, end: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=_pick_data_sheet(path), skiprows=6)
    df = df.drop("Unnamed: 0", axis=1, errors="ignore")
    mask = (df['Delivery Date.1'] >= start) & (df['Delivery Date.1'] <= end)
    return df.loc[mask]


def load_purchase(path: str) -> pd.DataFrame:
    return (
        pd.read_excel(path, skiprows=4)
          .rename(columns={"Unnamed: 10": "P_Price(IDR)"})
          [["Item Code", "P_Price(IDR)"]]
    )


def build_row_data(df_sales: pd.DataFrame, df_purchase: pd.DataFrame) -> pd.DataFrame:
    df = df_sales.merge(df_purchase, how='left').dropna()
    df["P_Amount(IDR)"] = df["P_Price(IDR)"] * df["Q'ty"]
    df[MARGIN_COL]      = df[SALES_COL] - df["P_Amount(IDR)"]
    df["Margin(%)"]     = df[MARGIN_COL] / df[SALES_COL]

    df['Brand']  = df['Brand'].fillna("ETC")
    df['Type 3'] = df['Type 3'].replace('Others', 'ETC')
    return df


# =============================================================================
# 마진 집계
# =============================================================================
def summarize_margin(grouped: pd.DataFrame, total_label) -> pd.DataFrame:
    """집계된 DataFrame에 Margin(%), TOTAL 행, 점유율 컬럼을 추가."""
    grouped["Margin(%)"] = grouped[MARGIN_COL] / grouped[SALES_COL]

    grouped.loc[total_label, :] = grouped.sum()
    grouped.loc[total_label, "Margin(%)"] = (
        grouped.loc[total_label, MARGIN_COL] / grouped.loc[total_label, SALES_COL]
    )

    grouped["Sales Ratio(%)"]  = grouped[SALES_COL]  / grouped.loc[total_label, SALES_COL]
    grouped["Margin Ratio(%)"] = grouped[MARGIN_COL] / grouped.loc[total_label, MARGIN_COL]

    return grouped.sort_values([MARGIN_COL], ascending=False).reset_index()


def aggregate(df: pd.DataFrame, group_keys, value_cols, total_label) -> pd.DataFrame:
    grouped = df.groupby(group_keys)[value_cols].sum()
    return summarize_margin(grouped, total_label)


# =============================================================================
# 포맷팅
# =============================================================================
def format_aggregate(df: pd.DataFrame) -> pd.DataFrame:
    """Sales 컬럼명 정규화 + 정수/퍼센트 컬럼 문자열 포맷팅."""
    df = df.rename(columns={SALES_COL: "Sales(IDR)"})
    for col in INT_COLS:
        if col in df.columns:
            df[col] = df[col].astype(int).map('{:,}'.format)
    for col in PCT_COLS:
        if col in df.columns:
            df[col] = df[col].map('{:.1%}'.format)
    return df


# =============================================================================
# 출력 — Excel
# =============================================================================
def write_excel(path: str, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name)
    print(f"Excel file '{path}' has been created")


# =============================================================================
# 출력 — PDF
# =============================================================================
def build_pdf_class(month: str, year: str) -> type:
    class PDF(FPDF):
        def header(self):
            self.set_font('Malgun', 'B', 20)
            self.set_text_color(32, 32, 32)
            self.set_fill_color(240, 255, 255)
            self.set_line_width(0.4)

            self.cell(0, 20, border=1, align='C', fill=1)
            self.image(LOGO_FILE, 15, 14, 50)
            self.cell(-150, 20, f'SALES ANALYSIS for {month} {year}',
                      new_x="LMARGIN", new_y="NEXT", align='C')
            self.ln(10)

        def footer(self):
            self.set_y(-15)
            self.set_font('Malgun', '', 10)
            self.set_text_color(169, 169, 169)
            self.cell(0, 10, f'page {self.page_no()} / {{nb}}', align='C')

    return PDF


def write_pdf(path: str, tables: list, month: str, year: str, current_date: str) -> None:
    pdf = build_pdf_class(month, year)('P', 'mm', 'A4')
    pdf.add_font('Malgun', '',  FONT_REG)
    pdf.add_font('Malgun', 'B', FONT_BOLD)
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_font("Malgun", size=7.5)
    pdf.add_page()

    line_height = pdf.font_size * 2

    pdf.cell(0, line_height, f'Date : {current_date}',
             new_x="LMARGIN", new_y="NEXT", align='R')
    pdf.cell(0, line_height, 'Made : Jonghwan SEO',
             new_x="LMARGIN", new_y="NEXT", align='R')

    def render_header(col_names, col_w):
        pdf.set_font("Malgun", style="B")
        pdf.set_fill_color(220, 220, 220)
        for i, name in enumerate(col_names):
            w = col_w * 2 if i == 0 else col_w
            pdf.cell(w, line_height, name, border=1, align='C', fill=1)
        pdf.ln(line_height)
        pdf.set_font("Malgun", style="")

    def render_table(title, df):
        pdf.set_x(8)
        pdf.set_font("Malgun", style="B")
        pdf.cell(150, line_height * 2, title)
        pdf.ln(line_height * 2)

        df_str = df.astype('str')
        col_names = tuple(df_str.columns)
        col_w = pdf.epw / (len(col_names) + 1)
        render_header(col_names, col_w)

        for row in df_str.values.tolist():
            if pdf.will_page_break(line_height):
                render_header(col_names, col_w)
            for i, datum in enumerate(row):
                w = col_w * 2 if i == 0 else col_w
                align = '' if i == 0 else 'C'
                pdf.cell(w, line_height, datum, border=1, align=align)
            pdf.ln(line_height)

    for title, df in tables:
        render_table(title, df)

    pdf.output(path)
    print(f"PDF file '{path}' has been created")


# =============================================================================
# 메인 파이프라인
# =============================================================================
def main() -> None:
    # 데이터 로딩 + Row data
    df = build_row_data(
        load_sales(SALES_FILE, START_DATE, END_DATE),
        load_purchase(PURCHASE_FILE),
    )

    # 4개 집계
    df_cust = aggregate(df, "Buyer",              [SALES_COL, MARGIN_COL],         "TOTAL")
    df_prod = aggregate(df, ["Type 3", "Type 2"], ["Q'ty", SALES_COL, MARGIN_COL], ("TOTAL", "ALL"))
    df_item = aggregate(df, "Description",        ["Q'ty", SALES_COL, MARGIN_COL], "TOTAL")
    df_bran = aggregate(df, "Brand",              [SALES_COL, MARGIN_COL],         "TOTAL")

    # 포맷팅
    df_cust = format_aggregate(df_cust)
    df_prod = format_aggregate(df_prod).rename(columns={"Type 3": "Product", "Type 2": "Type"})
    df_item = format_aggregate(df_item)
    df_bran = format_aggregate(df_bran)

    # 연월 / 작성일
    delivery = df["Delivery Date.1"].iloc[0].strftime("%Y-%b-%d")
    year, month = delivery[0:4], delivery[5:8]
    current_date = datetime.datetime.now().strftime("%b-%d, %Y")

    # 엑셀 출력
    write_excel(EXCEL_OUT, {
        '1.Row_Data':           df,
        '2.Margin by Customer': df_cust,
        '3.Margin by Product':  df_prod,
        '4.Margin by Item':     df_item,
        '5.Margin by Brand':    df_bran,
    })

    # PDF 출력
    write_pdf(
        path=f"sales analysis report {year}-{month}.pdf",
        tables=[
            ('1. MARGIN by BRANDs',    df_bran),
            ('2. MARGIN by PRODUCTs',  df_prod),
            ('3. MARGIN by CUSTOMERs', df_cust),
            ('4. MARGIN by ITEMs',     df_item),
        ],
        month=month, year=year, current_date=current_date,
    )


if __name__ == "__main__":
    main()
