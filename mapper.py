"""
KOFIA Margin Data Mapper
Dataset : 신용공여 잔고 추이 (Trend of balance of credit extension)
Frequency: Daily

Raw file layout (xlsx downloaded from KOFIA site):
  Row 0 : title "신용공여 잔고 추이"
  Row 1 : unit  "[단위 :백만원]"  (KRW millions)
  Row 2 : group headers
            col 0 = "구 분"
            col 1 = "신용거래융자"  (Margin Transaction Loan)   [spans cols 1-3]
            col 4 = "신용거래대주"  (Margin Trading Lending)     [spans cols 4-6]
            col 7 = "청약자금 대출" (Subscription Fund Loan)
            col 8 = "예탁증권\n담보융자" (Loan secured by depository securities)
  Row 3 : sub-headers
            col 0 = NaN
            col 1 = "전체"    (All)
            col 2 = "유가증권" (KOSPI Securities)
            col 3 = "코스닥"  (KOSDAQ)
            col 4 = "전체"    (All)
            col 5 = "유가증권" (KOSPI Securities)
            col 6 = "코스닥"  (KOSDAQ)
            col 7 = NaN  (Subscription Fund Loan — no sub)
            col 8 = NaN  (Depository Securities Loan — no sub)
  Row 4+: data rows (newest date first)
            col 0 = date string "YYYY/MM/DD"
            col 1-8 = numeric values (comma-formatted strings) or "-"

Output format (AfricaAI 2-header-row):
  Row 0 : codes        (None in col 0, series codes in cols 1-8)
  Row 1 : descriptions (None in col 0, English descriptions in cols 1-8)
  Row 2+: data         (YYYY-MM-DD period in col 0, float values in cols 1-8)
           Data is sorted ascending by date (oldest first).

NOTE: Column codes below are PLACEHOLDERS — replace with official AfricaAI
      codes from the reference file once it is provided.
"""

import pandas as pd

# ≤ 20 series → hardcode here (codes read verbatim from reference file)
COLUMN_HEADERS = {
    "codes": [
        None,
        "KOR.EQMARGINLOANCASH.B",
        "KOR.EQMARGINLOANCASHKOSPI.B",
        "KOR.EQMARGINLOANCASHKOSDAQ.B",
        "KOR.EQMARGINLOANSTOC.B",
        "KOR.EQMARGINLOANSTOCKKOSPI.B",
        "KOR.EQMARGINLOANSTOCKKOSDAQ.B",
        "KOR.EQMARGINLOANOFFE.B",
        "KOR.EQMARGINLOANCOLLAT.B",
    ],
    "descriptions": [
        None,
        "South Korean Equity: Total Margin Cash Lended",
        "South Korean Equity: KOSPI Margin Cash Lended",
        "South Korean Equity: KOSDAQ Margin Cash Lended",
        "South Korean Equity: Total Margin Stock Lended",
        "South Korean Equity: KOSPI Margin Stock Lended",
        "South Korean Equity: KOSDAQ Margin Stock Lended",
        "South Korean Equity: Total Margin Loan Offered",
        "South Korean Equity: KOSDAQ Margin Loan Collaterlized",
    ],
}


def parse_period(val) -> str:
    """Convert YYYY/MM/DD date string from KOFIA → YYYY-MM-DD."""
    if isinstance(val, str):
        return val.replace("/", "-")
    # Fallback for pandas Timestamp
    try:
        return pd.Timestamp(val).strftime("%Y-%m-%d")
    except Exception:
        return str(val)


def parse_value(raw) -> float | str:
    """Convert a raw cell value to float, or 'N.A' if missing/dash."""
    if raw is None:
        return "N.A"
    s = str(raw).strip()
    if s in ("-", "", "nan", "N/A"):
        return "N.A"
    try:
        return float(s.replace(",", ""))
    except ValueError:
        return "N.A"


def map_to_output(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    Transform the raw KOFIA DataFrame into AfricaAI 2-header-row format.

    raw_df  : pd.DataFrame(header=None) as returned by scraper.fetch_data()
    returns : pd.DataFrame with:
                row 0 = codes
                row 1 = descriptions
                row 2+ = daily data rows (ascending date order)
    """
    # Data rows start at index 4 (rows 0-3 are title/unit/headers)
    data = raw_df.iloc[4:].copy()
    data = data.reset_index(drop=True)

    rows = []
    for _, row in data.iterrows():
        period = parse_period(row[0])
        if not period or period == "None":
            continue  # skip blank rows

        values = [parse_value(row[c]) for c in range(1, 9)]
        rows.append([period] + values)

    # Sort ascending by date
    rows.sort(key=lambda r: r[0])

    # Build output DataFrame
    header_codes = COLUMN_HEADERS["codes"]
    header_descs = COLUMN_HEADERS["descriptions"]

    output_rows = [header_codes, header_descs] + rows
    out_df = pd.DataFrame(output_rows)
    return out_df


def build_metadata_rows() -> list[dict]:
    """Return list of metadata dicts for the META xlsx file."""
    meta = []
    codes = COLUMN_HEADERS["codes"][1:]
    descs = COLUMN_HEADERS["descriptions"][1:]
    for code, desc in zip(codes, descs):
        meta.append(
            {
                "CODE": code,
                "DESCRIPTION": desc,
                "FREQUENCY": "Daily",
                "UNIT": "KRW millions",
                "SOURCE_NAME": "Korea Financial Investment Association (KOFIA)",
                "SOURCE_URL": (
                    "http://freesis.kofia.or.kr/stat/FreeSIS.do"
                    "?parentDivId=MSIS10000000000000&serviceId=STATSCU0100000070"
                ),
                "DATASET": "KOFIA_MARGINDATA",
                "NEXT_RELEASE_DATE": "",
            }
        )
    return meta
