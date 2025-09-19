import streamlit as st
import pandas as pd
import numpy as np
import sqlite3
import io
from datetime import datetime
from typing import Optional, Tuple, List

# ============================
# App Constants & Utilities
# ============================
APP_TITLE = "A–B 대조 자동화 (아이디 기준)"
DB_PATH = "ab_compare.db"  # SQLite 파일로 영구 저장

# 한국어/영어 혼용 컬럼명 매핑 (필요시 추가)
COLUMN_ALIASES = {
    "id": ["id", "아이디", "ID", "Id", "user_id", "회원ID", "계정", "账号", "帳號"],
    "name": ["이름", "name", "성명", "姓名"],
    "contact": ["연락처", "contact", "전화", "전화번호", "mobile", "휴대폰", "핸드폰", "전화 번호", "联系电话"],
    "address": ["주소", "address", "주소지", "住址", "地址"],
    "purchase_date": ["구매일자", "purchase_date", "구매일", "주문일", "order_date", "결제일", "购买日期"]
}

@st.cache_data(show_spinner=False)
def load_excel(file) -> pd.DataFrame:
    """
    엑셀(xlsx/xls)과 CSV 모두 지원.
    CSV는 인코딩(utf-8, utf-8-sig, cp949, euc-kr, latin1)과 구분자 자동 추측.
    """
    name = getattr(file, "name", "") or ""
    # 1) 확장자가 엑셀일 때
    if name.lower().endswith((".xlsx", ".xls")):
        file.seek(0)
        return pd.read_excel(file)

    # 2) 그 외는 CSV로 시도 (여러 인코딩/구분자 후보)
    encodings = ["utf-8", "utf-8-sig", "cp949", "euc-kr", "latin1"]
    for enc in encodings:
        try:
            file.seek(0)
            # sep=None + engine='python' => 구분자 자동 추정(콤마/탭/세미콜론 등)
            return pd.read_csv(file, encoding=enc, sep=None, engine="python")
        except Exception:
            continue

    # 3) 최후의 보루: cp949 고정 + 손상 문자는 치환
    file.seek(0)
    return pd.read_csv(file, encoding="cp949", sep=",", engine="python", errors="replace")



def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def find_col(df: pd.DataFrame, key: str) -> Optional[str]:
    """Return first matching column name for the alias key (e.g., 'id', 'name')."""
    candidates = set([c.lower().replace(" ", "") for c in df.columns])
    for alias in COLUMN_ALIASES.get(key, []):
        a = alias.lower().replace(" ", "")
        for c in df.columns:
            if c.lower().replace(" ", "") == a:
                return c
        # partial include (last resort)
        for c in df.columns:
            if a in c.lower().replace(" ", ""):
                return c
    # heuristic for id
    if key == "id":
        for c in df.columns:
            if "id" == c.lower().strip():
                return c
    return None


def clean_id_series(s: pd.Series) -> pd.Series:
    return (
        s.astype(str)
         .str.strip()
         .str.replace("\u3000", " ")
         .str.replace("\xa0", " ")
         .str.lower()
    )


def parse_date_safe(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s, errors="coerce")

# ============================
# Database (SQLite) Layer
# ============================

def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def init_db():
    with get_conn() as conn:
        cur = conn.cursor()
        # B 마스터: 항상 최신 상태 유지 (업서트)
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS b_master (
                id TEXT PRIMARY KEY,
                name TEXT,
                contact TEXT,
                address TEXT,
                last_purchase_date TEXT,
                updated_ts TEXT NOT NULL
            )
            """
        )
        # 런 이력: 각 A 파일 처리 시 기록
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS runs (
                run_id INTEGER PRIMARY KEY AUTOINCREMENT,
                run_ts TEXT NOT NULL,
                a_filename TEXT,
                note TEXT
            )
            """
        )
        # A – B 차집합 결과 (그때그때 잡힌 사람 목록)
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS findings (
                run_id INTEGER NOT NULL,
                id TEXT NOT NULL,
                name TEXT,
                contact TEXT,
                address TEXT,
                purchase_date TEXT,
                a_filename TEXT,
                first_seen_run_id INTEGER NOT NULL,
                is_repeat INTEGER NOT NULL DEFAULT 0,
                PRIMARY KEY (run_id, id)
            )
            """
        )
        # 처음 걸린 적 있는 id 카탈로그 (재검출 여부 판단)
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS seen_ids (
                id TEXT PRIMARY KEY,
                first_seen_run_id INTEGER NOT NULL
            )
            """
        )
        conn.commit()


def upsert_b_master(df_b: pd.DataFrame, id_col: str, name_col: Optional[str], contact_col: Optional[str], address_col: Optional[str], purchase_col: Optional[str]):
    now = datetime.utcnow().isoformat()
    with get_conn() as conn:
        cur = conn.cursor()
        for _, row in df_b.iterrows():
            _id = row[id_col]
            if pd.isna(_id):
                continue
            _id = str(_id).strip().lower()
            name = str(row[name_col]).strip() if name_col and not pd.isna(row[name_col]) else None
            contact = str(row[contact_col]).strip() if contact_col and not pd.isna(row[contact_col]) else None
            address = str(row[address_col]).strip() if address_col and not pd.isna(row[address_col]) else None
            last_purchase_date = None
            if purchase_col and not pd.isna(row[purchase_col]):
                try:
                    last_purchase_date = pd.to_datetime(row[purchase_col]).date().isoformat()
                except Exception:
                    last_purchase_date = str(row[purchase_col])
            cur.execute(
                """
                INSERT INTO b_master(id, name, contact, address, last_purchase_date, updated_ts)
                VALUES(?,?,?,?,?,?)
                ON CONFLICT(id) DO UPDATE SET
                    name=COALESCE(excluded.name, b_master.name),
                    contact=COALESCE(excluded.contact, b_master.contact),
                    address=COALESCE(excluded.address, b_master.address),
                    last_purchase_date=COALESCE(excluded.last_purchase_date, b_master.last_purchase_date),
                    updated_ts=excluded.updated_ts
                """,
                (_id, name, contact, address, last_purchase_date, now)
            )
        conn.commit()


def start_run(a_filename: str, note: str = "") -> int:
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("INSERT INTO runs(run_ts, a_filename, note) VALUES(?,?,?)", (datetime.utcnow().isoformat(), a_filename, note))
        conn.commit()
        return cur.lastrowid


def save_findings(run_id: int, df_found: pd.DataFrame, id_col: str, name_col: Optional[str], contact_col: Optional[str], address_col: Optional[str], purchase_col: Optional[str], a_filename: str):
    with get_conn() as conn:
        cur = conn.cursor()
        for _, row in df_found.iterrows():
            _id = str(row[id_col]).strip().lower()
            name = str(row[name_col]).strip() if name_col and not pd.isna(row[name_col]) else None
            contact = str(row[contact_col]).strip() if contact_col and not pd.isna(row[contact_col]) else None
            address = str(row[address_col]).strip() if address_col and not pd.isna(row[address_col]) else None
            purchase_date = None
            if purchase_col and not pd.isna(row[purchase_col]):
                try:
                    purchase_date = pd.to_datetime(row[purchase_col]).date().isoformat()
                except Exception:
                    purchase_date = str(row[purchase_col])

            # 재검출 여부 판단
            cur.execute("SELECT first_seen_run_id FROM seen_ids WHERE id=?", (_id,))
            prev = cur.fetchone()
            if prev is None:
                first_seen_run_id = run_id
                is_repeat = 0
                # seen_ids 등록
                cur.execute("INSERT OR IGNORE INTO seen_ids(id, first_seen_run_id) VALUES(?,?)", (_id, first_seen_run_id))
            else:
                first_seen_run_id = prev[0]
                is_repeat = 1

            cur.execute(
                """
                INSERT OR REPLACE INTO findings(run_id, id, name, contact, address, purchase_date, a_filename, first_seen_run_id, is_repeat)
                VALUES(?,?,?,?,?,?,?,?,?)
                """,
                (run_id, _id, name, contact, address, purchase_date, a_filename, first_seen_run_id, is_repeat)
            )
        conn.commit()


def query_run_summary(run_id: int) -> pd.DataFrame:
    with get_conn() as conn:
        return pd.read_sql_query(
            "SELECT id, name, contact, address, purchase_date, is_repeat, first_seen_run_id FROM findings WHERE run_id=? ORDER BY is_repeat, id",
            conn,
            params=(run_id,)
        )


def export_all_findings() -> pd.DataFrame:
    with get_conn() as conn:
        return pd.read_sql_query(
            """
            SELECT f.run_id, r.run_ts, f.id, f.name, f.contact, f.address, f.purchase_date, f.is_repeat, f.first_seen_run_id, f.a_filename
            FROM findings f JOIN runs r ON f.run_id = r.run_id
            ORDER BY f.run_id DESC, f.is_repeat, f.id
            """,
            conn,
        )


def b_master_overview() -> pd.DataFrame:
    with get_conn() as conn:
        return pd.read_sql_query("SELECT id, name, contact, address, last_purchase_date, updated_ts FROM b_master ORDER BY updated_ts DESC", conn)

# ============================
# Core Logic: Compare A vs B
# ============================

def prepare_df(df: pd.DataFrame) -> pd.DataFrame:
    df = normalize_columns(df)
    return df


def detect_id_col(df: pd.DataFrame) -> Optional[str]:
    c = find_col(df, "id")
    if c is None:
        # fallback: if a single column contains 'id' substring
        for col in df.columns:
            if "id" in col.lower():
                return col
    return c


def compare_a_minus_b(df_a: pd.DataFrame, df_b: Optional[pd.DataFrame], id_col_a: str, id_col_b: Optional[str]) -> pd.DataFrame:
    a_ids = clean_id_series(df_a[id_col_a]).dropna()
    df_a = df_a.copy()
    df_a[id_col_a] = a_ids

    if df_b is not None and id_col_b is not None:
        b_ids = set(clean_id_series(df_b[id_col_b]).dropna().tolist())
    else:
        # DB에 저장된 b_master 기준으로 대조
        with get_conn() as conn:
            b_df = pd.read_sql_query("SELECT id FROM b_master", conn)
        b_ids = set(b_df["id"].astype(str).str.strip().str.lower().tolist())

    mask = ~df_a[id_col_a].isin(b_ids)
    return df_a.loc[mask].reset_index(drop=True)

# ============================
# Streamlit UI
# ============================

def main():
    st.set_page_config(page_title=APP_TITLE, layout="wide")
    st.title(APP_TITLE)
    st.caption("엑셀 A vs B: B에 없는 A의 아이디만 자동 추출 + 영구 이력관리")

    init_db()

    with st.sidebar:
        st.header("① B 마스터 업데이트")
        st.write("B 파일(이름/아이디/구매일자 등)을 업로드하면 DB의 b_master가 최신으로 갱신됩니다. 이후 A만 올려도 자동 대조됩니다.")
        b_file = st.file_uploader("B 파일 업로드 (xlsx/csv)", type=["xlsx", "xls", "csv"], key="b")
        if b_file is not None:
            df_b = prepare_df(load_excel(b_file))
            st.write("미리보기:")
            st.dataframe(df_b.head(20), use_container_width=True)
            # ID 컬럼 감지 및 선택
            id_col_b_auto = detect_id_col(df_b)
            id_col_b = st.selectbox("B의 아이디 컬럼", options=df_b.columns.tolist(), index=(df_b.columns.tolist().index(id_col_b_auto) if id_col_b_auto in df_b.columns else 0))
            name_col_b = st.selectbox("B의 이름 컬럼(선택)", options=[None] + df_b.columns.tolist(), index=0)
            contact_col_b = st.selectbox("B의 연락처 컬럼(선택)", options=[None] + df_b.columns.tolist(), index=0)
            address_col_b = st.selectbox("B의 주소 컬럼(선택)", options=[None] + df_b.columns.tolist(), index=0)
            purchase_col_b = st.selectbox("B의 구매일자 컬럼(선택)", options=[None] + df_b.columns.tolist(), index=0)

            if st.button("B 마스터 갱신 (업서트)"):
                upsert_b_master(df_b, id_col=id_col_b, name_col=name_col_b, contact_col=contact_col_b, address_col=address_col_b, purchase_col=purchase_col_b)
                st.success("B 마스터가 갱신되었습니다.")

        st.divider()
        st.header("② 이력 / 내보내기")
        if st.button("전체 결과 CSV 내려받기"):
            df_all = export_all_findings()
            csv = df_all.to_csv(index=False).encode("utf-8-sig")
            st.download_button("다운로드 — findings_all.csv", data=csv, file_name="findings_all.csv", mime="text/csv")

        st.divider()
        st.header("③ B 마스터 현황")
        bm = b_master_overview()
        st.metric("B 마스터 등록 수", len(bm))
        st.dataframe(bm.head(50), use_container_width=True)

    # Main area: A 업로드 -> 비교 -> 저장
    st.header("A 파일 업로드 및 대조")
    a_file = st.file_uploader("A 파일 업로드 (xlsx/csv)", type=["xlsx", "xls", "csv"], key="a")
    note = st.text_input("비고 (선택): 이 런에 대한 메모")

    if a_file is not None:
        df_a = prepare_df(load_excel(a_file))
        st.write("미리보기:")
        st.dataframe(df_a.head(20), use_container_width=True)

        # 후보 컬럼 자동 감지
        id_col_a_auto = detect_id_col(df_a)
        name_col_a_auto = find_col(df_a, "name")
        contact_col_a_auto = find_col(df_a, "contact")
        address_col_a_auto = find_col(df_a, "address")
        purchase_col_a_auto = find_col(df_a, "purchase_date")

        id_col_a = st.selectbox("A의 아이디 컬럼(필수)", options=df_a.columns.tolist(), index=(df_a.columns.tolist().index(id_col_a_auto) if id_col_a_auto in df_a.columns else 0))
        name_col_a = st.selectbox("A의 이름 컬럼(선택)", options=[None] + df_a.columns.tolist(), index=(0 if name_col_a_auto is None else df_a.columns.tolist().index(name_col_a_auto)+1))
        contact_col_a = st.selectbox("A의 연락처 컬럼(선택)", options=[None] + df_a.columns.tolist(), index=(0 if contact_col_a_auto is None else df_a.columns.tolist().index(contact_col_a_auto)+1))
        address_col_a = st.selectbox("A의 주소 컬럼(선택)", options=[None] + df_a.columns.tolist(), index=(0 if address_col_a_auto is None else df_a.columns.tolist().index(address_col_a_auto)+1))
        purchase_col_a = st.selectbox("A의 구매일자 컬럼(선택)", options=[None] + df_a.columns.tolist(), index=(0 if purchase_col_a_auto is None else df_a.columns.tolist().index(purchase_col_a_auto)+1))

        st.markdown(
            """
            **동작 설명**  
            1) B 마스터가 이미 업데이트되어 있으면 이를 기준으로 A를 대조합니다.  
            2) (선택) 아래에서 별도의 B 파일을 함께 올리면 그 B로 대조하되, DB의 B 마스터는 변경하지 않습니다.  
            """
        )

        b_temp = st.file_uploader("(선택) 이번 런에서만 사용할 B 파일 업로드", type=["xlsx", "xls", "csv"], key="b_temp")
        df_b_temp = None
        id_col_b_temp = None
        if b_temp is not None:
            df_b_temp = prepare_df(load_excel(b_temp))
            st.write("임시 B 미리보기:")
            st.dataframe(df_b_temp.head(10), use_container_width=True)
            id_col_b_temp_auto = detect_id_col(df_b_temp)
            id_col_b_temp = st.selectbox("임시 B의 아이디 컬럼", options=df_b_temp.columns.tolist(), index=(df_b_temp.columns.tolist().index(id_col_b_temp_auto) if id_col_b_temp_auto in df_b_temp.columns else 0))

        if st.button("대조 실행 & 결과 저장"):
            # 대조
            df_found = compare_a_minus_b(df_a, df_b_temp, id_col_a=id_col_a, id_col_b=id_col_b_temp)

            if df_found.empty:
                st.info("B에 없는 A의 아이디가 없습니다. (차집합 결과 0)")
            else:
                # Run 기록
                run_id = start_run(a_filename=a_file.name, note=note)
                # 결과 저장 (재검출 여부 포함)
                save_findings(
                    run_id=run_id,
                    df_found=df_found,
                    id_col=id_col_a,
                    name_col=name_col_a,
                    contact_col=contact_col_a,
                    address_col=address_col_a,
                    purchase_col=purchase_col_a,
                    a_filename=a_file.name,
                )
                st.success(f"대조 완료! 이번 런 ID: {run_id}")

                # 요약 표시
                summary = query_run_summary(run_id)
                st.subheader("이번에 걸린 사람들")
                c1, c2 = st.columns(2)
                with c1:
                    st.metric("총 건수", len(summary))
                with c2:
                    st.metric("재검출(과거에 뽑힌 적 있음)", int(summary["is_repeat"].sum()))

                st.dataframe(summary, use_container_width=True)

                # 다운로드
                csv = summary.to_csv(index=False).encode("utf-8-sig")
                st.download_button("CSV 다운로드 — findings_run_%d.csv" % run_id, data=csv, file_name=f"findings_run_{run_id}.csv", mime="text/csv")

    st.divider()
    st.caption("ⓒ A–B 대조 자동화 • Streamlit + SQLite • 파일 업로드만으로 실행 • 영구 이력관리")


if __name__ == "__main__":
    main()
