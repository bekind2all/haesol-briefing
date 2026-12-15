# 해솔메카트로닉스 업무 브리핑
# 회사 정보(엑셀) + 기술 뉴스(구글 뉴스 RSS) + 지원사업 공고(기업마당 API)
import html
import re
import time
import urllib.parse
import xml.etree.ElementTree as ET
from datetime import date, datetime
from email.utils import parsedate_to_datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import requests
import streamlit as st

DATA_FILE = Path(__file__).parent / "data" / "회사기본정보_해솔메카트로닉스_2026.xlsx"
BIZINFO_URL = "https://www.bizinfo.go.kr/uss/rss/bizinfoApi.do"
NEWS_URL = "https://news.google.com/rss/search"
KST = ZoneInfo("Asia/Seoul")  # 배포 서버는 미국 시간(UTC)이라 한국 시간으로 맞춘다
FIELD_CODES = {"전체": "", "금융": "01", "기술": "02", "인력": "03", "수출": "04",
               "내수": "05", "창업": "06", "경영": "07", "기타": "09"}

st.set_page_config(page_title="해솔메카트로닉스 업무 브리핑", page_icon="🏭", layout="wide")


# ---------- 데이터 읽기 ----------
@st.cache_data
def load_company(path: Path) -> dict:
    """엑셀의 시트를 모두 읽어 {시트이름: 표} 형태로 돌려준다."""
    sheets = pd.read_excel(path, sheet_name=None, dtype=str)
    return {name: df.fillna("").apply(lambda col: col.str.strip()) for name, df in sheets.items()}


@st.cache_data(ttl=3600, show_spinner="뉴스를 모으는 중…")
def fetch_news(query: str, days: int) -> pd.DataFrame:
    """구글 뉴스 RSS에서 검색어로 최근 기사를 가져온다."""
    q = f"{query} when:{days}d"
    url = f"{NEWS_URL}?q={urllib.parse.quote(q)}&hl=ko&gl=KR&ceid=KR:ko"
    for attempt in range(3):  # 짧은 시간에 여러 번 부르면 거절(429)될 수 있어 잠깐 쉬고 다시 시도
        res = requests.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        if res.status_code != 429:
            break
        time.sleep(2 * (attempt + 1))
    res.raise_for_status()
    rows = []
    for item in ET.fromstring(res.content).iter("item"):
        title = item.findtext("title", "")
        source = item.findtext("source", "")
        if source and title.endswith(f" - {source}"):
            title = title[: -len(source) - 3]
        try:
            published = parsedate_to_datetime(item.findtext("pubDate", "")).astimezone(KST).replace(tzinfo=None)
        except (TypeError, ValueError):
            published = None
        rows.append({"키워드": query, "제목": title, "언론사": source,
                     "게시일": published, "링크": item.findtext("link", "")})
    return pd.DataFrame(rows)


@st.cache_data(ttl=3600, show_spinner="기업마당에서 공고를 받는 중…")
def fetch_bizinfo(api_key: str, field_code: str, count: int) -> pd.DataFrame:
    """기업마당 지원사업정보 API에서 공고 목록을 가져온다."""
    params = {"crtfcKey": api_key, "dataType": "json", "searchCnt": count}
    if field_code:
        params["searchLclasId"] = field_code
    res = requests.get(BIZINFO_URL, params=params, timeout=30)
    res.raise_for_status()
    body = res.json()
    if "reqErr" in body:  # 키가 틀리면 200 응답에 오류 문구만 온다
        raise ValueError(body["reqErr"])
    items = body.get("jsonArray") or body.get("items") or []
    if isinstance(items, dict):
        items = items.get("item", [])
    return pd.DataFrame(items)


def clean_text(text: str) -> str:
    text = re.sub(r"<[^>]+>", " ", html.unescape(str(text or "")))
    return re.sub(r"\s+", " ", text).strip()


def end_date(period: str):
    """'20261201 ~ 20261231' 형태에서 마감일을 꺼낸다. 상시·예산 소진 시 등은 None."""
    found = re.findall(r"(\d{4})[-.]?(\d{2})[-.]?(\d{2})", str(period or ""))
    if len(found) >= 1:
        y, m, d = found[-1]
        try:
            return date(int(y), int(m), int(d))
        except ValueError:
            return None
    return None


# ---------- 회사 정보 ----------
data = load_company(DATA_FILE)
info = dict(zip(data["기본정보"]["항목"], data["기본정보"]["내용"]))
tasks = data["2027 추진과제"]
fin = data["재무"].copy()
for col in fin.columns[1:6]:
    fin[col] = pd.to_numeric(fin[col], errors="coerce")
company_keywords = sorted({k.strip() for ks in tasks["관련 키워드"] for k in ks.split(",") if k.strip()})
region = info.get("소재지 권역", "")

st.title(f"🏭 {info['상호']} 업무 브리핑")
st.caption(f"{info['주요 사업']} · {info['본사·공장']}")

page = st.sidebar.radio("메뉴", ["회사 개요", "기술 뉴스", "지원사업 공고"])
st.sidebar.divider()
st.sidebar.write("**우리 회사 관심 키워드**")
st.sidebar.caption(" · ".join(company_keywords))

# ---------- 1. 회사 개요 ----------
if page == "회사 개요":
    last, prev = fin.iloc[-2], fin.iloc[-3]  # 2025 확정, 2024 확정 (2026은 추정치)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("2025 매출액", f"{last['매출액(백만원)']/100:,.0f}억 원",
              f"{(last['매출액(백만원)']/prev['매출액(백만원)']-1)*100:+.1f}%")
    c2.metric("2025 수출액", f"{last['수출액(천USD)']/1000:,.2f}백만 달러")
    c3.metric("상시근로자", f"{info['상시근로자']}명")
    c4.metric("R&D 투자(2025)", f"{last['R&D투자(백만원)']/100:,.1f}억 원")

    cert = data["인증·지재권"]
    soon = pd.to_datetime(cert["만료일"], errors="coerce") <= pd.Timestamp(datetime.now(KST).date()) + pd.Timedelta(days=90)
    for _, row in cert[soon].iterrows():
        st.warning(f"⚠️ {row['명칭']} 만료일 {row['만료일']} — 상태: {row['상태']}")

    tab1, tab2, tab3, tab4 = st.tabs(["기본 정보", "제품·거래처", "인증·지재권", "2027 추진과제"])
    with tab1:
        left, right = st.columns(2)
        left.dataframe(data["기본정보"], hide_index=True, width="stretch")
        right.write("**연도별 매출액(백만원)**")
        right.bar_chart(fin.set_index("연도")["매출액(백만원)"])
        right.caption("2026년은 11월 누계 기준 추정치")
    with tab2:
        st.dataframe(data["주요제품"], hide_index=True, width="stretch")
        st.dataframe(data["주요거래처"], hide_index=True, width="stretch")
    with tab3:
        st.dataframe(cert, hide_index=True, width="stretch")
    with tab4:
        st.dataframe(tasks, hide_index=True, width="stretch")

# ---------- 2. 기술 뉴스 ----------
elif page == "기술 뉴스":
    st.subheader("📰 우리 회사 과제와 관련된 최근 기술 뉴스")
    default_kw = ["2차전지 장비", "스마트공장", "AI 비전검사", "수출바우처", "중소기업 채용 지원"]
    col1, col2 = st.columns([3, 1])
    chosen = col1.multiselect("검색 키워드", sorted(set(default_kw + company_keywords)), default=default_kw)
    extra = col1.text_input("직접 추가할 키워드(쉼표로 구분)", placeholder="예: 물류자동화, 중대재해")
    days = col2.selectbox("기간", [3, 7, 14, 30], index=1, format_func=lambda d: f"최근 {d}일")
    queries = chosen + [k.strip() for k in extra.split(",") if k.strip()]

    frames, failed = [], []
    for q in queries:
        try:
            frames.append(fetch_news(q, days))
        except Exception as e:  # 한 키워드가 실패해도 나머지는 보여 준다
            failed.append(f"{q}({e.__class__.__name__})")
    if failed:
        st.warning("가져오지 못한 키워드: " + ", ".join(failed))
    news = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    if news.empty:
        st.info("조건에 맞는 기사가 없습니다. 키워드나 기간을 바꿔 보세요.")
    else:
        news = (news.sort_values("게시일", ascending=False)
                    .drop_duplicates("제목")
                    .reset_index(drop=True))
        st.caption(f"기사 {len(news)}건 · 같은 제목은 하나로 합침 · 1시간마다 새로 받음")
        st.dataframe(
            news[["게시일", "키워드", "제목", "언론사", "링크"]], hide_index=True, width="stretch",
            column_config={"링크": st.column_config.LinkColumn("원문", display_text="열기"),
                           "게시일": st.column_config.DatetimeColumn(format="MM-DD HH:mm")})

# ---------- 3. 지원사업 공고 ----------
else:
    st.subheader("📋 기업마당 지원사업 공고 — 우리 회사에 맞는 순서로")
    try:
        api_key = st.secrets["BIZINFO_API_KEY"]
    except Exception:  # secrets.toml 파일 자체가 없을 때도 여기로 온다
        api_key = ""
    if not api_key:
        st.error("기업마당 인증키가 없습니다. `.streamlit/secrets.toml` 파일(배포 후에는 Streamlit Cloud의 Secrets)에 "
                 '`BIZINFO_API_KEY = "발급받은 키"` 한 줄을 넣어 주세요.')
        st.stop()

    c1, c2, c3 = st.columns([1, 1, 2])
    field = c1.selectbox("지원 분야", list(FIELD_CODES))
    only_open = c2.toggle("접수 중인 공고만", value=True)
    only_region = c2.toggle(f"{region}·전국 공고만", value=True)
    word = c3.text_input("공고명·내용 검색", placeholder="예: 스마트공장")

    try:
        raw = fetch_bizinfo(api_key, FIELD_CODES[field], 500)
    except ValueError as e:
        st.error(f"기업마당이 요청을 거절했습니다: {e} — 인증키를 다시 확인해 주세요.")
        st.stop()
    except requests.RequestException as e:
        st.error(f"기업마당 서버에 연결하지 못했습니다({e.__class__.__name__}). 잠시 후 다시 시도해 주세요.")
        st.stop()
    if raw.empty:
        st.info("받아온 공고가 없습니다.")
        st.stop()

    def col(name):
        return raw[name].map(clean_text) if name in raw else ""

    df = pd.DataFrame({
        "공고명": col("pblancNm"), "소관기관": col("jrsdInsttNm"), "수행기관": col("excInsttNm"),
        "분야": col("pldirSportRealmLclasCodeNm"), "신청기간": col("reqstBeginEndDe"),
        "대상": col("trgetNm"), "개요": col("bsnsSumryCn"), "해시태그": col("hashtags"),
        "등록일": col("creatPnttm").str[:10], "링크": col("pblancUrl"),
    })
    # 공고명 앞의 [경기], [부산] 같은 표시로 지역을 판단한다. 표시가 없으면 전국 공고로 본다.
    df["지역"] = df["공고명"].str.extract(r"^\[([^\]]+)\]", expand=False).fillna("전국")
    df["마감일"] = df["신청기간"].map(end_date)
    today = datetime.now(KST).date()
    df["D-day"] = df["마감일"].map(lambda d: (d - today).days if d else None)

    # 우리 회사와 얼마나 맞는지 점수 매기기: 과제 키워드가 공고명·개요·해시태그에 나오면 가점
    haystack = (df["공고명"] + " " + df["개요"] + " " + df["해시태그"]).str.replace(" ", "")
    def matched(text):
        return [k for k in company_keywords if k.replace(" ", "") in text]
    df["맞는 키워드"] = haystack.map(matched)
    df["적합도"] = df["맞는 키워드"].map(len) * 10
    df.loc[df["지역"] == region, "적합도"] += 5                            # 우리 지역 공고
    df.loc[df["대상"].str.contains("중소기업", na=False), "적합도"] += 3   # 중소기업 대상

    if only_open:
        df = df[df["D-day"].isna() | (df["D-day"] >= 0)]
    if only_region:
        df = df[df["지역"].isin([region, "전국"])]
    if word:
        df = df[(df["공고명"] + df["개요"]).str.contains(word, case=False, regex=False)]
    df = df.sort_values(["적합도", "D-day"], ascending=[False, True], na_position="last")

    m1, m2, m3 = st.columns(3)
    m1.metric("표시 공고", f"{len(df)}건")
    m2.metric("우리 회사 키워드가 맞는 공고", f"{(df['적합도'] >= 10).sum()}건")
    m3.metric("7일 안에 마감", f"{df['D-day'].between(0, 7).sum()}건")

    view = df.assign(**{"맞는 키워드": df["맞는 키워드"].map(", ".join)})
    st.dataframe(
        view[["적합도", "D-day", "지역", "공고명", "분야", "소관기관", "신청기간", "맞는 키워드", "링크"]],
        hide_index=True, width="stretch",
        column_config={"링크": st.column_config.LinkColumn("공고", display_text="열기"),
                       "적합도": st.column_config.ProgressColumn(min_value=0, max_value=40, format="%d"),
                       "D-day": st.column_config.NumberColumn(format="D-%d")})

    st.write("**상위 공고 개요**")
    for _, row in df.head(5).iterrows():
        with st.expander(f"{row['공고명']}  ·  {row['신청기간']}"):
            st.write(row["개요"] or "(개요 없음)")
            st.caption(f"{row['소관기관']} / {row['수행기관']} · 대상: {row['대상']} · 맞는 키워드: {', '.join(row['맞는 키워드']) or '-'}")
            st.link_button("기업마당에서 보기", row["링크"])
    st.caption(f"출처: 기업마당 지원사업정보 API · 받은 시각 기준 1시간 동안 같은 결과를 씁니다 · 오늘 {today:%Y-%m-%d}")
