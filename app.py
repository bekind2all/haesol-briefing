# 기업 업무 브리핑
# 회사 개요(엑셀 또는 회사명 검색) + 기술 뉴스(구글 뉴스 RSS) + 지원사업 공고(기업마당 API)
import html
import json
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

CLAUDE_MODEL = "claude-opus-5-5"
REGIONS = ["서울", "부산", "대구", "인천", "광주", "대전", "울산", "세종", "경기",
           "강원", "충북", "충남", "전북", "전남", "경북", "경남", "제주"]
COMMON_KEYWORDS = ["스마트공장", "수출바우처", "중소기업 채용 지원"]
# 업종 이름에 아래 단어가 들어 있으면 오른쪽 키워드를 뉴스·공고 검색에 쓴다 (AI 키가 없을 때)
INDUSTRY_KEYWORDS = {
    ("기계", "장비", "설비", "자동화", "로봇"): ["산업용 로봇", "공장 자동화", "AI 비전검사", "설비 예지보전"],
    ("자동차", "부품", "모빌리티"): ["자동차부품", "전기차 부품", "미래차 전환", "IATF 16949"],
    ("전자", "반도체", "디스플레이", "PCB"): ["반도체 소부장", "전자부품", "소재부품장비"],
    ("2차전지", "배터리", "이차전지"): ["2차전지 장비", "배터리 소재", "전고체 배터리"],
    ("화학", "소재", "플라스틱", "고무", "필름"): ["화학소재", "친환경 소재", "화평법"],
    ("금속", "가공", "주조", "금형", "용접", "도금"): ["뿌리산업", "금형", "열처리", "탄소중립"],
    ("식품", "음료", "농식품", "제과"): ["식품 제조", "HACCP", "K-푸드 수출", "식품 포장"],
    ("바이오", "의료", "제약", "헬스"): ["의료기기 인허가", "바이오 헬스", "디지털 헬스케어"],
    ("섬유", "의류", "패션"): ["섬유 산업", "리사이클 소재", "패션 수출"],
    ("소프트웨어", "IT", "플랫폼", "SaaS", "AI", "인공지능"): ["AI 바우처", "클라우드 바우처", "SaaS", "데이터 바우처"],
    ("물류", "유통", "운송", "창고"): ["스마트 물류", "물류 자동화", "온라인 수출"],
    ("건설", "건축", "인테리어"): ["스마트 건설", "중대재해처벌법", "모듈러 건축"],
    ("에너지", "환경", "태양광", "수소", "폐기물"): ["탄소중립", "수소 산업", "재생에너지", "ESG"],
}

st.set_page_config(page_title="기업 업무 브리핑", page_icon="🏭", layout="wide")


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


def keywords_for(industry: str) -> list:
    """업종 이름으로 검색 키워드를 고른다. 맞는 게 없으면 업종 이름 자체를 키워드로 쓴다."""
    found = []
    for words, kws in INDUSTRY_KEYWORDS.items():
        if any(w.lower() in industry.lower() for w in words):
            found += kws
    found = found or [k.strip() for k in re.split(r"[,·/]", industry) if k.strip()]
    return list(dict.fromkeys(found + COMMON_KEYWORDS))


def get_secret(name: str) -> str:
    try:
        return st.secrets[name]
    except Exception:  # secrets.toml 파일이 없거나 이름이 없을 때
        return ""


@st.cache_data(ttl=86400, show_spinner=False)
def ai_briefing(api_key: str, name: str, industry: str, region: str) -> dict:
    """Claude가 웹 검색으로 회사를 조사해 개요와 검색 키워드를 만든다. 같은 입력은 하루 동안 다시 부르지 않는다."""
    import anthropic  # AI 키가 있을 때만 필요

    client = anthropic.Anthropic(api_key=api_key)
    prompt = f"""다음 회사를 웹에서 검색해 중소기업 지원 담당자가 읽을 회사 브리핑을 한국어로 써 주세요.
회사명: {name}
업종(입력값): {industry}
소재지(입력값, 비어 있으면 모름): {region or "모름"}

브리핑은 마크다운으로, 아래 순서를 지켜 주세요.
### 한 줄 요약
### 회사 개요 (설립, 소재지, 대표 제품·서비스, 규모 — 확인된 것만)
### 최근 동향 (최근 1년 기사·공시 중심, 날짜 표기)
### 지원사업 관점에서 볼 점 (이 회사가 관심 가질 정부 지원 분야)

같은 이름의 회사가 여럿이면 입력한 업종에 맞는 회사를 고르고, 확실하지 않으면 그렇다고 적어 주세요.
검색으로 확인하지 못한 내용은 지어내지 말고 "확인 안 됨"이라고 적어 주세요.

브리핑 맨 끝에 아래 형식의 JSON을 ```json 코드블록 하나로 붙여 주세요.
{{"region": "17개 시·도 중 하나(서울, 경기 등) 또는 빈 문자열",
  "keywords": ["뉴스·지원사업 검색에 쓸 짧은 키워드 6~10개 (예: 2차전지 장비, 스마트공장)"]}}"""
    messages = [{"role": "user", "content": prompt}]
    for _ in range(3):  # 검색이 길어지면 중간에 멈춤(pause_turn) 상태로 올 수 있어 이어서 부른다
        with client.beta.messages.stream(
            model=CLAUDE_MODEL,
            max_tokens=16000,
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",  # 안전 정책으로 거절되면 다른 모델이 이어서 답한다
            output_config={"effort": "medium"},
            tools=[{"type": "web_search_20260318", "name": "web_search", "max_uses": 5}],
            messages=messages,
        ) as stream:
            msg = stream.get_final_message()
        if msg.stop_reason != "pause_turn":
            break
        messages = messages + [{"role": "assistant", "content": msg.content}]

    if msg.stop_reason == "refusal":
        raise ValueError("AI가 이 요청에 답하지 않았습니다.")
    text = "".join(b.text for b in msg.content if b.type == "text")  # 글 블록만 모은다
    sources = {}
    for b in msg.content:
        if b.type == "web_search_tool_result" and isinstance(b.content, list):
            for r in b.content:
                if getattr(r, "url", None):
                    sources[r.url] = getattr(r, "title", "") or r.url
    meta = {}
    found = re.search(r"```json\s*(\{.*?\})\s*```", text, re.S)
    if found:
        try:
            meta = json.loads(found.group(1))
        except json.JSONDecodeError:
            meta = {}
        text = text[: found.start()].rstrip()
    return {"overview": text, "sources": sources,
            "region": meta.get("region", "") if meta.get("region", "") in REGIONS else "",
            "keywords": [str(k).strip() for k in meta.get("keywords", []) if str(k).strip()]}


# ---------- 회사 정보 ----------
data = load_company(DATA_FILE)
info = dict(zip(data["기본정보"]["항목"], data["기본정보"]["내용"]))
tasks = data["2027 추진과제"]
fin = data["재무"].copy()
for col in fin.columns[1:6]:
    fin[col] = pd.to_numeric(fin[col], errors="coerce")
default_profile = {
    "source": "엑셀", "name": info["상호"], "industry": info.get("주요 사업", ""),
    "region": info.get("소재지 권역", ""),
    "keywords": sorted({k.strip() for ks in tasks["관련 키워드"] for k in ks.split(",") if k.strip()}),
}
if "profile" not in st.session_state:  # 처음 열면 엑셀에 있는 기본 회사로 시작
    st.session_state.profile = default_profile
profile = st.session_state.profile
company_keywords = profile["keywords"]
region = profile["region"]

st.title(f"🏭 {profile['name']} 업무 브리핑")
st.caption(f"{profile['industry']} · {region or '지역 모름'}")

page = st.sidebar.radio("메뉴", ["회사 개요", "기술 뉴스", "지원사업 공고"])
st.sidebar.divider()
st.sidebar.write(f"**지금 보는 회사:** {profile['name']}")
st.sidebar.write("**관심 키워드**")
st.sidebar.caption(" · ".join(company_keywords))

# ---------- 1. 회사 개요 ----------
if page == "회사 개요":
    anthropic_key = get_secret("ANTHROPIC_API_KEY")
    with st.form("company_form"):
        st.write("**다른 회사 브리핑 만들기** — 회사명과 업종을 넣으면 검색해서 개요를 만들고, 뉴스·공고 화면도 그 회사 기준으로 바뀝니다.")
        f1, f2, f3 = st.columns([2, 2, 1])
        in_name = f1.text_input("회사명", placeholder="예: 한빛정밀")
        in_industry = f2.text_input("업종", placeholder="예: 자동차부품 금형, 식품 제조")
        in_region = f3.selectbox("소재지", ["모름"] + REGIONS)
        b1, b2 = st.columns([1, 5])
        submitted = b1.form_submit_button("브리핑 만들기", type="primary")
        reset = b2.form_submit_button(f"기본 회사({default_profile['name']})로 돌아가기")
        st.caption("AI 개요: " + ("켜짐 (Claude 웹 검색)" if anthropic_key else
                   "꺼짐 — Secrets에 ANTHROPIC_API_KEY를 넣으면 켜집니다. 지금은 뉴스 검색 결과만 보여 줍니다."))
    if reset:
        st.session_state.profile = default_profile
        st.rerun()
    if submitted:
        if not in_name.strip() or not in_industry.strip():
            st.error("회사명과 업종을 모두 넣어 주세요.")
        else:
            new = {"source": "검색", "name": in_name.strip(), "industry": in_industry.strip(),
                   "region": "" if in_region == "모름" else in_region,
                   "keywords": keywords_for(in_industry.strip()), "overview": "", "sources": {}, "ai_error": ""}
            if anthropic_key:
                with st.spinner("Claude가 웹에서 회사를 찾아 개요를 쓰는 중… (30초~2분)"):
                    try:
                        ai = ai_briefing(anthropic_key, new["name"], new["industry"], new["region"])
                        new["overview"], new["sources"] = ai["overview"], ai["sources"]
                        new["region"] = new["region"] or ai["region"]
                        new["keywords"] = list(dict.fromkeys(ai["keywords"] + COMMON_KEYWORDS)) or new["keywords"]
                    except Exception as e:  # AI가 실패해도 뉴스 검색으로는 계속 보여 준다
                        new["ai_error"] = f"{e.__class__.__name__}: {e}"
            st.session_state.profile = new
            st.rerun()

if page == "회사 개요" and profile["source"] == "검색":
    if profile.get("ai_error"):
        st.warning(f"AI 개요를 만들지 못해 뉴스 검색 결과만 보여 드립니다. ({profile['ai_error'][:200]})")
    if profile.get("overview"):
        st.markdown(profile["overview"])
        if profile["sources"]:
            with st.expander(f"AI가 참고한 웹 페이지 {len(profile['sources'])}곳"):
                for url, title in profile["sources"].items():
                    st.markdown(f"- [{title}]({url})")
        st.caption("AI가 웹 검색으로 정리한 내용입니다. 중요한 숫자·사실은 출처를 열어 확인하세요.")
    st.write(f"**검색 키워드** (기술 뉴스·지원사업 공고 화면에 그대로 쓰입니다): {' · '.join(company_keywords)}")

    st.write(f"**'{profile['name']}' 관련 최근 기사**")
    try:
        mentions = fetch_news(f'"{profile["name"]}"', 365)
    except Exception as e:
        mentions = pd.DataFrame()
        st.warning(f"기사를 가져오지 못했습니다({e.__class__.__name__}). 잠시 후 다시 시도해 주세요.")
    if mentions.empty:
        st.info("이 회사명으로 나온 최근 1년 기사가 없습니다. 정식 상호(예: 주식회사 빼고)로 다시 넣어 보세요.")
    else:
        mentions = mentions.sort_values("게시일", ascending=False).drop_duplicates("제목").head(30)
        st.caption(f"최근 1년 기사 {len(mentions)}건 (최대 30건) · 이름이 같은 다른 회사 기사가 섞일 수 있습니다")
        st.dataframe(
            mentions[["게시일", "제목", "언론사", "링크"]], hide_index=True, width="stretch",
            column_config={"링크": st.column_config.LinkColumn("원문", display_text="열기"),
                           "게시일": st.column_config.DatetimeColumn(format="YYYY-MM-DD")})

elif page == "회사 개요":
    st.divider()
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
    st.subheader(f"📰 {profile['name']} 관련 최근 기술 뉴스")
    if profile["source"] == "엑셀":
        default_kw = ["2차전지 장비", "스마트공장", "AI 비전검사", "수출바우처", "중소기업 채용 지원"]
    else:
        default_kw = company_keywords[:6]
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
    api_key = get_secret("BIZINFO_API_KEY")
    if not api_key:
        st.error("기업마당 인증키가 없습니다. `.streamlit/secrets.toml` 파일(배포 후에는 Streamlit Cloud의 Secrets)에 "
                 '`BIZINFO_API_KEY = "발급받은 키"` 한 줄을 넣어 주세요.')
        st.stop()

    c1, c2, c3 = st.columns([1, 1, 2])
    field = c1.selectbox("지원 분야", list(FIELD_CODES))
    only_open = c2.toggle("접수 중인 공고만", value=True)
    only_region = c2.toggle(f"{region}·전국 공고만", value=True) if region else False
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
    if region:
        df.loc[df["지역"] == region, "적합도"] += 5                        # 우리 지역 공고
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
