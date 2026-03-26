# -*- coding: utf-8 -*-
"""
카드사 앱리뷰 리포트 자동 생성기 (Claude AI 분석 포함)
=====================================================
[사용법] python generate_report.py
[출력]  report_YYYYMMDD.html

[AI 분석 섹션]
  - Daily: 이슈 알림 (이상 징후 감지)
  - Monthly 7: 주요 이슈 (심각도 판단)
  - Monthly 9: 주요 키워드 (트렌드 + 맥락)
  - Monthly 10: 개선 제언 (우선순위 + 액션)
"""

import os, sys, re, json
import openpyxl
import requests as req
from datetime import datetime, timedelta
from collections import Counter

BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "KB_Pay_리포트_템플릿.html")
TODAY         = datetime.now()

# ── Claude API 설정 ──────────────────────────────────
# Streamlit Secrets 또는 환경변수에서 자동 로드
# 주의: 기본값에 한글 placeholder를 넣으면 HTTP 헤더 인코딩(latin-1) 오류가 발생할 수 있으므로
# 반드시 None / 빈값 처리 후, 키가 없으면 AI 분석을 건너뛴다.
try:
    import streamlit as st
    _secret_key = None
    try:
        _secret_key = st.secrets.get("ANTHROPIC_API_KEY")
    except Exception:
        _secret_key = None
    ANTHROPIC_API_KEY = _secret_key or os.environ.get("ANTHROPIC_API_KEY")
except Exception:
    ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY")

if isinstance(ANTHROPIC_API_KEY, str):
    ANTHROPIC_API_KEY = ANTHROPIC_API_KEY.strip()

if not ANTHROPIC_API_KEY:
    ANTHROPIC_API_KEY = None

APPS = [
    {"name": "KB Pay",   "app_key": "kbpay",  "color": "#F5A800"},
    {"name": "삼성카드", "app_key": "samsung", "color": "#1428A0"},
    {"name": "신한카드", "app_key": "shinhan", "color": "#0046FF"},
    {"name": "현대카드", "app_key": "hyundai", "color": "#002B5B"},
]

# ── 날짜 계산 ──────────────────────────────────────────
first_this = TODAY.replace(day=1)
first_last = (first_this - timedelta(days=1)).replace(day=1)
DATE_FROM  = (first_last - timedelta(days=1)).replace(day=1)
DATE_TO    = TODAY
DAILY_FROM = TODAY - timedelta(days=2)
DAILY_DATE = TODAY

def fmt(d):   return d.strftime("%Y.%m.%d")
def fmt_k(d): return f"{d.year}년 {d.month}월 {d.day}일 ({'월화수목금토일'[d.weekday()]})"
def parse_date(v):
    if not v: return None
    if isinstance(v, datetime): return v
    if isinstance(v, str):
        for f in ["%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d"]:
            try: return datetime.strptime(v.strip()[:10], f)
            except: pass
    return None

# ── 엑셀 로드 ──────────────────────────────────────────
def find_excel(name):
    files = sorted([f for f in os.listdir(BASE_DIR)
                    if f.startswith(f"{name}_리뷰_") and f.endswith(".xlsx")], reverse=True)
    return os.path.join(BASE_DIR, files[0]) if files else None

def load_reviews(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb["전체 통합"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[1]: continue
        dt = parse_date(row[1])
        if not dt: continue
        rows.append({
            "date":    dt,
            "score":   int(row[2]) if row[2] else 0,
            "type":    str(row[3] or ""),
            "os":      str(row[4] or ""),
            "content": str(row[8] or ""),
            "version": str(row[11] or ""),
        })
    return rows

# ── 집계 헬퍼 ──────────────────────────────────────────
def in_range(reviews, f, t):
    return [r for r in reviews if f.date() <= r["date"].date() <= t.date()]
def on_date(reviews, d):
    return [r for r in reviews if r["date"].date() == d.date()]
def avg(reviews):
    s = [r["score"] for r in reviews if r["score"]]
    return round(sum(s)/len(s), 1) if s else 0.0
def pct(a, b): return round(a/b*100) if b else 0

def daily_stats(reviews, f, t):
    result, d = {}, f
    while d.date() <= t.date():
        day = on_date(reviews, d)
        result[d.strftime("%m/%d")] = {"count": len(day), "avg": avg(day)}
        d += timedelta(days=1)
    return result

# ── Claude API 분석 ────────────────────────────────────
def call_claude(prompt, max_tokens=600):
    """Claude API 호출 - UTF-8 JSON 본문 + 안전한 헤더 처리"""
    import urllib.request, urllib.error, ssl, json as _json

    if not ANTHROPIC_API_KEY:
        print("  ⚠ Claude API 키가 없어 AI 분석을 건너뜁니다. (ANTHROPIC_API_KEY 미설정)")
        return None

    try:
        payload = _json.dumps({
            "model": "claude-sonnet-4-20250514",
            "max_tokens": max_tokens,
            "messages": [{"role": "user", "content": prompt}],
        }, ensure_ascii=False).encode("utf-8")

        req_obj = urllib.request.Request(
            "https://api.anthropic.com/v1/messages",
            data=payload,
            method="POST"
        )
        req_obj.add_header("Content-Type", "application/json; charset=utf-8")
        req_obj.add_header("x-api-key", str(ANTHROPIC_API_KEY))
        req_obj.add_header("anthropic-version", "2023-06-01")

        # 회사 네트워크 환경 대응
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE

        with urllib.request.urlopen(req_obj, timeout=30, context=ctx) as resp:
            body = resp.read().decode("utf-8", errors="replace")
            data = _json.loads(body)

            for block in data.get("content", []):
                if block.get("type") == "text":
                    return block.get("text", "").strip()

    except urllib.error.HTTPError as e:
        try:
            err_body = e.read().decode("utf-8", errors="replace")
        except Exception:
            err_body = ""
        print(f"  ⚠ Claude API HTTP 오류: {e.code} {e.reason}")
        if err_body:
            print(f"    상세: {err_body[:500]}")
    except Exception as e:
        print(f"  ⚠ Claude API 오류: {e}")

    return None

def ai_daily_alert(reviews_3d, app_name):
    """Daily: 이상 징후 감지 + 이슈 알림"""
    if not reviews_3d: return None
    tod     = on_date(reviews_3d, DAILY_DATE)
    low     = [r for r in tod if r["score"] <= 2]
    tc      = Counter(r["type"] for r in reviews_3d)
    samples = [r["content"][:80] for r in low[:5] if r["content"]]

    prompt = f"""카드 앱 리뷰 데이터를 분석해서 오늘의 이슈 알림 문장을 1~2줄로 작성해주세요.

앱명: {app_name}
최근 3일 리뷰: {len(reviews_3d)}건 / 평균 별점: {avg(reviews_3d)}점
당일 1~2점 리뷰: {len(low)}건
주요 유형: {dict(tc.most_common(3))}
당일 불만 리뷰 샘플: {samples}

규칙:
- 가장 심각한 이슈 1개만 한 문장으로
- "이슈 감지:" 로 시작
- 이모지 없이 간결하게
- 예시: "이슈 감지: 결제 오류 관련 리뷰 7건 급증 — 즉시 확인 필요"
"""
    return call_claude(prompt, 150)

def ai_monthly_issues(reviews, app_name):
    """Monthly 7: 주요 이슈 AI 분석"""
    if not reviews: return None
    tc      = Counter(r["type"] for r in reviews)
    total   = len(reviews)
    monthly = {}
    for r in reviews:
        monthly.setdefault(r["date"].strftime("%Y-%m"), []).append(r)

    # 월별 트렌드 요약
    trend_summary = []
    for mk in sorted(monthly.keys()):
        mv = monthly[mk]
        trend_summary.append(f"{mk}: {len(mv)}건 평균{avg(mv)}점")

    # 유형별 대표 리뷰
    type_samples = {}
    for t, c in tc.most_common(4):
        reps = [r["content"][:60] for r in reviews if r["type"]==t and r["content"]][:2]
        type_samples[t] = {"count": c, "pct": pct(c,total), "samples": reps}

    prompt = f"""카드 앱 {app_name}의 최근 3개월 리뷰를 분석해서 주요 이슈를 JSON으로 반환하세요.

데이터:
- 총 {total}건 / 평균 {avg(reviews)}점
- 월별 추이: {', '.join(trend_summary)}
- 유형별: {json.dumps(type_samples, ensure_ascii=False)}

JSON 형식 (다른 텍스트 없이 JSON만):
{{
  "issues": [
    {{
      "title": "이슈 제목 (10자 이내)",
      "severity": "긴급|높음|중간|모니터링",
      "count": 건수,
      "trend": "급증|증가|유지|감소",
      "summary": "이슈 핵심 설명 1문장 (30자 이내)",
      "quote": "대표 리뷰 원문 (40자 이내)"
    }}
  ]
}}
최대 4개 이슈만, 심각도 높은 순으로."""

    result = call_claude(prompt, 500)
    if not result: return None
    try:
        clean = re.sub(r'^```json\s*|^```\s*|```$', '', result.strip(), flags=re.MULTILINE).strip()
        return json.loads(clean)
    except:
        return None

def ai_keywords(reviews, app_name):
    """Monthly 9: 키워드 트렌드 + 맥락 해석"""
    if not reviews: return None
    monthly = {}
    for r in reviews:
        monthly.setdefault(r["date"].strftime("%Y-%m"), []).append(r)

    month_texts = {}
    for mk in sorted(monthly.keys()):
        mv = monthly[mk]
        neg = [r["content"][:50] for r in mv if r["score"]<=2 and r["content"]][:10]
        pos = [r["content"][:50] for r in mv if r["score"]>=4 and r["content"]][:5]
        month_texts[mk] = {"neg": neg, "pos": pos, "avg": avg(mv), "count": len(mv)}

    prompt = f"""카드 앱 {app_name} 월별 리뷰에서 주요 키워드를 추출하고 JSON으로 반환하세요.

월별 데이터: {json.dumps(month_texts, ensure_ascii=False)}

JSON 형식 (JSON만):
{{
  "months": [
    {{
      "month": "YYYY-MM",
      "neg_keywords": ["키워드1", "키워드2", ...],
      "pos_keywords": ["키워드1", "키워드2", ...],
      "insight": "이 달 키워드 특징 1문장 (25자 이내)"
    }}
  ],
  "trend_insight": "3개월 키워드 변화 핵심 인사이트 1문장 (40자 이내)"
}}
불만 키워드 최대 6개, 칭찬 키워드 최대 4개."""

    result = call_claude(prompt, 500)
    if not result: return None
    try:
        clean = re.sub(r'^```json\s*|^```\s*|```$', '', result.strip(), flags=re.MULTILINE).strip()
        return json.loads(clean)
    except:
        return None

def ai_daily_issues(reviews_3d, app_name):
    """Daily 5: 이슈 알림 AI 분석 — 배지+심각도+인용구 포함 JSON"""
    if not reviews_3d: return None
    tc      = Counter(r["type"] for r in reviews_3d)
    total   = len(reviews_3d) or 1
    # 유형별 대표 리뷰
    type_data = {}
    for t, c in tc.most_common(5):
        aos = len([r for r in reviews_3d if r["type"]==t and "android" in r["os"].lower()])
        ios = len([r for r in reviews_3d if r["type"]==t and "ios" in r["os"].lower()])
        reps = sorted([r for r in reviews_3d if r["type"]==t and r["content"]],
                      key=lambda r: r["date"], reverse=True)
        quote = reps[0]["content"][:60] if reps else ""
        type_data[t] = {"count": c, "pct": pct(c, total), "aos": aos, "ios": ios, "quote": quote}

    prompt = f"""카드 앱 {app_name} 최근 3일 리뷰를 분석해서 이슈 알림을 JSON으로 반환하세요.

데이터:
- 총 {len(reviews_3d)}건 / 평균 {avg(reviews_3d)}점 / 기간: {fmt(DAILY_FROM)} ~ {fmt(DAILY_DATE)}
- 유형별: {json.dumps(type_data, ensure_ascii=False)}

JSON 형식 (JSON만):
{{
  "issues": [
    {{
      "type": "유형명",
      "badge": "반복이슈|증가추세|지속이슈|신규이슈",
      "count": 건수,
      "aos": Android건수,
      "ios": iOS건수,
      "summary": "이슈 핵심 설명 1문장 (25자 이내)",
      "quote": "대표 리뷰 원문 (50자 이내)"
    }}
  ]
}}
최대 4개, 심각한 순서로."""

    result = call_claude(prompt, 400)
    if not result: return None
    try:
        clean = re.sub(r'^```json\s*|^```\s*|```$', '', result.strip(), flags=re.MULTILINE).strip()
        return json.loads(clean)
    except:
        return None


def ai_monthly_summary(reviews, app_name):
    """Monthly 1: 핵심 요약 AI 분석 — 전체 현황 인사이트 1문단"""
    if not reviews: return None
    mr     = in_range(reviews, DATE_FROM, DATE_TO)
    total  = len(mr) or 1
    avg_a  = avg(mr)
    months = {}
    for r in mr:
        months.setdefault(r["date"].strftime("%Y-%m"), []).append(r)
    month_trend = [(mk, len(mv), avg(mv)) for mk, mv in sorted(months.items())]
    tc = Counter(r["type"] for r in mr)
    top3 = [(t, pct(c, total)) for t, c in tc.most_common(3)]
    low_pct_v = pct(len([r for r in mr if r["score"] <= 2]), total)

    prompt = f"""카드 앱 {app_name} 최근 3개월 리뷰를 분석해서 핵심 요약을 JSON으로 반환하세요.

데이터:
- 총 {total}건 / 평균 {avg_a}점 / 1~2점 비율 {low_pct_v}%
- 월별 추이: {month_trend}
- 주요 불만 유형 top3: {top3}

JSON 형식 (JSON만):
{{
  "overall": "전체 현황 핵심 문장 (30자 이내)",
  "trend": "상승|하락|유지|회복중",
  "trend_reason": "추세 원인 (25자 이내)",
  "highlight": "가장 주목할 포인트 1개 (30자 이내)",
  "risk": "주요 리스크 1개 (25자 이내)"
}}"""

    result = call_claude(prompt, 300)
    if not result: return None
    try:
        clean = re.sub(r'^```json\s*|^```\s*|```$', '', result.strip(), flags=re.MULTILINE).strip()
        return json.loads(clean)
    except:
        return None


def ai_company_comparison(all_app_data):
    """KB Pay Monthly 전용: 4개 카드사 비교 AI 분석"""
    if not all_app_data: return None

    # 각 앱 요약 데이터 구성
    summary = {}
    for app_name, reviews in all_app_data.items():
        mr   = in_range(reviews, DATE_FROM, DATE_TO)
        if not mr: continue
        tc   = Counter(r["type"] for r in mr)
        top3 = [(t, pct(c, len(mr))) for t, c in tc.most_common(3)]
        monthly = {}
        for r in mr:
            monthly.setdefault(r["date"].strftime("%Y-%m"), []).append(r)
        trend = [{"month": mk, "avg": avg(mv), "count": len(mv)}
                 for mk, mv in sorted(monthly.items())]
        summary[app_name] = {
            "total": len(mr),
            "avg":   avg(mr),
            "low_pct": pct(len([r for r in mr if r["score"]<=2]), len(mr)),
            "top_types": top3,
            "trend": trend,
        }

    prompt = f"""4개 카드사 앱의 최근 3개월 리뷰를 비교 분석해서 JSON으로 반환하세요.

데이터:
{json.dumps(summary, ensure_ascii=False)}

JSON 형식 (JSON만):
{{
  "ranking": [
    {{
      "rank": 1,
      "app": "앱명",
      "avg": 평균별점,
      "strength": "강점 (15자 이내)",
      "weakness": "약점 (15자 이내)"
    }}
  ],
  "company_issues": [
    {{
      "app": "앱명",
      "status": "위험|주의|보통|양호",
      "top_issue": "핵심 이슈 (15자 이내)",
      "trend": "악화|유지|개선",
      "action": "권고 액션 (20자 이내)"
    }}
  ],
  "insight": "4개사 전체 인사이트 1문장 (40자 이내)"
}}"""

    result = call_claude(prompt, 600)
    if not result: return None
    try:
        clean = re.sub(r'(?s)^```json\s*|^```\s*|```$', '', result.strip(), flags=re.MULTILINE).strip()
        return json.loads(clean)
    except:
        return None


def build_comparison_html(ai_result, all_app_data):
    """카드사 비교 섹션 HTML 생성"""
    APP_COLORS = {
        "KB Pay":   ("#FFF8E6","#F5A800","#7a4f00"),
        "삼성카드": ("#E8EBF8","#1428A0","#0a1a6b"),
        "신한카드": ("#E5EEFF","#0046FF","#002db3"),
        "현대카드": ("#E5EAF0","#002B5B","#001a38"),
    }
    STATUS_STYLE = {
        "위험": ("#FCEBEB","#A32D2D"),
        "주의": ("#FAEEDA","#854F0B"),
        "보통": ("#F1EFE8","#5F5E5A"),
        "양호": ("#E1F5EE","#0F6E56"),
    }
    TREND_STYLE = {
        "악화": ("#FCEBEB","#A32D2D","악화"),
        "유지": ("#FAEEDA","#854F0B","유지"),
        "개선": ("#E1F5EE","#0F6E56","개선"),
    }

    if ai_result:
        html = ""

        # 전체 인사이트
        insight = ai_result.get("insight","")
        if insight:
            html += (f'<div style="background:#f5f5f3;border-radius:8px;padding:10px 14px;'
                     f'font-size:13px;color:#2c2c2a;margin-bottom:14px;border-left:3px solid #d3d1c7">'
                     f'종합: {insight}</div>')

        # 순위 테이블
        ranking = ai_result.get("ranking", [])
        if ranking:
            html += '<table class="data-table" style="margin-bottom:14px">'
            html += '<thead><tr><th>순위</th><th>카드사</th><th>평균 별점</th><th>강점</th><th>약점</th></tr></thead><tbody>'
            for r in ranking:
                app   = r.get("app","")
                bg, bc, tc2 = APP_COLORS.get(app, ("#f5f5f3","#888780","#5f5e5a"))
                rank  = r.get("rank","-")
                avg_v = r.get("avg",0)
                sp_cls = "sp-good" if avg_v >= 3 else ("sp-mid" if avg_v >= 2 else "sp-bad")
                html += (f'<tr>'
                         f'<td style="text-align:center;font-weight:600">{rank}</td>'
                         f'<td><span style="background:{bg};color:{tc2};font-size:12px;'
                         f'font-weight:600;padding:2px 8px;border-radius:6px">{app}</span></td>'
                         f'<td><span class="sp {sp_cls}">★ {avg_v}</span></td>'
                         f'<td style="font-size:12px;color:#0F6E56">{r.get("strength","")}</td>'
                         f'<td style="font-size:12px;color:#A32D2D">{r.get("weakness","")}</td>'
                         f'</tr>')
            html += '</tbody></table>'

        # 카드사별 이슈 카드
        company_issues = ai_result.get("company_issues", [])
        if company_issues:
            html += '<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px">'
            for ci in company_issues:
                app    = ci.get("app","")
                status = ci.get("status","보통")
                trend  = ci.get("trend","유지")
                bg, bc, tc2 = APP_COLORS.get(app, ("#f5f5f3","#888780","#5f5e5a"))
                sbg, stc = STATUS_STYLE.get(status, STATUS_STYLE["보통"])
                tbg, ttc, tlbl = TREND_STYLE.get(trend, TREND_STYLE["유지"])

                # 해당 앱 실제 데이터
                app_reviews = all_app_data.get(app, [])
                mr_app = in_range(app_reviews, DATE_FROM, DATE_TO)
                app_total = len(mr_app)
                app_avg   = avg(mr_app)

                html += (f'<div style="background:{bg};border-radius:8px;padding:12px;'
                         f'border-left:3px solid {bc}">'
                         f'<div style="display:flex;align-items:center;gap:6px;margin-bottom:6px">'
                         f'<span style="font-size:13px;font-weight:600;color:{tc2}">{app}</span>'
                         f'<span style="font-size:11px;background:{sbg};color:{stc};'
                         f'padding:1px 6px;border-radius:8px;margin-left:auto">{status}</span>'
                         f'<span style="font-size:11px;background:{tbg};color:{ttc};'
                         f'padding:1px 6px;border-radius:8px">{tlbl}</span>'
                         f'</div>'
                         f'<div style="font-size:12px;color:{tc2};margin-bottom:4px">'
                         f'{app_total}건 · 평균 ★{app_avg}</div>'
                         f'<div style="font-size:12px;color:#2c2c2a;font-weight:500;margin-bottom:3px">'
                         f'핵심 이슈: {ci.get("top_issue","")}</div>'
                         f'<div style="font-size:11px;color:#5f5e5a">'
                         f'권고: {ci.get("action","")}</div>'
                         f'</div>')
            html += '</div>'
        return html

    # 폴백: 집계 기반
    html = '<table class="data-table"><thead><tr><th>카드사</th><th>리뷰</th><th>평균 별점</th><th>주요 유형</th></tr></thead><tbody>'
    for app_name, reviews in all_app_data.items():
        mr   = in_range(reviews, DATE_FROM, DATE_TO)
        if not mr: continue
        tc   = Counter(r["type"] for r in mr)
        top  = tc.most_common(1)[0][0] if tc else "-"
        av   = avg(mr)
        spc  = "sp-good" if av>=3 else ("sp-mid" if av>=2 else "sp-bad")
        html += (f'<tr><td>{app_name}</td><td>{len(mr)}건</td>'
                 f'<td><span class="sp {spc}">★ {av}</span></td>'
                 f'<td>{top}</td></tr>')
    html += '</tbody></table>'
    return html


def ai_suggestions(reviews, app_name):
    """Monthly 10: 개선 제언 AI 분석"""
    if not reviews: return None
    tc    = Counter(r["type"] for r in reviews)
    total = len(reviews)
    avg_s = avg(reviews)
    top3  = [(t, pct(c,total)) for t,c in tc.most_common(3)]
    low_samples = [r["content"][:60] for r in reviews if r["score"]<=2 and r["content"]][:5]

    prompt = f"""카드 앱 {app_name} 리뷰 분석 기반으로 개선 제언을 JSON으로 반환하세요.

데이터:
- 총 {total}건 / 평균 {avg_s}점 / 1~2점 비율 {pct(len([r for r in reviews if r["score"]<=2]),total)}%
- 주요 불만 유형: {top3}
- 불만 리뷰 샘플: {low_samples}

JSON 형식 (JSON만):
{{
  "suggestions": [
    {{
      "priority": "즉시|단기|중장기",
      "title": "제언 제목 (15자 이내)",
      "action": "구체적 액션 (40자 이내)",
      "expected": "기대 효과 (20자 이내)"
    }}
  ]
}}
최대 3개, 우선순위 높은 순."""

    result = call_claude(prompt, 400)
    if not result: return None
    try:
        clean = re.sub(r'^```json\s*|^```\s*|```$', '', result.strip(), flags=re.MULTILINE).strip()
        return json.loads(clean)
    except:
        return None

# ── HTML 빌더 ──────────────────────────────────────────
TYPE_CLS = {
    "서비스이용":"tb-si","결제":"tb-pay","기타(불만)":"tb-neg",
    "앱구동":"tb-app","속도":"tb-sp","기타(칭찬)":"tb-pos","가입/인증":"tb-sp",
}
SEV_CLS  = {"긴급":"badge-red","높음":"badge-red","중간":"badge-amber","모니터링":"badge-blue"}
PRI_STYLE = {
    "즉시":   ("background:#FCEBEB;border-left:3px solid #E24B4A", "color:#A32D2D"),
    "단기":   ("background:#FAEEDA;border-left:3px solid #EF9F27", "color:#854F0B"),
    "중장기": ("background:#E1F5EE;border-left:3px solid #1D9E75", "color:#0F6E56"),
}

def kpi(label, value, sub="", cls=""):
    s = f"<div class='kpi-sub {cls}'>{sub}</div>" if sub else ""
    return f"<td><div class='kpi-label'>{label}</div><div class='kpi-value'>{value}</div>{s}</td>"

def star_bar(star, count, total, cls):
    w = min(pct(count, total), 100)
    return (f'<div class="bar-row"><div class="bar-lbl">{"★"*star}</div>'
            f'<div class="bar-track"><div class="bar {cls}" style="width:{w}%">'
            f'{count}건 ({pct(count,total)}%)</div></div></div>')

def type_bar(label, count, total):
    w   = min(pct(count, total), 100)
    cls = TYPE_CLS.get(label, "tb-si")
    return (f'<div class="type-row"><div class="type-lbl">{label}</div>'
            f'<div class="type-track"><div class="type-bar {cls}" style="width:{w}%">'
            f'{count}건 ({pct(count,total)}%)</div></div></div>')

def review_card(r):
    sc  = {1:"s1",2:"s2",3:"s3",4:"s4",5:"s5"}.get(r["score"],"s3")
    osc = "ros-a" if "android" in r["os"].lower() else "ros-i"
    txt = r["content"][:120] + ("..." if len(r["content"])>120 else "")
    return (f'<div class="review"><div class="review-meta">'
            f'<span class="star {sc}">★{r["score"]}</span>'
            f'<span class="rtype">{r["type"]}</span>'
            f'<span class="{osc}">{r["os"]}</span>'
            f'<span class="rdate">{r["date"].strftime("%Y-%m-%d")}</span>'
            f'</div>{txt}</div>')

def svg_count(stats):
    items = list(stats.items())
    n = len(items)
    if not n: return "<div>데이터 없음</div>"
    mx = max((v["count"] for v in stats.values()), default=1) or 1
    W, bw = 820, max(6, int((820-40)/n)-2)
    rs, ts = [], []
    for i,(lbl,s) in enumerate(items):
        x = 20+i*(bw+2)
        h = int(s["count"]/mx*70)
        rs.append(f'<rect x="{x}" y="{80-h}" width="{bw}" height="{h}" fill="{"#E24B4A" if s["count"]>=20 else "#AFA9EC"}" rx="1"/>')
        if i % max(1, n//8) == 0:
            ts.append(f'<text x="{x}" y="96" font-size="8" fill="#888780">{lbl}</text>')
    return (f'<svg class="chart" width="100%" viewBox="0 0 820 100">'
            f'<line x1="0" y1="80" x2="820" y2="80" stroke="#e8e8e5" stroke-width="1"/>'
            f'{"".join(rs)}{"".join(ts)}</svg>')

def svg_rating(stats):
    items = list(stats.items())
    n = len(items)
    if not n: return "<div>데이터 없음</div>"
    step = (820-40)/max(n-1,1)
    pts  = [f"{int(20+i*step)},{int(76-(s['avg']/5*66))}" for i,(_,s) in enumerate(items)]
    return (f'<svg class="chart" width="100%" viewBox="0 0 820 90">'
            f'<line x1="0" y1="54" x2="820" y2="54" stroke="#E24B4A" stroke-width="1" stroke-dasharray="4,4" opacity="0.7"/>'
            f'<line x1="0" y1="76" x2="820" y2="76" stroke="#e8e8e5" stroke-width="0.5"/>'
            f'<text x="2" y="58" font-size="8" fill="#E24B4A">2점</text>'
            f'<polyline fill="none" stroke="#378ADD" stroke-width="1.5" stroke-linejoin="round" points="{" ".join(pts)}"/></svg>')

# ── 이슈 HTML 생성 (AI or 폴백) ────────────────────────
TREND_BADGE = {
    "급증": '<span style="font-size:10px;background:#FCEBEB;color:#A32D2D;padding:1px 6px;border-radius:8px;margin-left:5px">급증</span>',
    "증가": '<span style="font-size:10px;background:#FAEEDA;color:#854F0B;padding:1px 6px;border-radius:8px;margin-left:5px">증가</span>',
    "감소": '<span style="font-size:10px;background:#E1F5EE;color:#0F6E56;padding:1px 6px;border-radius:8px;margin-left:5px">감소</span>',
    "신규": '<span style="font-size:10px;background:#EEEDFE;color:#3C3489;padding:1px 6px;border-radius:8px;margin-left:5px">신규</span>',
    "유지": '<span style="font-size:10px;background:#FAEEDA;color:#854F0B;padding:1px 6px;border-radius:8px;margin-left:5px">유지</span>',
}
SEV_COLOR = {
    "긴급": ("#FCEBEB","#E24B4A","#A32D2D"),
    "높음": ("#FCEBEB","#E24B4A","#A32D2D"),
    "중간": ("#FAEEDA","#EF9F27","#854F0B"),
    "안정": ("#E1F5EE","#1D9E75","#0F6E56"),
    "모니터링": ("#E6F1FB","#378ADD","#185FA5"),
}

def build_issue_html(ai_result, reviews_fallback, total):
    """AI 월별 이슈 분석 → 월별 섹션으로 표시"""
    if ai_result and ai_result.get("monthly"):
        html = ""

        # 전체 요약
        overall = ai_result.get("overall_summary","")
        if overall:
            html += (f'<div style="background:#f5f5f3;border-radius:8px;padding:10px 14px;'
                     f'font-size:13px;color:#2c2c2a;margin-bottom:12px;border-left:3px solid #d3d1c7">'
                     f'3개월 요약: {overall}</div>')

        # 월별 이슈 블록
        for m_data in ai_result["monthly"]:
            mk      = m_data.get("month","")
            mn      = datetime.strptime(mk, "%Y-%m").strftime("%m월") if mk else ""
            sev     = m_data.get("severity","중간")
            bg, bc, tc2 = SEV_COLOR.get(sev, SEV_COLOR["중간"])
            top     = m_data.get("top_issue","")
            summary = m_data.get("summary","")
            cnt     = m_data.get("count",0)
            avg_v   = m_data.get("avg",0)

            # 월 헤더
            html += (f'<div style="margin-bottom:10px">'
                     f'<div style="display:flex;align-items:center;gap:8px;margin-bottom:6px">'
                     f'<span style="font-size:12px;font-weight:600;background:{bg};color:{tc2};'
                     f'padding:3px 10px;border-radius:10px">{mn}</span>'
                     f'<span style="font-size:12px;color:#73726c">{cnt}건 · 평균 {avg_v}점</span>'
                     f'<span class="badge" style="background:{bg};color:{tc2};margin-left:auto">{sev}</span>'
                     f'</div>')

            # 월 요약
            if summary:
                html += (f'<div style="font-size:12px;color:#5f5e5a;margin-bottom:6px;'
                         f'padding-left:4px">{summary}</div>')

            # 세부 이슈들
            for iss in m_data.get("issues", []):
                tb    = TREND_BADGE.get(iss.get("trend",""), "")
                quote = f'<div class="quote">"{iss.get("quote","")}"</div>' if iss.get("quote") else ""
                html += (f'<div class="issue" style="margin-left:8px">'
                         f'<div style="flex:1">'
                         f'<b>{iss.get("title","")}</b>{tb} — {iss.get("count","")}건'
                         f'{quote}</div></div>')

            html += '</div>'

        return html

    # 폴백: 집계 기반
    mr  = in_range(reviews_fallback, DATE_FROM, DATE_TO)
    monthly = {}
    for r in mr:
        monthly.setdefault(r["date"].strftime("%Y-%m"), []).append(r)

    html = ""
    for mk in sorted(monthly.keys()):
        mv   = monthly[mk]
        mn   = datetime.strptime(mk, "%Y-%m").strftime("%m월")
        mtc  = Counter(r["type"] for r in mv)
        html += f'<div style="font-size:12px;font-weight:600;color:#73726c;margin:10px 0 5px">{mn} · {len(mv)}건 · 평균 {avg(mv)}점</div>'
        for t, c in mtc.most_common(3):
            ac   = len([r for r in mv if r["type"]==t and "android" in r["os"].lower()])
            ic   = len([r for r in mv if r["type"]==t and "ios" in r["os"].lower()])
            bdg  = "badge-red" if c >= 20 else "badge-amber"
            reps = sorted([r for r in mv if r["type"]==t and r["content"]], key=lambda r:r["date"], reverse=True)
            quote = f'<div class="quote">"{reps[0]["content"][:60]}"</div>' if reps else ""
            html += (f'<div class="issue"><span class="badge {bdg}">이슈</span>'
                     f'<div><b>{t}</b> — {c}건 (Android {ac} / iOS {ic}){quote}</div></div>')
    return html

def build_keyword_html(ai_result, reviews_fallback):
    """AI 키워드 결과 HTML"""
    if ai_result and ai_result.get("months"):
        html = ""
        monthly = {}
        for r in reviews_fallback:
            monthly.setdefault(r["date"].strftime("%Y-%m"), []).append(r)

        for m_data in ai_result["months"]:
            mk      = m_data.get("month","")
            mn      = datetime.strptime(mk, "%Y-%m").strftime("%m월") if mk else ""
            mv      = monthly.get(mk, [])
            neg_kws = "".join(f'<span class="kw kw-neg">{k}</span>' for k in m_data.get("neg_keywords",[]))
            pos_kws = "".join(f'<span class="kw kw-pos">{k}</span>' for k in m_data.get("pos_keywords",[]))
            insight = m_data.get("insight","")
            insight_span = (f'<span style="font-size:11px;color:#185FA5;margin-left:auto">{insight}</span>' if insight else '')
            neg_part = neg_kws or '<span style="color:#888780;font-size:12px">없음</span>'
            pos_part = pos_kws or ''
            html += (
                '<div style="background:#f9f8f5;border-radius:8px;padding:12px;margin-bottom:8px">'
                '<div style="display:flex;align-items:center;gap:8px;margin-bottom:8px">'
                f'<span style="font-size:12px;font-weight:600;background:#e8e8e5;color:#5f5e5a;padding:2px 10px;border-radius:10px">{mn}</span>'
                f'<span style="font-size:11px;color:#888780">{len(mv)}건 · 평균 {avg(mv)}점</span>'
                + insight_span +
                '</div>'
                '<div style="font-size:11px;color:#A32D2D;margin-bottom:4px">불만</div>'
                f'<div class="kw-wrap" style="margin-bottom:8px">{neg_part}</div>'
                '<div style="font-size:11px;color:#3B6D11;margin-bottom:4px">칭찬</div>'
                f'<div class="kw-wrap">{pos_part}</div>'
                '</div>'
            )

        trend = ai_result.get("trend_insight","")
        if trend:
            html += (f'<div style="background:#E6F1FB;border-radius:8px;padding:10px 14px;'
                     f'font-size:13px;color:#185FA5;border-left:3px solid #378ADD">'
                     f'3개월 트렌드: {trend}</div>')
        return html

    # 폴백
    KEYWORDS_NEG = ["불편","느림","오류","에러","안됨","실패","튕김","버그","최악","짜증","메뉴","복잡","업데이트"]
    KEYWORDS_POS = ["좋아","편리","빠름","만족","간편","깔끔","최고","추천","감사","유용"]
    monthly = {}
    for r in reviews_fallback:
        monthly.setdefault(r["date"].strftime("%Y-%m"), []).append(r)
    html = ""
    for mk in sorted(monthly.keys()):
        mv   = monthly[mk]
        mn   = datetime.strptime(mk, "%Y-%m").strftime("%m월")
        texts = " ".join(r["content"] for r in mv).lower()
        neg_kws = "".join(f'<span class="kw kw-neg">{k}</span>' for k in KEYWORDS_NEG if k in texts)
        pos_kws = "".join(f'<span class="kw kw-pos">{k}</span>' for k in KEYWORDS_POS if k in texts)
        html += (f'<div style="background:#f9f8f5;border-radius:8px;padding:12px;margin-bottom:8px">'
                 f'<div style="font-size:12px;font-weight:600;margin-bottom:7px">{mn} · {len(mv)}건 · 평균 {avg(mv)}점</div>'
                     + f'<div class="kw-wrap" style="margin-bottom:8px">' + (neg_kws or '<span style="color:#888780;font-size:12px">없음</span>') + '</div>'
                 f'<div class="kw-wrap" style="margin-top:5px">{pos_kws}</div></div>')
    return html

def build_suggest_html(ai_result, reviews_fallback):
    """AI 개선 제언 HTML"""
    if ai_result and ai_result.get("suggestions"):
        html = ""
        for sg in ai_result["suggestions"]:
            pri   = sg.get("priority","중장기")
            style, tcls = PRI_STYLE.get(pri, PRI_STYLE["중장기"])
            expected_span = (f'<span style="font-size:11px;color:#888780;display:block;margin-top:2px">기대효과: {sg.get("expected","")}</span>' if sg.get("expected") else '')
            html += (
                f'<div class="suggest" style="{style}">'
                f'<div style="min-width:48px"><b style="{tcls}">{pri}</b></div>'
                '<div>'
                f'<b style="{tcls};font-size:13px">{sg.get("title","")}</b><br>'
                f'<span style="{tcls};font-size:12px">{sg.get("action","")}</span>'
                + expected_span +
                '</div></div>'
            )
    # 폴백
    avg_s = avg(reviews_fallback)
    tc    = Counter(r["type"] for r in reviews_fallback)
    top   = tc.most_common(1)[0][0] if tc else "서비스이용"
    if avg_s < 2:
        return (f'<div class="suggest" style="background:#FCEBEB;border-left:3px solid #E24B4A">'
                f'<div><b style="color:#A32D2D">즉시 대응</b><br>'
                f'<span style="color:#A32D2D;font-size:12px">{top} 관련 긴급 개선 필요 (평균 {avg_s}점)</span></div></div>')
    return (f'<div class="suggest" style="background:#FAEEDA;border-left:3px solid #EF9F27">'
            f'<div><b style="color:#854F0B">단기 개선</b><br>'
            f'<span style="color:#854F0B;font-size:12px">{top} 불만 집중 개선 권장</span></div></div>')

# ── Daily 콘텐츠 ──────────────────────────────────────
def build_daily(reviews, app_name):
    d3    = in_range(reviews, DAILY_FROM, DAILY_DATE)
    tod   = on_date(reviews, DAILY_DATE)
    aos3  = [r for r in d3 if "android" in r["os"].lower()]
    ios3  = [r for r in d3 if "ios" in r["os"].lower()]
    tot3  = len(d3) or 1
    lp    = pct(len([r for r in d3 if r["score"]<=2]), tot3)
    ds    = daily_stats(d3, DAILY_FROM, DAILY_DATE)
    dv, dk = list(ds.values()), list(ds.keys())
    tc    = Counter(r["type"] for r in d3)

    # AI 이슈 알림
    print(f"    [AI] {app_name} Daily 이슈 분석 중...")
    ai_alert = ai_daily_alert(d3, app_name)
    alert_text = ai_alert if ai_alert else f"3일 집계: 총 {len(d3)}건 · 평균 ★{avg(d3)} · 1~2점 {lp}%"

    # 유형 막대
    tbars = "".join(type_bar(t, c, tot3) for t, c in tc.most_common(6))

    # 이슈 알림 — AI 분석 우선, 폴백 집계 기반
    print(f"    [AI] {app_name} Daily 이슈알림 분석 중...")
    ai_issues_d = ai_daily_issues(d3, app_name)

    if ai_issues_d and ai_issues_d.get("issues"):
        issue_html = ""
        for iss in ai_issues_d["issues"]:
            bdg   = {"반복이슈":"badge-red","증가추세":"badge-red",
                     "지속이슈":"badge-amber","신규이슈":"badge-blue"}.get(iss.get("badge","지속이슈"),"badge-amber")
            quote = f'<div class="quote">"{iss.get("quote","")}"</div>' if iss.get("quote") else ""
            summ  = f'<div class="iss-summary">{iss.get("summary","")}</div>' if iss.get("summary") else ""
            issue_html += (f'<div class="issue"><span class="badge {bdg}">{iss.get("badge","지속이슈")}</span>'
                           f'<div style="flex:1"><b>{iss.get("type","")}</b> — 3일간 {iss.get("count","")}건 '
                           f'(Android {iss.get("aos","")}건 / iOS {iss.get("ios","")}건)'
                           f'{summ}{quote}</div></div>')
    else:
        # 폴백: 집계 기반
        issue_html = ""
        for t, c in tc.most_common(4):
            ac  = len([r for r in d3 if r["type"]==t and "android" in r["os"].lower()])
            ic  = len([r for r in d3 if r["type"]==t and "ios" in r["os"].lower()])
            if c >= 10: bdg, lbl = "badge-red",   "반복이슈"
            elif c >= 5: bdg, lbl = "badge-red",   "증가추세"
            else:        bdg, lbl = "badge-amber", "지속이슈"
            reps  = sorted([r for r in d3 if r["type"]==t and r["content"]], key=lambda r:r["date"], reverse=True)
            quote = f'<div class="quote">"{reps[0]["content"][:60]}..."</div>' if reps else ""
            issue_html += (f'<div class="issue"><span class="badge {bdg}">{lbl}</span>'
                           f'<div><b>{t}</b> — 3일간 {c}건 (Android {ac}건 / iOS {ic}건){quote}</div></div>')

    # 리뷰 카드 (최근 3일)
    lows  = sorted([r for r in d3 if r["score"]<=2], key=lambda r:r["date"], reverse=True)[:5]
    highs = sorted([r for r in d3 if r["score"]>=4], key=lambda r:r["date"], reverse=True)[:3]
    low_html  = ("".join(review_card(r) for r in lows) or
                 f'<div style="background:#f9f8f5;border-radius:8px;padding:14px;text-align:center;font-size:13px;color:#888780">{fmt(DAILY_FROM)} ~ {fmt(DAILY_DATE)} 불만 리뷰 없음</div>')
    high_html = ("".join(review_card(r) for r in highs) or
                 f'<div style="background:#f9f8f5;border-radius:8px;padding:14px;text-align:center;font-size:13px;color:#888780">{fmt(DAILY_FROM)} ~ {fmt(DAILY_DATE)} 칭찬 리뷰(★4~5) 없음</div>')

    # OS 안내 배너 (KB Pay 제외)
    os_notice = ""
    if app_name != "KB Pay":
        os_notice = '''<div style="background:#E6F1FB;border-radius:8px;padding:8px 14px;font-size:12px;color:#185FA5;margin-bottom:10px;display:flex;align-items:center;gap:6px">
          <span style="font-weight:500">Android 전용 분석</span>
          <span style="color:#378ADD">·</span>
          iOS 리뷰는 Apple RSS 미제공으로 수집 제외 (Android 데이터만 분석)
        </div>'''

    return f'''
      {os_notice}
      <div class="alert">{alert_text}</div>

      <div class="section-title">1. 리뷰 현황 (최근 3일)</div>
      <p style="font-size:11px;color:#888780;margin-bottom:7px">기간: {fmt(DAILY_FROM)} ~ {fmt(DAILY_DATE)}</p>
      <table class="kpi-table"><tr>
        {kpi("누적 리뷰 (3일)", f"{len(d3)}건", f"일평균 {round(len(d3)/3,1)}건")}
        {kpi("Android", f"{len(aos3)}건", f"{pct(len(aos3),tot3)}%")}
        {kpi("iOS", f"{len(ios3)}건", f"{pct(len(ios3),tot3)}%")}
        {kpi("1~2점 비율", f"{lp}%", "불만 다수" if lp>=60 else ("주의" if lp>=40 else "양호"), "neg" if lp>=60 else ("" if lp>=40 else "pos"))}
      </tr></table>
      <table class="kpi-table" style="margin-top:0"><tr>
        {kpi(f"{dk[0]} 평균", f"{dv[0]['avg']}점") if len(dv)>0 else ""}
        {kpi(f"{dk[1]} 평균", f"{dv[1]['avg']}점") if len(dv)>1 else ""}
        {kpi(f"{dk[2]} 평균", f"{dv[2]['avg']}점") if len(dv)>2 else ""}
        {kpi("3일 평균", f"{avg(d3)}점")}
      </tr></table>

      <div class="section-title">2. 유형별 분포 (최근 3일)</div>
      <div class="chart-box">
        <div class="chart-sub">{fmt(DAILY_FROM)} ~ {fmt(DAILY_DATE)} 누적 {len(d3)}건</div>
        {tbars}
      </div>

      <div class="section-title">3. 주요 불만 리뷰 (최근 3일)</div>
      <p style="font-size:11px;color:#888780;margin-bottom:7px">기간: {fmt(DAILY_FROM)} ~ {fmt(DAILY_DATE)} · ★1~2 총 {len([r for r in d3 if r["score"]<=2])}건 중 최신순 5건</p>
      {low_html}

      <div class="section-title">4. 주요 칭찬 리뷰 (최근 3일)</div>
      <p style="font-size:11px;color:#888780;margin-bottom:7px">기간: {fmt(DAILY_FROM)} ~ {fmt(DAILY_DATE)} · ★4~5 총 {len([r for r in d3 if r["score"]>=4])}건 중 최신순 3건</p>
      {high_html}

      <div class="section-title">5. 이슈 알림 (최근 3일 기반) <span class="ai-badge">AI 분석</span></div>
      {issue_html}
    '''

# ── Monthly 콘텐츠 ────────────────────────────────────
def build_monthly(reviews, app_name, all_app_data=None):
    mr    = in_range(reviews, DATE_FROM, DATE_TO)
    total = len(mr) or 1
    aos   = [r for r in mr if "android" in r["os"].lower()]
    ios   = [r for r in mr if "ios" in r["os"].lower()]
    avg_a = avg(mr)
    tc    = Counter(r["type"] for r in mr)

    # 월별 집계
    months = {}
    for r in mr:
        months.setdefault(r["date"].strftime("%Y-%m"), []).append(r)

    month_kpis = ""
    for mk in sorted(months.keys()):
        mv  = months[mk]
        ma  = [r for r in mv if "android" in r["os"].lower()]
        mi  = [r for r in mv if "ios" in r["os"].lower()]
        mn  = datetime.strptime(mk, "%Y-%m").strftime("%m월")
        month_kpis += (f'<td style="border-top:2px solid #e8e8e5">'
                       f'<div class="kpi-label" style="font-weight:600">{mn}</div>'
                       f'<div class="kpi-value" style="font-size:16px">{avg(mv)}점</div>'
                       f'<div class="kpi-sub" style="color:#73726c">{len(mv)}건 (AOS {len(ma)} / iOS {len(mi)})</div></td>')

    # 별점
    sc_all = Counter(r["score"] for r in mr)
    sc_aos = Counter(r["score"] for r in aos)
    sc_ios = Counter(r["score"] for r in ios)
    star_all = "".join(star_bar(s, sc_all.get(s,0), total,        f"b{s}")   for s in range(5,0,-1))
    star_aos = "".join(star_bar(s, sc_aos.get(s,0), len(aos) or 1, "b-aos") for s in range(5,0,-1))
    star_ios = "".join(star_bar(s, sc_ios.get(s,0), len(ios) or 1, "b-ios") for s in range(5,0,-1))

    # 유형
    tbars = "".join(type_bar(t, c, total) for t, c in tc.most_common(7))

    # 월별 막대
    max_m = max(len(v) for v in months.values()) if months else 1
    m_cnt_bars = m_avg_bars = ""
    for mk in sorted(months.keys()):
        mv  = months[mk]
        mn  = datetime.strptime(mk, "%Y-%m").strftime("%m월")
        w   = round(len(mv)/max_m*100)
        wa  = round(avg(mv)/5*100)
        cls = "b5" if avg(mv)>=4 else ("b3" if avg(mv)>=3 else ("b2" if avg(mv)>=2 else "b1"))
        m_cnt_bars += (f'<div class="bar-row"><div class="bar-lbl">{mn}</div>'
                       f'<div class="bar-track"><div class="bar" style="width:{w}%;background:#AFA9EC">'
                       f'{len(mv)}건</div></div></div>')
        m_avg_bars += (f'<div class="bar-row"><div class="bar-lbl">{mn}</div>'
                       f'<div class="bar-track"><div class="bar {cls}" style="width:{wa}%">'
                       f'{avg(mv)}점</div></div></div>')

    ds = daily_stats(mr, DATE_FROM, DATE_TO)

    # 앱 버전별
    ver_counts = Counter(r["version"] for r in mr if r["version"] and r["version"].strip())
    if ver_counts:
        ver_rows = ""
        for v, vc in ver_counts.most_common(5):
            vr  = [r for r in mr if r["version"]==v]
            va  = avg(vr)
            spc = "sp-good" if va >= 3 else "sp-bad"
            top = Counter(r["type"] for r in vr).most_common(1)
            ver_rows += (f'<tr><td>{v}</td><td>{vc}건</td>'
                         f'<td><span class="sp {spc}">★ {va}</span></td>'
                         f'<td>{top[0][0] if top else "-"}</td></tr>')
        version_html = (f'<table class="data-table">'
                        f'<thead><tr><th>버전</th><th>리뷰 수</th><th>평균 별점</th><th>주요 유형</th></tr></thead>'
                        f'<tbody>{ver_rows}</tbody></table>')
    else:
        version_html = '<div style="font-size:13px;color:#888780;padding:8px">버전 데이터 없음</div>'

    # AI 핵심요약 분석
    print(f"    [AI] {app_name} 핵심 요약 분석 중...")
    ai_summary = ai_monthly_summary(reviews, app_name)

    # 핵심요약 AI 인사이트 박스
    TREND_STYLE = {
        "상승":   ("background:#E1F5EE;border-left:3px solid #1D9E75", "color:#0F6E56", "상승"),
        "하락":   ("background:#FCEBEB;border-left:3px solid #E24B4A", "color:#A32D2D", "하락"),
        "유지":   ("background:#FAEEDA;border-left:3px solid #EF9F27", "color:#854F0B", "유지"),
        "회복중": ("background:#E6F1FB;border-left:3px solid #378ADD", "color:#185FA5", "회복중"),
    }
    if ai_summary:
        trend     = ai_summary.get("trend", "유지")
        ts, tc2, tl = TREND_STYLE.get(trend, TREND_STYLE["유지"])
        summary_ai_html = f'''<div style="{ts};border-radius:0 8px 8px 0;padding:12px 16px;margin-bottom:14px">
          <div style="display:flex;align-items:center;gap:8px;margin-bottom:6px">
            <span style="font-size:12px;font-weight:600;{tc2}">{tl}</span>
            <span class="ai-badge">AI 분석</span>
          </div>
          <div style="font-size:13px;{tc2};margin-bottom:4px">{ai_summary.get("overall","")}</div>
          <div style="display:flex;gap:16px;margin-top:6px;flex-wrap:wrap">
            <span style="font-size:12px;color:#5f5e5a">주목: {ai_summary.get("highlight","")}</span>
            <span style="font-size:12px;color:#A32D2D">리스크: {ai_summary.get("risk","")}</span>
          </div>
        </div>'''
    else:
        summary_ai_html = ""

    # AI 분석
    print(f"    [AI] {app_name} 주요 이슈 분석 중...")
    ai_issues = ai_monthly_issues(mr, app_name)
    print(f"    [AI] {app_name} 키워드 분석 중...")
    ai_kw     = ai_keywords(mr, app_name)
    print(f"    [AI] {app_name} 개선 제언 생성 중...")
    ai_sugg   = ai_suggestions(mr, app_name)

    issue_html   = build_issue_html(ai_issues, mr, total)
    keyword_html = build_keyword_html(ai_kw, mr)
    suggest_html = build_suggest_html(ai_sugg, mr)

    # OS 안내 배너 (KB Pay 제외)
    os_notice_m = ""
    if app_name != "KB Pay":
        os_notice_m = '''<div style="background:#E6F1FB;border-radius:8px;padding:8px 14px;font-size:12px;color:#185FA5;margin-bottom:14px;display:flex;align-items:center;gap:6px">
          <span style="font-weight:500">Android 전용 분석</span>
          <span style="color:#378ADD">·</span>
          iOS 리뷰는 Apple RSS 미제공으로 수집 제외 (Android 데이터만 분석)
        </div>'''

    # comparison_section 기본값 (KB Pay AI 분석에서 덮어씌워짐)
    comparison_section = ""

    return f'''
      {os_notice_m}
      <div class="section-title">1. 핵심 요약 (최근 3개월)</div>
      {summary_ai_html}
      <p style="font-size:11px;color:#888780;margin-bottom:7px">{fmt(DATE_FROM)} ~ {fmt(DATE_TO)} | 총 {total}건</p>
      <table class="kpi-table"><tr>
        {kpi("3개월 평균 별점", f"{avg_a}점", "매우 낮음" if avg_a<2 else ("낮음" if avg_a<3 else "보통"), "neg" if avg_a<2 else "")}
        {kpi("총 리뷰", f"{total}건", f"일평균 {round(total/90,1)}건")}
        {kpi("Android", f"{len(aos)}건", f"{pct(len(aos),total)}%")}
        {kpi("iOS", f"{len(ios)}건", f"{pct(len(ios),total)}%")}
      </tr></table>
      <table class="kpi-table" style="margin-top:0"><tr>{month_kpis}</tr></table>

      <div class="section-title">2. 월별 추세</div>
      <table class="chart-grid-table"><tr>
        <td><div class="chart-label">월별 리뷰 수</div>{m_cnt_bars}</td>
        <td><div class="chart-label">월별 평균 별점</div>{m_avg_bars}</td>
      </tr></table>

      <div class="section-title">3. 별점 분포 (최근 3개월 · OS 구분)</div>
      <table class="chart-grid-table"><tr>
        <td><div class="chart-label">전체 ({total}건)</div>{star_all}</td>
        <td>
          <div class="os-section">
            <span class="os-badge os-android">Android ({len(aos)}건)</span>{star_aos}
          </div>
          <div class="os-section" style="margin-top:10px">
            <span class="os-badge os-ios">iOS ({len(ios)}건)</span>{star_ios}
          </div>
        </td>
      </tr></table>

      <div class="section-title">4. 유형별 분포 (최근 3개월)</div>
      <div class="chart-box">
        <div class="chart-label" style="margin-bottom:7px">전체 ({total}건)</div>
        {tbars}
      </div>

      <div class="section-title">5. 일별 리뷰 수 추이</div>
      <div class="chart-box">
        <div class="chart-sub">빨간 막대 = 20건 이상 폭증 | {fmt(DATE_FROM)} ~ {fmt(DATE_TO)}</div>
        {svg_count(ds)}
      </div>

      <div class="section-title">6. 일별 평균 별점 추이</div>
      <div class="chart-box">
        <div class="chart-sub">붉은 점선 = 2점 기준선 | {fmt(DATE_FROM)} ~ {fmt(DATE_TO)}</div>
        {svg_rating(ds)}
      </div>

      <div class="section-title">7. 주요 이슈</div>
      {issue_html}

      <div class="section-title">8. 앱 버전별 반응</div>
      {version_html}

      <div class="section-title">9. 주요 키워드 (최근 3개월 월별)</div>
      {keyword_html}

      <div class="section-title">10. 개선 제언</div>
      {suggest_html}

      {comparison_section}
    '''

# ── 템플릿 교체 ───────────────────────────────────────
def replace_body(template, section_id, new_content):
    start = template.find(f'id="{section_id}"')
    if start == -1:
        print(f"  ⚠ '{section_id}' 마커 없음")
        return template
    body_open  = template.find('<div class="body">', start)
    if body_open == -1: return template
    body_start = body_open + len('<div class="body">')
    footer_pos = template.find('<div class="footer">', body_open)
    if footer_pos == -1: return template
    body_close = template.rfind('</div>', body_start, footer_pos)
    if body_close == -1: return template
    return template[:body_start] + "\n" + new_content + "\n    " + template[body_close:]

def build_html(app_data_map):
    with open(TEMPLATE_PATH, "r", encoding="utf-8") as f:
        template = f.read()

    # 날짜 교체
    today_s = fmt(TODAY); today_k = fmt_k(TODAY)
    m_range = f"{fmt(DATE_FROM)} ~ {today_s}"
    d_range = f"{fmt(DAILY_FROM)} ~ {today_s}"
    template = re.sub(r'(<span data-date="today-k">)[^<]*(</span>)',   lambda m: m.group(1)+today_k+m.group(2), template)
    template = re.sub(r'(<span data-date="today">)[^<]*(</span>)',      lambda m: m.group(1)+today_s+m.group(2), template)
    template = re.sub(r'(<span data-date="monthly-range">)[^<]*(</span>)', lambda m: m.group(1)+m_range+m.group(2), template)
    template = re.sub(r'(<span data-date="daily-range">)[^<]*(</span>)',   lambda m: m.group(1)+d_range+m.group(2), template)

    for app in APPS:
        name    = app["name"]
        key     = app["app_key"]
        reviews = app_data_map.get(name, [])
        if not reviews:
            print(f"  ⚠ {name} 데이터 없음 — 샘플 유지")
            continue
        print(f"\n▶ {name} 리포트 생성 중...")
        template = replace_body(template, f"{key}-daily",   build_daily(reviews, name))
        template = replace_body(template, f"{key}-monthly", build_monthly(
            reviews, name,
            all_app_data=app_data_map if name == "KB Pay" else None
        ))
        print(f"  ✅ {name} 완료")

    return template

def main():
    print("=" * 55)
    print(f"  카드사 앱리뷰 리포트 자동 생성 (AI 분석)")
    print(f"  기준일: {fmt_k(TODAY)}")
    print(f"  수집범위: {fmt(DATE_FROM)} ~ {fmt(DATE_TO)}")
    print("=" * 55)

    if not os.path.exists(TEMPLATE_PATH):
        print(f"❌ 템플릿 없음: {TEMPLATE_PATH}")
        sys.exit(1)

    app_data_map = {}
    for app in APPS:
        path = find_excel(app["name"])
        if path:
            print(f"\n▶ {app['name']} 로드 중... ({os.path.basename(path)})")
            reviews = load_reviews(path)
            app_data_map[app["name"]] = reviews
            print(f"  {len(reviews)}건 로드 완료")

    print("\n▶ HTML 생성 중 (AI 분석 포함)...")
    html = build_html(app_data_map)

    out = os.path.join(BASE_DIR, f"report_{TODAY.strftime('%Y%m%d')}.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"\n✅ 완료: {os.path.basename(out)}")
    print("=" * 55)
    return out

if __name__ == "__main__":
    main()
