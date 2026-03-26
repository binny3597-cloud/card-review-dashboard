"""
카드사 앱 리뷰 수집기 (Google Play 공식 API + App Store 공식 API + 스크래핑 혼용)
=================================================================================
대상 앱:
  - KB Pay      : Google Play 공식 API + App Store 공식 API (실시간)
  - 삼성카드    : google-play-scraper + App Store RSS (스크래핑)
  - 신한카드    : google-play-scraper + App Store RSS (스크래핑)
  - 현대카드    : google-play-scraper + App Store RSS (스크래핑)

[KB Pay 사전 준비 - Google Play 공식 API]
  1. Google Cloud Console (https://console.cloud.google.com)
     - "Google Play Android Developer API" 활성화
     - 서비스 계정 생성 → JSON 키 다운로드 → service_account.json 저장
  2. Google Play Console (https://play.google.com/console)
     - 설정 → API 액세스 → 서비스 계정 연결 → 뷰어 권한 부여

[KB Pay 사전 준비 - App Store 공식 API]
  1. App Store Connect (https://appstoreconnect.apple.com)
     - 사용자 및 액세스 → 키 → API 키 생성
     - Issuer ID, Key ID, .p8 파일 다운로드 → apple_key.p8 저장

[파일 구조]
  앱별 xlsx 파일 1개씩 생성
  ├── 전체 통합 : Android + iOS (OS 컬럼 구분)
  └── 별점 요약 : OS별 별점 분포

[사용법]
  pip install google-api-python-client google-auth google-play-scraper openpyxl requests PyJWT

  python card_review_scraper.py          # 전체 수집
  python card_review_scraper.py --daily  # 최근 5일 증분 수집
"""

import requests, openpyxl, re, sys, os, json, time
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter
from datetime import datetime, timezone, timedelta
from time import sleep

# Google Play 공식 API
try:
    from googleapiclient.discovery import build
    from google.oauth2 import service_account
    GOOGLE_API_AVAILABLE = True
except ImportError:
    GOOGLE_API_AVAILABLE = False

# App Store 공식 API (JWT 인증)
try:
    import jwt
    JWT_AVAILABLE = True
except ImportError:
    JWT_AVAILABLE = False

# 스크래퍼 (삼성/신한/현대)
try:
    from google_play_scraper import reviews as gp_reviews, Sort
    SCRAPER_AVAILABLE = True
except ImportError:
    SCRAPER_AVAILABLE = False


# ══════════════════════════════════════════════════════
#  공식 API 설정 (KB Pay 전용)
# ══════════════════════════════════════════════════════

# Google Play 공식 API
GP_SERVICE_ACCOUNT_JSON = "service_account.json"   # 서비스 계정 JSON 키 경로

# App Store Connect 공식 API
ASC_ISSUER_ID  = "69a6de74-4a64-47e3-e053-5b8c7c11a4d1"                  # App Store Connect Issuer ID
ASC_KEY_ID     = "GYN4ZJ455W"                     # App Store Connect Key ID
ASC_KEY_FILE   = "apple_key.p8"                    # 다운로드한 .p8 파일 경로


# ══════════════════════════════════════════════════════
#  수집 대상 앱
# ══════════════════════════════════════════════════════
APPS = [
    {
        "name":        "KB Pay",
        "gp_id":       "com.kbcard.cxh.appcard",
        "ios_id":      "695436326",
        "classify":    True,
        "use_api":     True,   # Android: Google Play 공식 API / iOS: App Store Connect 공식 API
    },
    {
        "name":        "삼성카드",
        "gp_id":       "kr.co.samsungcard.mpocket",
        "ios_id":      "535125356",
        "classify":    True,
        "use_api":     False,  # Android: 스크래핑 / iOS: App Store Connect 공식 API
    },
    {
        "name":        "신한카드",
        "gp_id":       "com.shinhan.sbanking",
        "ios_id":      "572462317",
        "classify":    True,
        "use_api":     False,  # Android: 스크래핑 / iOS: App Store Connect 공식 API
    },
    {
        "name":        "현대카드",
        "gp_id":       "com.hyundaicard.appcard",
        "ios_id":      "702653088",
        "classify":    True,
        "use_api":     False,  # Android: 스크래핑 / iOS: App Store Connect 공식 API
    },
]


# ══════════════════════════════════════════════════════
#  수집 설정
# ══════════════════════════════════════════════════════
REVIEW_COUNT = 5000
LANG         = "ko"
COUNTRY      = "kr"
_today       = datetime.now(tz=timezone.utc)
_first_this  = _today.replace(day=1)
_first_last  = (_first_this - timedelta(days=1)).replace(day=1)
DATE_FROM    = (_first_last - timedelta(days=1)).replace(day=1)   # 2개월 전 1일
DATE_TO      = (_today + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
DAILY_MODE   = "--daily" in sys.argv
DAILY_DAYS   = 5

HEADERS = {"User-Agent": "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15"}


# ══════════════════════════════════════════════════════
#  엑셀 스타일
# ══════════════════════════════════════════════════════
STAR_COLORS  = {1: "FFDEDE", 2: "FFE8CC", 3: "FFFACC", 4: "E4F4CC", 5: "CCF0D4"}
HEADER_COLOR = "1A3C6B"
HEADER_FONT  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
THIN_BORDER  = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"),  bottom=Side(style="thin"),
)

UNIFIED_HEADERS = ["No", "작성일", "별점", "유형", "OS", "플랫폼", "작성자", "제목", "리뷰 내용", "개발자 답변", "추천수", "앱 버전", "수집일"]
UNIFIED_WIDTHS  = [6,    14,      8,     14,    10,   14,      16,      20,    60,        40,          10,     12,      14   ]
UNIFIED_CENTER  = {1, 2, 3, 4, 5, 6, 11, 12, 13}


# ══════════════════════════════════════════════════════
#  키워드 기반 유형 분류
# ══════════════════════════════════════════════════════
PRIORITY_KEYWORDS = {
    "서비스이용": [
        "혜택", "포인트", "적립", "할인", "쿠폰", "이벤트", "리워드", "캐시백",
        "명세서", "한도", "고객센터", "상담", "문의", "연회비", "실적",
        "이용내역", "입출금", "내역", "해지", "발급", "신청", "출석체크", "퀴즈",
        "마스터카드", "비자", "visa", "mastercard", "설명", "안내", "모르겠",
        "송금", "잔액", "이체", "입금", "출금", "서버",
        "ui", "ux", "인터페이스", "레이아웃", "화면", "디자인", "메뉴",
        "복잡", "숨겨", "찾기어려", "어디있",
        "알림", "푸시", "뜨질않", "안와요", "안떠",
        "안눌러짐", "안눌림", "안먹혀", "안먹힘", "기능이", "내부기능",
        "출석", "이벤트버튼",
    ],
    "결제": [
        "결제", "qr", "바코드", "nfc", "터치결제",
        "승인", "환불", "간편결제", "해외결제", "일시불",
        "결제속도", "결제 속도", "결제부분", "결제 부분", "결제바로가기",
        "결제오류", "결제 오류", "결제안", "결제가안", "바로결제", "결제취소",
        "결제인식", "결제창", "결제금액", "결제예정", "결제내역",
    ],
    "가입/인증": [
        "가입", "회원가입", "인증", "본인인증", "공인인증", "공동인증",
        "로그인", "비밀번호", "pin", "생체", "지문", "얼굴인식", "페이스",
        "otp", "ars", "sms", "문자인증", "계정", "아이디", "탈퇴",
    ],
    "앱구동": [
        "튕김", "튕겨", "꺼짐", "강제종료", "먹통",
        "멈춤", "버그", "설치", "재설치",
        "앱오류", "앱에러", "앱이오류", "앱이에러",
    ],
    "속도": [
        "느림", "느려", "지연", "딜레이", "버벅", "무거", "반응없",
        "오래걸림", "속도",
    ],
}

NEGATIVE_KEYWORDS = [
    "최악", "별로", "짜증", "실망", "불만", "화남", "못써", "쓰레기",
    "엉망", "제발", "도대체", "왜이래", "고쳐", "개선", "싫어",
    "불편", "이전이나아", "예전이나아", "예전이훨씬", "일부러불편",
    "not good", "terrible", "awful", "worst",
]
POSITIVE_KEYWORDS = [
    "좋아", "좋음", "편리", "편해", "만족", "훌륭", "최고", "완벽",
    "감사", "추천", "사랑", "유용", "쉬워", "간편", "깔끔", "잘됨",
    "칭찬", "대박", "굿", "good", "nice", "great", "빠름", "빨라", "빠르",
]


def classify_review(text, score=None):
    if not text or len(text.strip()) < 2:
        if score is not None:
            if score <= 2: return "기타(불만)"
            if score >= 4: return "기타(칭찬)"
        return "기타(알수없음)"
    t = text.lower()
    for category, keywords in PRIORITY_KEYWORDS.items():
        for kw in keywords:
            if kw in t:
                return category
    neg = sum(1 for kw in NEGATIVE_KEYWORDS if kw in t)
    pos = sum(1 for kw in POSITIVE_KEYWORDS if kw in t)
    if neg > pos: return "기타(불만)"
    if pos > neg: return "기타(칭찬)"
    if score is not None:
        if score <= 2: return "기타(불만)"
        if score >= 4: return "기타(칭찬)"
    return "기타(알수없음)"


# ══════════════════════════════════════════════════════
#  유틸
# ══════════════════════════════════════════════════════
def clean_text(value):
    if not isinstance(value, str):
        return value
    value = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', value)
    value = re.sub(r'[\U00010000-\U0010ffff]', '', value)
    return value


def to_utc(dt):
    if dt is None: return None
    if isinstance(dt, str):
        try: dt = datetime.fromisoformat(dt.replace("Z", "+00:00"))
        except: return None
    if dt.tzinfo is None:
        return dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc)


def in_range(dt, from_dt, to_dt):
    dt = to_utc(dt)
    if dt is None: return False
    return from_dt.date() <= dt.date() <= to_dt.date()


def get_date_range():
    if DAILY_MODE:
        from_dt = (datetime.now(tz=timezone.utc) - timedelta(days=DAILY_DAYS)).replace(
            hour=0, minute=0, second=0, microsecond=0)
        to_dt = datetime.now(tz=timezone.utc)
        print(f"  📅 일별 모드: {from_dt.strftime('%Y-%m-%d')} ~ {to_dt.strftime('%Y-%m-%d')} ({DAILY_DAYS}일치)")
    else:
        from_dt, to_dt = DATE_FROM, DATE_TO
        print(f"  📅 전체 모드: {from_dt.strftime('%Y-%m-%d')} ~ {to_dt.strftime('%Y-%m-%d')}")
    return from_dt, to_dt


# ══════════════════════════════════════════════════════
#  Google Play 공식 API 수집 (KB Pay)
# ══════════════════════════════════════════════════════
def fetch_gp_official_api(app, from_dt, to_dt):
    """Google Play 공식 API - 실시간 리뷰 수집"""
    name  = app["name"]
    gp_id = app["gp_id"]
    print(f"    [Android] {name} 공식 API 수집 중...")

    if not GOOGLE_API_AVAILABLE:
        print(f"    [Android] ❌ google-api-python-client 미설치 → pip install google-api-python-client google-auth")
        return []
    if not os.path.exists(GP_SERVICE_ACCOUNT_JSON):
        print(f"    [Android] ❌ 서비스 계정 JSON 없음: {GP_SERVICE_ACCOUNT_JSON}")
        return []

    try:
        creds   = service_account.Credentials.from_service_account_file(
            GP_SERVICE_ACCOUNT_JSON,
            scopes=["https://www.googleapis.com/auth/androidpublisher"]
        )
        service = build("androidpublisher", "v3", credentials=creds)
    except Exception as e:
        print(f"    [Android] ❌ 인증 실패: {e}")
        return []

    all_reviews = []
    seen_ids    = set()
    page_token  = None
    empty_pages = 0       # 연속 빈 페이지 카운트
    out_of_range_pages = 0  # 연속으로 범위 벗어난 페이지 카운트

    while True:
        try:
            kwargs = {"packageName": gp_id, "maxResults": 100}
            if page_token:
                kwargs["token"] = page_token

            resp  = service.reviews().list(**kwargs).execute()
            items = resp.get("reviews", [])

            if not items:
                empty_pages += 1
                if empty_pages >= 3:
                    break
                page_token = resp.get("tokenPagination", {}).get("nextPageToken")
                if not page_token:
                    break
                continue

            empty_pages = 0
            oldest = None
            in_range_count = 0

            for item in items:
                comments     = item.get("comments", [])
                if not comments: continue
                user_comment = comments[0].get("userComment", {})
                dev_comment  = comments[1].get("developerComment", {}) if len(comments) > 1 else {}
                seconds      = user_comment.get("lastModified", {}).get("seconds")
                at           = datetime.fromtimestamp(int(seconds), tz=timezone.utc) if seconds else None
                rid          = item.get("reviewId", "")

                if rid in seen_ids:
                    continue
                seen_ids.add(rid)

                if oldest is None or (at and at < oldest):
                    oldest = at

                # 범위 내 리뷰만 카운트
                if at and in_range(at, from_dt, to_dt):
                    in_range_count += 1

                all_reviews.append({
                    "reviewId":      rid,
                    "at":            at,
                    "score":         user_comment.get("starRating", 0),
                    "content":       user_comment.get("text", ""),
                    "userName":      item.get("authorName", ""),
                    "appVersion":    user_comment.get("appVersionName", ""),
                    "thumbsUpCount": user_comment.get("thumbsUpCount", 0),
                    "replyContent":  dev_comment.get("text", "") if dev_comment else "",
                })

            # 이 페이지에서 범위 내 리뷰가 0개이고
            # 가장 오래된 리뷰가 from_dt보다 훨씬 이전이면 중단
            if in_range_count == 0 and oldest and to_utc(oldest) < from_dt:
                out_of_range_pages += 1
                if out_of_range_pages >= 3:  # 3페이지 연속 범위 벗어나면 중단
                    break
            else:
                out_of_range_pages = 0

            page_token = resp.get("tokenPagination", {}).get("nextPageToken")
            if not page_token:
                break
            sleep(0.3)

        except Exception as e:
            print(f"    [Android] ❌ API 오류: {e}")
            break

    filtered = [r for r in all_reviews if in_range(r.get("at"), from_dt, to_dt)]
    print(f"    [Android] {name} → 전체 {len(all_reviews)}개 수집 / 기간 내 {len(filtered)}개 (공식 API · 실시간)")
    return filtered


# ══════════════════════════════════════════════════════
#  Google Play 스크래핑 수집 (삼성/신한/현대)
# ══════════════════════════════════════════════════════
def fetch_gp_scraper(app, from_dt, to_dt):
    """google-play-scraper - 스크래핑 방식 (1~3일 지연 있음)"""
    name  = app["name"]
    gp_id = app["gp_id"]
    print(f"    [Android] {name} 스크래핑 수집 중...")

    if not SCRAPER_AVAILABLE:
        print(f"    [Android] ❌ google-play-scraper 미설치 → pip install google-play-scraper")
        return []

    all_reviews = []
    seen_ids    = set()
    token       = None

    while True:
        try:
            result, token = gp_reviews(
                gp_id, lang=LANG, country=COUNTRY,
                sort=Sort.NEWEST, count=200,
                continuation_token=token
            )
        except Exception as e:
            print(f"    [Android] {name} ❌ 실패: {e}")
            break

        if not result:
            break

        oldest = None
        for r in result:
            rid = r.get("reviewId") or (str(r.get("userName","")) + str(r.get("at","")))
            if rid in seen_ids: continue
            seen_ids.add(rid)
            all_reviews.append(r)
            at = r.get("at")
            if oldest is None or (at and at < oldest):
                oldest = at

        if oldest and to_utc(oldest) < from_dt:
            break
        if not token or len(all_reviews) >= REVIEW_COUNT:
            break
        sleep(0.3)

    filtered = [r for r in all_reviews if in_range(r.get("at"), from_dt, to_dt)]
    print(f"    [Android] {name} → {len(filtered)}개 (스크래핑)")
    return filtered


# ══════════════════════════════════════════════════════
#  App Store 공식 API 수집 (KB Pay)
# ══════════════════════════════════════════════════════
def _get_asc_token():
    """App Store Connect JWT 토큰 생성"""
    if not JWT_AVAILABLE:
        return None
    if not os.path.exists(ASC_KEY_FILE):
        return None
    try:
        with open(ASC_KEY_FILE, "r") as f:
            private_key = f.read()
        payload = {
            "iss": ASC_ISSUER_ID,
            "exp": int(time.time()) + 1200,
            "aud": "appstoreconnect-v1",
        }
        token = jwt.encode(
            payload, private_key,
            algorithm="ES256",
            headers={"kid": ASC_KEY_ID}
        )
        return token
    except Exception as e:
        print(f"    [iOS] JWT 토큰 생성 실패: {e}")
        return None


def fetch_ios_official_api(app, from_dt, to_dt):
    """App Store Connect 공식 API - 실시간 리뷰 수집"""
    name   = app["name"]
    ios_id = app["ios_id"]
    print(f"    [iOS]     {name} 공식 API 수집 중...")

    token = _get_asc_token()
    if not token:
        print(f"    [iOS] ❌ JWT 토큰 없음 → ASC_ISSUER_ID / ASC_KEY_ID / apple_key.p8 확인")
        return []

    all_reviews = []
    url = f"https://api.appstoreconnect.apple.com/v1/apps/{ios_id}/customerReviews"
    params = {
        "sort":           "-createdDate",
        "limit":          200,
        "fields[customerReviews]": "rating,title,body,reviewerNickname,createdDate,response",
    }
    headers = {"Authorization": f"Bearer {token}"}

    while url:
        try:
            resp = requests.get(url, headers=headers, params=params, timeout=15)
            if resp.status_code == 401:
                print(f"    [iOS] ❌ 인증 실패 (401) → API 키 확인 필요")
                break
            data  = resp.json()
            items = data.get("data", [])
            if not items:
                break

            oldest = None
            for item in items:
                attrs = item.get("attributes", {})
                raw   = attrs.get("createdDate", "")
                at    = to_utc(raw) if raw else None

                if oldest is None or (at and at < oldest):
                    oldest = at

                all_reviews.append({
                    "date":    at,
                    "rating":  attrs.get("rating", 0),
                    "author":  attrs.get("reviewerNickname", ""),
                    "title":   attrs.get("title", ""),
                    "review":  attrs.get("body", ""),
                    "version": "",
                })

            if oldest and to_utc(oldest) < from_dt:
                break

            # 다음 페이지
            url    = data.get("links", {}).get("next")
            params = {}  # next URL에 이미 파라미터 포함
            sleep(0.3)

        except Exception as e:
            print(f"    [iOS] ❌ API 오류: {e}")
            break

    filtered = [r for r in all_reviews if in_range(r.get("date"), from_dt, to_dt)]
    print(f"    [iOS]     {name} → {len(filtered)}개 (공식 API · 실시간)")
    return filtered


# ══════════════════════════════════════════════════════
#  App Store RSS 스크래핑 (삼성/신한/현대)
# ══════════════════════════════════════════════════════
def fetch_ios_scraper(app, from_dt, to_dt):
    """
    App Store Connect 공식 API - 전체 앱 iOS 리뷰 수집
    Apple RSS 피드는 2024년부터 한국 데이터 미제공으로 공식 API로 대체
    """
    name   = app["name"]
    ios_id = app["ios_id"]
    print(f"    [iOS]     {name} App Store Connect API 수집 중...")

    token = _get_asc_token()
    if not token:
        print(f"    [iOS] ❌ JWT 토큰 없음 → ASC_ISSUER_ID / ASC_KEY_ID / apple_key.p8 확인")
        return []

    all_reviews = []
    url    = f"https://api.appstoreconnect.apple.com/v1/apps/{ios_id}/customerReviews"
    params = {
        "sort":   "-createdDate",
        "limit":  200,
        "fields[customerReviews]": "rating,title,body,reviewerNickname,createdDate,response",
    }
    headers = {"Authorization": f"Bearer {token}"}

    page_num = 0
    while url:
        try:
            resp = requests.get(url, headers=headers, params=params, timeout=15)

            if resp.status_code == 401:
                print(f"    [iOS] ❌ 인증 실패 (401) → API 키 재확인 필요")
                break
            if resp.status_code == 403:
                print(f"    [iOS] ❌ 권한 없음 (403) → App Store Connect 키 권한 확인")
                break
            if resp.status_code != 200:
                print(f"    [iOS] ❌ 오류 HTTP {resp.status_code}")
                break

            data   = resp.json()
            items  = data.get("data", [])
            page_num += 1

            if not items:
                break

            oldest = None
            out_of_range = 0
            for item in items:
                attrs = item.get("attributes", {})
                raw   = attrs.get("createdDate", "")
                at    = to_utc(raw) if raw else None

                if oldest is None or (at and at < oldest):
                    oldest = at

                if at and not in_range(at, from_dt, to_dt):
                    out_of_range += 1
                    continue

                all_reviews.append({
                    "date":    at,
                    "rating":  attrs.get("rating", 0),
                    "author":  attrs.get("reviewerNickname", ""),
                    "title":   attrs.get("title", ""),
                    "review":  attrs.get("body", ""),
                    "version": "",
                })

            # 3페이지 연속 범위 밖이면 중단
            if out_of_range >= len(items) and oldest and to_utc(oldest) < from_dt:
                break

            next_url = data.get("links", {}).get("next")
            url      = next_url if next_url else None
            params   = {}  # next URL에 파라미터 포함됨
            sleep(0.3)

        except Exception as e:
            print(f"    [iOS] ❌ API 오류: {e}")
            break

    print(f"    [iOS]     {name} → {len(all_reviews)}개 (App Store Connect API)")
    return all_reviews


# ══════════════════════════════════════════════════════
#  수집 라우터 - use_api 플래그에 따라 분기
# ══════════════════════════════════════════════════════
def fetch_google_play(app, from_dt, to_dt):
    """
    KB Pay      → Google Play 공식 API(최근 7일 실시간) + 스크래퍼(전체 기간) 병합
    삼성/신한/현대 → google-play-scraper 스크래핑 (1~3일 지연)
    """
    if app.get("use_api"):
        # 공식 API로 최근 7일 실시간 수집
        api_reviews     = fetch_gp_official_api(app, from_dt, to_dt)
        # 스크래퍼로 전체 기간 수집
        scraper_reviews = fetch_gp_scraper(app, from_dt, to_dt)

        # reviewId 기준 중복 제거 후 병합
        seen   = set()
        merged = []
        for r in api_reviews + scraper_reviews:
            rid = r.get("reviewId") or (str(r.get("userName","")) + str(r.get("at","")))
            if rid in seen:
                continue
            seen.add(rid)
            merged.append(r)

        print(f"    [Android] KB Pay → 공식API {len(api_reviews)}개 + 스크래퍼 {len(scraper_reviews)}개 → 병합 {len(merged)}개")
        return merged
    else:
        return fetch_gp_scraper(app, from_dt, to_dt)


def fetch_app_store(app, from_dt, to_dt):
    """
    KB Pay      → App Store Connect 공식 API (use_api=True)
    삼성/신한/현대 → iOS 수집 제외 (Apple RSS 미제공 / 공식 API 권한 없음)
    """
    if app.get("use_api"):
        return fetch_ios_scraper(app, from_dt, to_dt)
    else:
        print(f"    [iOS]     {app['name']} → iOS 수집 제외 (Android만 수집)")
        return []


# ══════════════════════════════════════════════════════
#  엑셀 헬퍼
# ══════════════════════════════════════════════════════
def make_header(ws, headers, col_widths):
    for col_idx, (h, w) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font      = HEADER_FONT
        cell.fill      = PatternFill("solid", start_color=HEADER_COLOR)
        cell.alignment = CENTER_ALIGN
        cell.border    = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[1].height = 22


def write_row(ws, row_idx, row_data, score, center_cols):
    row_fill = PatternFill("solid", start_color=STAR_COLORS.get(score, "FFFFFF"))
    for col_idx, value in enumerate(row_data, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=value)
        cell.border    = THIN_BORDER
        cell.fill      = row_fill
        cell.alignment = CENTER_ALIGN if col_idx in center_cols else LEFT_ALIGN
    ws.row_dimensions[row_idx].height = 40


def load_existing_ids(filename, sheet_name):
    existing = {}
    try:
        wb = openpyxl.load_workbook(filename)
        if sheet_name not in wb.sheetnames:
            return existing
        ws = wb[sheet_name]
        for row in ws.iter_rows(min_row=2):
            date_val = str(row[1].value or "")
            author   = str(row[6].value or "")
            content  = str(row[8].value or "")[:20]
            if date_val and author:
                uid = f"{date_val}_{author}_{content}"
                existing[uid] = row[0].row
    except:
        pass
    return existing


# ══════════════════════════════════════════════════════
#  통합 시트 저장
# ══════════════════════════════════════════════════════
def append_unified(ws, gp_data, ios_data, classify, existing):
    next_row     = ws.max_row + 1
    added        = 0
    updated      = 0
    collect_date = datetime.now().strftime("%Y-%m-%d")

    for r in gp_data:
        score    = r.get("score", 0)
        date_val = r.get("at")
        date_str = date_val.strftime("%Y-%m-%d") if date_val else ""
        content  = clean_text(r.get("content", ""))
        author   = clean_text(r.get("userName", ""))
        uid      = f"{date_str}_{author}_{content[:20]}"
        category = classify_review(content, score) if classify else "-"

        if uid in existing:
            ws.cell(row=existing[uid], column=4, value=category)
            updated += 1
            continue

        row_data = [
            next_row - 1, date_str, score, category,
            "Android", "Google Play", author, "",
            content,
            clean_text(r.get("replyContent") or ""),
            r.get("thumbsUpCount", 0),
            r.get("appVersion") or "",
            collect_date,
        ]
        write_row(ws, next_row, row_data, score, UNIFIED_CENTER)
        existing[uid] = next_row
        next_row += 1
        added    += 1

    for r in ios_data:
        score    = r.get("rating", 0)
        date_val = r.get("date")
        date_str = date_val.strftime("%Y-%m-%d") if date_val else ""
        content  = clean_text(r.get("review", ""))
        author   = clean_text(r.get("author", ""))
        uid      = f"{date_str}_{author}_{content[:20]}"
        category = classify_review(content, score) if classify else "-"

        if uid in existing:
            ws.cell(row=existing[uid], column=4, value=category)
            updated += 1
            continue

        row_data = [
            next_row - 1, date_str, score, category,
            "iOS", "App Store", author,
            clean_text(r.get("title", "")),
            content,
            "",
            "",
            r.get("version") or "",
            collect_date,
        ]
        write_row(ws, next_row, row_data, score, UNIFIED_CENTER)
        existing[uid] = next_row
        next_row += 1
        added    += 1

    print(f"    [통합] 신규 {added}개 추가 / 유형 업데이트 {updated}개")
    return added, updated


def refresh_summary(ws, ws_unified):
    ws.delete_rows(1, ws.max_row)
    make_header(ws, ["OS", "플랫폼", "별점", "리뷰 수", "비율"], [12, 14, 12, 10, 10])

    android_counts = Counter()
    ios_counts     = Counter()
    for row in ws_unified.iter_rows(min_row=2, values_only=True):
        if row[2] is None: continue
        os_val = str(row[4] or "")
        star   = row[2]
        if os_val == "Android": android_counts[star] += 1
        elif os_val == "iOS":   ios_counts[star]     += 1

    row_idx = 2
    for os_label, platform, counts in [
        ("Android", "Google Play", android_counts),
        ("iOS",     "App Store",   ios_counts),
    ]:
        total = sum(counts.values()) or 1
        for star in range(5, 0, -1):
            fill = PatternFill("solid", start_color=STAR_COLORS.get(star, "FFFFFF"))
            cnt  = counts.get(star, 0)
            for col, val in enumerate([os_label, platform, f"{'★'*star}", cnt, cnt/total], start=1):
                cell = ws.cell(row=row_idx, column=col, value=val)
                cell.fill = fill; cell.border = THIN_BORDER; cell.alignment = CENTER_ALIGN
                if col == 5: cell.number_format = "0.0%"
            row_idx += 1


def save_or_update_excel(app, gp_data, ios_data):
    date_suffix = f"{DATE_FROM.strftime('%Y%m%d')}_latest"
    filename    = f"{app['name']}_리뷰_{date_suffix}.xlsx"
    classify    = app["classify"]

    if not DAILY_MODE or not os.path.exists(filename):
        print(f"  📄 새 파일 생성: {filename}")
        wb     = openpyxl.Workbook()
        ws_all = wb.active
        ws_all.title = "전체 통합"
        make_header(ws_all, UNIFIED_HEADERS, UNIFIED_WIDTHS)
        wb.create_sheet("별점 요약")
        wb.save(filename)
    else:
        print(f"  📄 기존 파일에 추가: {filename}")

    wb     = openpyxl.load_workbook(filename)
    ws_all = wb["전체 통합"]

    all_ids        = load_existing_ids(filename, "전체 통합")
    added, updated = append_unified(ws_all, gp_data, ios_data, classify, all_ids)

    if "별점 요약" in wb.sheetnames:
        refresh_summary(wb["별점 요약"], ws_all)

    wb.save(filename)
    mode_str = "추가" if DAILY_MODE else "신규 저장"
    print(f"  → '{filename}' {mode_str} 완료 (신규 {added}개 / 업데이트 {updated}개)\n")


# ══════════════════════════════════════════════════════
#  메인
# ══════════════════════════════════════════════════════
def main():
    from_dt, to_dt = get_date_range()

    print("=" * 65)
    print(f"  카드사 앱 리뷰 수집기 ({'일별 추가 모드' if DAILY_MODE else '전체 수집 모드'})")
    print(f"  실행 시작: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"  수집 대상: {', '.join(a['name'] for a in APPS)}")
    print("=" * 65)

    for app in APPS:
        method = "공식 API" if app.get("use_api") else "스크래핑"
        print(f"\n▶ [{app['name']}] 수집 시작 ({method})...")
        gp_data  = fetch_google_play(app, from_dt, to_dt)
        ios_data = fetch_app_store(app, from_dt, to_dt)
        save_or_update_excel(app, gp_data, ios_data)

    print("=" * 65)
    print(f"✅ 전체 완료! ({datetime.now().strftime('%Y-%m-%d %H:%M:%S')})")
    print("=" * 65)


if __name__ == "__main__":
    main()
