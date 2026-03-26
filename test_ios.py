# -*- coding: utf-8 -*-
"""
App Store Connect API 연결 테스트
==================================
실행: python test_ios.py
"""
import requests, time, os, sys

# ── 설정 (card_review_scraper.py 와 동일하게 입력) ──────────
ASC_ISSUER_ID  = "69a6de74-4a64-47e3-e053-5b8c7c11a4d1"                  # App Store Connect Issuer ID
ASC_KEY_ID     = "GYN4ZJ455W"                     # App Store Connect Key ID
ASC_KEY_FILE   = "apple_key.p8"                    # 다운로드한 .p8 파일 경로
# ──────────────────────────────────────────────────────────────

APPS = [
    {"name": "KB Pay",   "ios_id": "695436326"},
    {"name": "삼성카드", "ios_id": "535125356"},
    {"name": "신한카드", "ios_id": "572462317"},
    {"name": "현대카드", "ios_id": "702653088"},
]

print("=" * 55)
print("  App Store Connect API 연결 테스트")
print("=" * 55)

# ── 1. PyJWT 설치 확인 ──
try:
    import jwt
    print("✅ PyJWT 설치 확인")
except ImportError:
    print("❌ PyJWT 미설치 → pip install PyJWT 실행 후 재시도")
    sys.exit(1)

# ── 2. .p8 파일 확인 ──
key_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ASC_KEY_FILE)
if not os.path.exists(key_path):
    print(f"❌ {ASC_KEY_FILE} 파일 없음")
    print(f"   찾는 경로: {key_path}")
    print(f"   apple_key.p8 파일을 이 폴더에 넣어주세요")
    sys.exit(1)
print(f"✅ {ASC_KEY_FILE} 파일 확인")

# ── 3. 설정값 확인 ──
if ASC_ISSUER_ID == "your-issuer-id":
    print("❌ ASC_ISSUER_ID 가 기본값입니다")
    print("   이 파일 상단 ASC_ISSUER_ID 에 실제 값을 입력해주세요")
    sys.exit(1)
if ASC_KEY_ID == "your-key-id":
    print("❌ ASC_KEY_ID 가 기본값입니다")
    print("   이 파일 상단 ASC_KEY_ID 에 실제 값을 입력해주세요")
    sys.exit(1)
print(f"✅ Issuer ID: {ASC_ISSUER_ID[:8]}...")
print(f"✅ Key ID: {ASC_KEY_ID}")

# ── 4. JWT 토큰 생성 ──
print("\n▶ JWT 토큰 생성 중...")
try:
    with open(key_path, "r") as f:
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
    print("✅ JWT 토큰 생성 성공")
except Exception as e:
    print(f"❌ JWT 토큰 생성 실패: {e}")
    print("   .p8 파일 내용이 올바른지 확인해주세요")
    sys.exit(1)

# ── 5. 앱별 API 호출 테스트 ──
print("\n▶ 앱별 API 호출 테스트...")
print("-" * 55)

headers = {"Authorization": f"Bearer {token}"}
success = 0

for app in APPS:
    print(f"\n[{app['name']}]  ios_id={app['ios_id']}")
    url = f"https://api.appstoreconnect.apple.com/v1/apps/{app['ios_id']}/customerReviews"
    params = {"sort": "-createdDate", "limit": 3}
    try:
        resp  = requests.get(url, headers=headers, params=params, timeout=15)
        print(f"  HTTP 상태: {resp.status_code}")

        if resp.status_code == 200:
            data  = resp.json()
            items = data.get("data", [])
            total = data.get("meta", {}).get("paging", {}).get("total", "?")
            print(f"  총 리뷰 수: {total}건")
            print(f"  수신 리뷰: {len(items)}건")
            if items:
                a = items[0].get("attributes", {})
                print(f"  최신 리뷰: ★{a.get('rating')} | {str(a.get('createdDate',''))[:10]} | {str(a.get('body',''))[:40]}")
            print(f"  결과: ✅ 정상")
            success += 1

        elif resp.status_code == 401:
            print(f"  결과: ❌ 인증 실패 (401)")
            print(f"  → Issuer ID / Key ID 확인 필요")

        elif resp.status_code == 403:
            print(f"  결과: ❌ 권한 없음 (403)")
            print(f"  → 이 앱이 해당 Apple Developer 계정 소속인지 확인")

        elif resp.status_code == 404:
            print(f"  결과: ❌ 앱 없음 (404)")
            print(f"  → ios_id {app['ios_id']} 가 이 계정 소속 앱이 아님")

        else:
            print(f"  결과: ❌ 오류 ({resp.status_code})")
            print(f"  응답: {resp.text[:100]}")

    except requests.exceptions.SSLError:
        print(f"  결과: ❌ SSL 오류 (회사 네트워크)")
        print(f"  → 개인 PC 또는 핫스팟으로 재시도")
    except requests.exceptions.ConnectionError:
        print(f"  결과: ❌ 연결 실패")
        print(f"  → 네트워크 확인")
    except Exception as e:
        print(f"  결과: ❌ 오류: {e}")

print("\n" + "=" * 55)
print(f"  결과: {success}/{len(APPS)} 성공")
if success == len(APPS):
    print("  모든 앱 API 연결 성공!")
elif success > 0:
    print("  일부 앱만 성공 (403/404는 계정 권한 문제)")
else:
    print("  연결 실패 — 위 오류 메시지 확인")
print("=" * 55)
