# -*- coding: utf-8 -*-
import streamlit as st
import os, sys, smtplib, importlib.util, base64
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Streamlit Secrets 우선, 없으면 환경변수
try:
    import streamlit as _st
    GMAIL_ADDRESS = _st.secrets.get("GMAIL_ADDRESS", os.environ.get("GMAIL_ADDRESS", ""))
    GMAIL_APP_PW  = _st.secrets.get("GMAIL_APP_PW",  os.environ.get("GMAIL_APP_PW",  ""))
    RECIPIENTS    = _st.secrets.get("RECIPIENTS",    os.environ.get("RECIPIENTS",    "")).split(",")
except:
    GMAIL_ADDRESS = os.environ.get("GMAIL_ADDRESS", "")
    GMAIL_APP_PW  = os.environ.get("GMAIL_APP_PW",  "")
    RECIPIENTS    = os.environ.get("RECIPIENTS",    "").split(",")

st.set_page_config(page_title="카드사 앱리뷰 자동화", page_icon="", layout="wide")

st.markdown("""
<style>
.main-title{font-size:24px;font-weight:600;color:#1A3C6B;margin-bottom:4px}
.sub-title{font-size:14px;color:#73726c;margin-bottom:24px}
.s-box{padding:12px 16px;border-radius:8px;margin:6px 0;font-size:14px}
.s-ok  {background:#E1F5EE;color:#0F6E56;border-left:3px solid #1D9E75}
.s-err {background:#FCEBEB;color:#A32D2D;border-left:3px solid #E24B4A}
.s-info{background:#E6F1FB;color:#185FA5;border-left:3px solid #378ADD}
.s-warn{background:#FAEEDA;color:#854F0B;border-left:3px solid #EF9F27}
.card{background:#f9f8f5;border-radius:10px;padding:16px;margin-bottom:12px}
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">카드사 앱리뷰 자동화 대시보드</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">KB Pay / 삼성카드 / 신한카드 / 현대카드</div>', unsafe_allow_html=True)
st.divider()

# ── 사이드바 ──
with st.sidebar:
    st.markdown("### 설정")
    mode = st.radio("수집 모드", ["전체 수집 (2개월치)", "Daily (최근 5일)"], index=1)
    st.markdown("---")
    st.markdown("### 이메일 설정")
    gmail_addr = st.text_input("발송 Gmail", value=GMAIL_ADDRESS)
    gmail_pw   = st.text_input("앱 비밀번호", value=GMAIL_APP_PW, type="password")
    rcpt_input = st.text_area("수신자 (줄바꿈 구분)", value="\n".join(r for r in RECIPIENTS if r))
    recipients = [r.strip() for r in rcpt_input.split("\n") if r.strip()]
    st.markdown("---")
    st.markdown("### 리포트 선택")
    send_monthly = st.checkbox("Monthly 리포트", value=True)
    send_daily   = st.checkbox("Daily 리포트",   value=True)
    st.markdown("---")
    st.markdown("### 대상 앱")
    apps_selected = st.multiselect(
        "수집할 앱",
        ["KB Pay", "삼성카드", "신한카드", "현대카드"],
        default=["KB Pay", "삼성카드", "신한카드", "현대카드"],
    )

# ── 요약 카드 ──
col1, col2, col3 = st.columns(3)
with col1:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown("#### 1. 리뷰 수집")
    st.markdown(f"**모드:** {mode}")
    st.markdown(f"**대상:** {', '.join(apps_selected)}")
    st.markdown('</div>', unsafe_allow_html=True)
with col2:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown("#### 2. 리포트 생성")
    rpts = []
    if send_monthly: rpts.append("Monthly")
    if send_daily:   rpts.append("Daily")
    st.markdown(f"**생성:** {', '.join(rpts) if rpts else '없음'}")
    st.markdown('</div>', unsafe_allow_html=True)
with col3:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown("#### 3. 이메일 발송")
    st.markdown(f"**수신자:** {len(recipients)}명")
    for r in recipients[:3]:
        st.markdown(f"- {r}")
    if len(recipients) > 3:
        st.markdown(f"- 외 {len(recipients)-3}명")
    st.markdown('</div>', unsafe_allow_html=True)

st.divider()

# ── 실행 버튼 ──
col_b1, col_b2, col_b3 = st.columns([1,2,1])
with col_b2:
    run_all     = st.button("수집 + 리포트 생성 + 이메일 발송", use_container_width=True, type="primary")
    c1, c2      = st.columns(2)
    with c1: run_collect = st.button("수집만", use_container_width=True)
    with c2: run_send    = st.button("발송만", use_container_width=True)


# ── 유틸 ──
def load_module(name, filename):
    path = os.path.join(BASE_DIR, filename)
    if not os.path.exists(path):
        raise FileNotFoundError(f"{filename} 파일을 찾을 수 없습니다: {path}")
    spec = importlib.util.spec_from_file_location(name, path)
    mod  = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def send_email_fn(subject, html_body, from_addr, pw, to_list, attachments=None):
    """
    이메일 발송 (HTML 본문 + 첨부파일 지원)
    attachments: [(파일경로, 파일명), ...] 형식
    """
    from email.mime.base import MIMEBase
    from email import encoders
    import mimetypes

    msg = MIMEMultipart("mixed")
    msg["Subject"] = subject
    msg["From"]    = from_addr
    msg["To"]      = ", ".join(to_list)

    # HTML 본문
    alt = MIMEMultipart("alternative")
    alt.attach(MIMEText(html_body, "html", "utf-8"))
    msg.attach(alt)

    # 첨부파일
    if attachments:
        for file_path, file_name in attachments:
            if not os.path.exists(file_path):
                continue
            mime_type, _ = mimetypes.guess_type(file_path)
            if mime_type is None:
                mime_type = "application/octet-stream"
            main_type, sub_type = mime_type.split("/", 1)
            with open(file_path, "rb") as f:
                part = MIMEBase(main_type, sub_type)
                part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", "attachment",
                           filename=("utf-8", "", file_name))
            msg.attach(part)

    try:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10)
    except Exception:
        server = smtplib.SMTP("smtp.gmail.com", 587, timeout=10)
        server.ehlo()
        server.starttls()
    server.login(from_addr, pw)
    server.sendmail(from_addr, to_list, msg.as_string())
    server.quit()


def get_download_link(html_content, filename, label):
    b64 = base64.b64encode(html_content.encode("utf-8")).decode()
    href = f'<a href="data:text/html;base64,{b64}" download="{filename}" style="display:inline-block;padding:8px 16px;background:#1A3C6B;color:#fff;border-radius:6px;text-decoration:none;font-size:13px">{label}</a>'
    return href


# ── 세션 상태 (리포트 저장) ──
if "monthly_html" not in st.session_state:
    st.session_state.monthly_html = None
if "daily_html" not in st.session_state:
    st.session_state.daily_html = None


# ── 파이프라인 ──
def run_pipeline(do_collect=True, do_report=True, do_send=True):
    log_box  = st.container()
    progress = st.progress(0, text="시작 중...")

    def log(msg, s="info"):
        cls = {"info":"s-info","ok":"s-ok","err":"s-err","warn":"s-warn"}.get(s,"s-info")
        log_box.markdown(f'<div class="s-box {cls}">{msg}</div>', unsafe_allow_html=True)

    # STEP 1: 수집
    if do_collect:
        log("리뷰 수집 시작...", "info")
        progress.progress(10, text="리뷰 수집 중...")
        try:
            sys.argv = ["card_review_scraper.py", "--daily"] if "Daily" in mode else ["card_review_scraper.py"]
            scraper  = load_module("card_review_scraper", "card_review_scraper.py")
            from_dt, to_dt = scraper.get_date_range()
            for app in scraper.APPS:
                if app["name"] not in apps_selected:
                    continue
                log(f"{app['name']} 수집 중...", "info")
                gp_data  = scraper.fetch_google_play(app, from_dt, to_dt)
                ios_data = scraper.fetch_app_store(app, from_dt, to_dt)
                scraper.save_or_update_excel(app, gp_data, ios_data)
                log(f"{app['name']} 완료 (Android {len(gp_data)}개 / iOS {len(ios_data)}개)", "ok")
            progress.progress(50, text="수집 완료!")
            log("전체 수집 완료!", "ok")
        except Exception as e:
            log(f"수집 오류: {e}", "err")
            return

    # STEP 2: 리포트 생성
    if do_report:
        log("리포트 생성 중... (AI 분석 포함, 1~2분 소요)", "info")
        progress.progress(65, text="리포트 생성 중...")
        try:
            generator = load_module("generate_report", "generate_report.py")
            out_path  = generator.main()
            with open(out_path, "r", encoding="utf-8") as f:
                full_html = f.read()
            st.session_state.monthly_html = full_html if send_monthly else None
            st.session_state.daily_html   = full_html if send_daily   else None
            log(f"리포트 생성 완료! ({os.path.basename(out_path)})", "ok")
            progress.progress(75, text="리포트 생성 완료!")
        except Exception as e:
            log(f"리포트 생성 오류: {e}", "err")

    # STEP 3: 이메일 발송
    if do_send:
        if not gmail_addr:
            log("Gmail 주소를 사이드바에서 입력해주세요.", "err"); return
        if not gmail_pw:
            log("앱 비밀번호를 사이드바에서 입력해주세요.", "err"); return
        if not recipients:
            log("수신자를 사이드바에서 입력해주세요.", "err"); return

        log("이메일 발송 중...", "info")
        progress.progress(85, text="이메일 발송 중...")
        today     = datetime.now().strftime("%Y-%m-%d")
        today_fmt = datetime.now().strftime("%Y%m%d")
        try:
            # 첨부파일 수집
            # 1. 엑셀 파일 (앱별 리뷰 전체)
            xlsx_files = sorted(
                [f for f in os.listdir(BASE_DIR) if f.endswith(".xlsx")],
                reverse=True
            )
            attachments = []
            for xf in xlsx_files:
                attachments.append((os.path.join(BASE_DIR, xf), xf))

            # 2. HTML 리포트 파일
            html_report = os.path.join(BASE_DIR, f"report_{today_fmt}.html")
            if os.path.exists(html_report):
                attachments.append((html_report, f"카드사앱리뷰_리포트_{today_fmt}.html"))

            attach_info = f" (첨부: 엑셀 {len(xlsx_files)}개 + HTML 1개)" if attachments else ""

            if st.session_state.monthly_html and send_monthly:
                send_email_fn(
                    f"[카드사 앱리뷰] Monthly Report ({today})",
                    st.session_state.monthly_html,
                    gmail_addr, gmail_pw, recipients,
                    attachments=attachments
                )
                log(f"Monthly 리포트 발송 완료 ({len(recipients)}명){attach_info}", "ok")

            if st.session_state.daily_html and send_daily:
                send_email_fn(
                    f"[카드사 앱리뷰] Daily Report ({today})",
                    st.session_state.daily_html,
                    gmail_addr, gmail_pw, recipients,
                    attachments=attachments
                )
                log(f"Daily 리포트 발송 완료 ({len(recipients)}명){attach_info}", "ok")

            progress.progress(100, text="완료!")
            log(f"전체 완료! ({datetime.now().strftime('%H:%M:%S')})", "ok")
        except smtplib.SMTPAuthenticationError:
            log("Gmail 인증 실패. 앱 비밀번호를 확인해주세요.", "err")
        except Exception as e:
            log(f"이메일 발송 오류: {e}", "err")


# ── 버튼 이벤트 ──
if run_all:
    st.markdown("### 실행 로그")
    run_pipeline(do_collect=True, do_report=True, do_send=True)
elif run_collect:
    st.markdown("### 실행 로그")
    run_pipeline(do_collect=True, do_report=False, do_send=False)
elif run_send:
    st.markdown("### 실행 로그")
    run_pipeline(do_collect=False, do_report=True, do_send=True)


# ── 리포트 미리보기 + 다운로드 ──
if st.session_state.monthly_html or st.session_state.daily_html:
    st.divider()
    st.markdown("### 리포트 미리보기 / 다운로드")

    today_str = datetime.now().strftime("%Y%m%d")
    tabs = []
    if st.session_state.daily_html:   tabs.append("Daily 리포트")
    if st.session_state.monthly_html: tabs.append("Monthly 리포트")

    tab_objs = st.tabs(tabs)
    tab_idx  = 0

    if st.session_state.daily_html:
        with tab_objs[tab_idx]:
            col_d1, col_d2 = st.columns([1, 4])
            with col_d1:
                st.markdown(
                    get_download_link(
                        st.session_state.daily_html,
                        f"Daily_Report_{today_str}.html",
                        "HTML 다운로드"
                    ),
                    unsafe_allow_html=True
                )
            with col_d2:
                if recipients and gmail_addr and gmail_pw:
                    if st.button("이메일 재발송 (Daily)", key="resend_daily"):
                        try:
                            today_fmt2 = datetime.now().strftime("%Y%m%d")
                            att = [(os.path.join(BASE_DIR, f), f) for f in os.listdir(BASE_DIR) if f.endswith(".xlsx")]
                            html_r = os.path.join(BASE_DIR, f"report_{today_fmt2}.html")
                            if os.path.exists(html_r): att.append((html_r, f"카드사앱리뷰_리포트_{today_fmt2}.html"))
                            send_email_fn(
                                f"[카드사 앱리뷰] Daily Report ({today_str})",
                                st.session_state.daily_html, gmail_addr, gmail_pw, recipients,
                                attachments=att
                            )
                            st.success(f"발송 완료 ({len(recipients)}명) - 엑셀 {len([f for f in os.listdir(BASE_DIR) if f.endswith('.xlsx')])}개 첨부")
                        except Exception as e:
                            st.error(f"발송 오류: {e}")
            st.markdown("---")
            st.components.v1.html(st.session_state.daily_html, height=900, scrolling=True)
        tab_idx += 1

    if st.session_state.monthly_html:
        with tab_objs[tab_idx]:
            col_m1, col_m2 = st.columns([1, 4])
            with col_m1:
                st.markdown(
                    get_download_link(
                        st.session_state.monthly_html,
                        f"Monthly_Report_{today_str}.html",
                        "HTML 다운로드"
                    ),
                    unsafe_allow_html=True
                )
            with col_m2:
                if recipients and gmail_addr and gmail_pw:
                    if st.button("이메일 재발송 (Monthly)", key="resend_monthly"):
                        try:
                            today_fmt2 = datetime.now().strftime("%Y%m%d")
                            att = [(os.path.join(BASE_DIR, f), f) for f in os.listdir(BASE_DIR) if f.endswith(".xlsx")]
                            html_r = os.path.join(BASE_DIR, f"report_{today_fmt2}.html")
                            if os.path.exists(html_r): att.append((html_r, f"카드사앱리뷰_리포트_{today_fmt2}.html"))
                            send_email_fn(
                                f"[카드사 앱리뷰] Monthly Report ({today_str})",
                                st.session_state.monthly_html, gmail_addr, gmail_pw, recipients,
                                attachments=att
                            )
                            st.success(f"발송 완료 ({len(recipients)}명) - 엑셀 {len([f for f in os.listdir(BASE_DIR) if f.endswith('.xlsx')])}개 첨부")
                        except Exception as e:
                            st.error(f"발송 오류: {e}")
            st.markdown("---")
            st.components.v1.html(st.session_state.monthly_html, height=900, scrolling=True)


# ── 수집된 파일 목록 ──
st.divider()
st.markdown("### 수집된 파일")
xlsx_files = [f for f in os.listdir(BASE_DIR) if f.endswith(".xlsx")]
if xlsx_files:
    for f in sorted(xlsx_files):
        fpath = os.path.join(BASE_DIR, f)
        size  = os.path.getsize(fpath) // 1024
        mtime = datetime.fromtimestamp(os.path.getmtime(fpath)).strftime("%Y-%m-%d %H:%M")
        c1, c2, c3 = st.columns([3,1,1])
        with c1: st.markdown(f"**{f}**")
        with c2: st.markdown(f"`{size} KB`")
        with c3: st.markdown(f"`{mtime}`")
else:
    st.markdown('<div class="s-box s-warn">아직 수집된 파일이 없습니다.</div>', unsafe_allow_html=True)
