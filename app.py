import streamlit as st
import calendar
import html
import io
import json
import os
import urllib.request
from datetime import date, datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ==========================================================
# 기본 설정 및 상수
# ==========================================================
st.set_page_config(
    page_title="중보기도",
    page_icon="🙏",
    layout="centered",
    initial_sidebar_state="collapsed"
)

DATA_FILE = "prayer_data.json"
RESET_DATE = date(2027, 1, 1)

DEFAULT_DATA = {
    "start_date": date.today().strftime("%Y-%m-%d"),
    "leader_names": ["구역장"],
    "leader_pin": "1234",
    "reset_2027_done": False,
    "daily_memos": {
        "date": date.today().strftime("%Y-%m-%d"),
        "items": []
    },
    "families": [
        {
            "name": "김선규 & 김소희 집사님 가정",
            "prayer": "1. 가정의 화목과 감사가 넘치도록\n2. 온 가족이 영육 간에 강건하도록"
        },
        {
            "name": "김원준 & 신혜경 집사님 가정",
            "prayer": "1. 직장과 가정의 모든 일에 지혜를 주시도록\n2. 자녀들이 주님 안에서 잘 성장하도록"
        },
        {
            "name": "김지영 집사님 가정",
            "prayer": "1. 날마다 말씀을 통해 영의 양식을 잘 채우도록\n2. 가족 모두 예배의 자리를 지키도록"
        },
        {
            "name": "손주형 집사님 가정",
            "prayer": "1. 맡겨진 일과 사역을 기쁨으로 감당하도록\n2. 환절기 가족 건강을 지켜주시도록"
        },
        {
            "name": "원재연 & 송숙연 집사님 가정",
            "prayer": "1. 결정하기 전에 기도하고 행동하기 전에 기도하는 삶을 살도록\n2. 가족 모두 평안과 감사가 넘치도록"
        }
    ],
    "reports": {}
}

# 모바일 앱 느낌의 다크 블루 커스텀 CSS (상단 잘림 방지 포함)
st.markdown("""
<style>
    /* Streamlit 기본 상단 바 숨김 (타이틀 잘림 방지) */
    header[data-testid="stHeader"] {
        display: none;
    }
    .stApp {
        background: linear-gradient(180deg, #102140 0%, #1B3664 100%);
        color: white;
    }
    .block-container {
        max-width: 440px;
        padding-top: 1.0rem;
        padding-bottom: 2rem;
    }
    .header-box {
        background: #1B3664;
        border: 2px solid #8AB4F8;
        border-radius: 18px;
        padding: 10px;
        text-align: center;
        font-size: 20px;
        font-weight: bold;
        color: white;
        margin-bottom: 8px;
    }
    /* 날씨/한마디 팝오버 버튼을 배지 모양으로 스타일링 */
    div[data-testid="stPopover"] > button {
        background: #14284B !important;
        border: 1.5px solid #8AB4F8 !important;
        border-radius: 14px !important;
        color: #FFD966 !important;
        font-weight: bold !important;
        padding: 6px 12px !important;
    }
    .lock-card {
        background: #14284B;
        border: 1.5px solid #8AB4F8;
        border-radius: 16px;
        padding: 20px 16px;
        text-align: center;
        margin-top: 20px;
        margin-bottom: 16px;
    }
    /* 전체 화면 기도문 읽기 카드 */
    .fullscreen-title {
        background: #1B3664;
        border: 1.5px solid #FFD966;
        border-radius: 12px;
        padding: 12px 14px;
        text-align: center;
        font-size: 17px;
        font-weight: bold;
        color: #FFD966;
        margin-bottom: 14px;
    }
    .fullscreen-prayer {
        background: #14284B;
        border: 1px solid #4A72B2;
        border-radius: 14px;
        padding: 20px 18px;
        font-size: 16px;
        line-height: 1.85;
        color: #FFFFFF;
        white-space: pre-wrap;
        min-height: 62vh;
    }
    .cal-table {
        width: 100%;
        border-collapse: collapse;
        text-align: center;
        background: #234278;
        border-radius: 8px;
        overflow: hidden;
        font-size: 13px;
    }
    .cal-table th {
        padding: 6px 2px;
        background: #1B3664;
        color: #D9E6FF;
    }
    .cal-table td {
        padding: 6px 2px;
        color: white;
    }
    .cal-checked {
        background: #FFD966 !important;
        color: #102140 !important;
        font-weight: bold;
        border-radius: 6px;
    }
    .cal-selected {
        border: 2px solid #8AB4F8;
        border-radius: 6px;
    }
    .stat-card {
        background: #2C528E;
        border-radius: 10px;
        padding: 10px;
        text-align: center;
        border: 1px solid #4A72B2;
    }
    .test-banner {
        background: #2F5597;
        color: #FFD966;
        text-align: center;
        padding: 6px;
        border-radius: 8px;
        font-size: 12px;
        font-weight: bold;
        margin-bottom: 10px;
    }
</style>
""", unsafe_allow_html=True)


# ==========================================================
# Secrets 조회 및 입장 비밀번호 잠금 화면
# ==========================================================
def get_secret(key, default=""):
    try:
        return str(st.secrets[key])
    except Exception:
        return default


def check_app_password():
    if st.session_state.get("authenticated", False):
        return True

    app_pw = get_secret("APP_PASSWORD", "0000")

    st.markdown("<div class='header-box'>🙏 중 보 기 도</div>", unsafe_allow_html=True)
    st.markdown(
        "<div class='lock-card'>"
        "<div style='font-size:17px; font-weight:bold; color:#FFD966; margin-bottom:6px;'>🔒 구역원 전용 공간</div>"
        "<div style='font-size:13px; color:#D9E6FF;'>입장 비밀번호를 입력해 주세요.</div>"
        "</div>",
        unsafe_allow_html=True
    )

    with st.form("login_form"):
        pw_input = st.text_input(
            "비밀번호", type="password",
            placeholder="비밀번호 입력", label_visibility="collapsed"
        )
        submitted = st.form_submit_button("입장하기", use_container_width=True, type="primary")

        if submitted:
            if pw_input.strip() == app_pw:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("비밀번호가 올바르지 않습니다.")

    return False


if not check_app_password():
    st.stop()


# ==========================================================
# 데이터 로드/저장 및 유틸리티
# ==========================================================
def load_data():
    if not os.path.exists(DATA_FILE):
        data = json.loads(json.dumps(DEFAULT_DATA))
        if date.today() >= RESET_DATE:
            data["reset_2027_done"] = True
            data["start_date"] = RESET_DATE.strftime("%Y-%m-%d")
        save_data(data)
        return data

    with open(DATA_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    # 2027.01.01 자동 초기화
    if date.today() >= RESET_DATE and not data.get("reset_2027_done", False):
        backup_file = "prayer_data_2026_test_backup.json"
        if not os.path.exists(backup_file):
            with open(backup_file, "w", encoding="utf-8") as bf:
                json.dump(data, bf, ensure_ascii=False, indent=2)
        data["reports"] = {}
        data["start_date"] = RESET_DATE.strftime("%Y-%m-%d")
        data["reset_2027_done"] = True
        save_data(data)

    # 자정 공유 문구 초기화
    today_str = date.today().strftime("%Y-%m-%d")
    if data.get("daily_memos", {}).get("date") != today_str:
        data["daily_memos"] = {"date": today_str, "items": []}
        save_data(data)

    return data


def save_data(data):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


@st.cache_data(ttl=600)
def fetch_weather(lat=37.5509, lon=126.8495):
    url = (
        f"https://api.open-meteo.com/v1/forecast?"
        f"latitude={lat}&longitude={lon}&current_weather=true&timezone=Asia%2FSeoul"
    )
    try:
        with urllib.request.urlopen(url, timeout=5) as res:
            w = json.loads(res.read().decode("utf-8"))["current_weather"]
            temp = w["temperature"]
            code = w["weathercode"]
            is_day = w.get("is_day", 1) == 1
            if code == 0:
                desc = "☀️ 맑음" if is_day else "🌙 맑음"
            elif code in (1, 2, 3):
                desc = "⛅ 구름/흐림" if is_day else "☁️ 구름/흐림"
            elif code in (45, 48):
                desc = "🌫️ 안개"
            elif code in (51, 53, 55, 61, 63, 65, 80, 81, 82):
                desc = "🌧️ 비"
            elif code in (71, 73, 75, 77, 85, 86):
                desc = "❄️ 눈"
            elif code in (95, 96, 99):
                desc = "⛈️ 뇌우"
            else:
                desc = "🌤️ 보통"
            return f"{desc}  {temp}°C"
    except Exception:
        return "날씨 정보 없음"


def get_rotated_families(data, day_offset=0):
    start_dt = datetime.strptime(data["start_date"], "%Y-%m-%d").date()
    current_dt = date.today() + timedelta(days=day_offset)
    days_passed = (current_dt - start_dt).days
    families = data["families"]
    shift = days_passed % len(families)
    rotated = families[shift:] + families[:shift] if shift != 0 else list(families)
    return rotated, current_dt


def render_html_calendar(year, month, checked_dates, selected_date_str):
    cal = calendar.Calendar(firstweekday=6)
    weeks = cal.monthdayscalendar(year, month)
    html_str = "<table class='cal-table'><tr>"
    for i, d in enumerate(["일", "월", "화", "수", "목", "금", "토"]):
        color = "#FF9999" if i == 0 else ("#99CCFF" if i == 6 else "#D9E6FF")
        html_str += f"<th style='color:{color}'>{d}</th>"
    html_str += "</tr>"

    for week in weeks:
        html_str += "<tr>"
        for day in week:
            if day == 0:
                html_str += "<td></td>"
            else:
                d_str = f"{year}-{month:02d}-{day:02d}"
                cls = []
                if d_str in checked_dates:
                    cls.append("cal-checked")
                if d_str == selected_date_str:
                    cls.append("cal-selected")
                cls_attr = f" class='{' '.join(cls)}'" if cls else ""
                html_str += f"<td{cls_attr}>{day}</td>"
        html_str += "</tr>"
    html_str += "</table>"
    return html_str


def create_excel_bytes(data):
    wb = Workbook()
    header_fill = PatternFill("solid", fgColor="1B3664")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    total_fill = PatternFill("solid", fgColor="FFF2CC")
    bold_font = Font(name="맑은 고딕", size=10, bold=True)
    normal_font = Font(name="맑은 고딕", size=10)
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    ws1 = wb.active
    ws1.title = "개인별_누적요약"
    ws1.append(["이름", "기록일수", "통독(장)", "필사(장)", "봉사(회)"])

    reports = data.get("reports", {})
    row_idx = 2
    for name, user_recs in sorted(reports.items()):
        days = sum(1 for r in user_recs.values() if (r.get("reading", 0) + r.get("copying", 0) + r.get("service", 0)) > 0)
        r_tot = sum(r.get("reading", 0) for r in user_recs.values())
        c_tot = sum(r.get("copying", 0) for r in user_recs.values())
        s_tot = sum(r.get("service", 0) for r in user_recs.values())
        ws1.append([name, days, r_tot, c_tot, s_tot])
        row_idx += 1

    last_row = row_idx - 1
    if last_row >= 2:
        ws1.append(["전체 합계", f"=SUM(B2:B{last_row})", f"=SUM(C2:C{last_row})", f"=SUM(D2:D{last_row})", f"=SUM(E2:E{last_row})"])
    else:
        ws1.append(["전체 합계", 0, 0, 0, 0])

    for r in range(1, ws1.max_row + 1):
        for c in range(1, 6):
            cell = ws1.cell(r, c)
            cell.border, cell.alignment = border, center
            if r == 1:
                cell.fill, cell.font = header_fill, header_font
            elif r == ws1.max_row:
                cell.fill, cell.font = total_fill, bold_font
            else:
                cell.font = normal_font
    for col_letter, width in [("A", 14), ("B", 12), ("C", 12), ("D", 12), ("E", 12)]:
        ws1.column_dimensions[col_letter].width = width

    ws2 = wb.create_sheet("일자별_상세기록")
    ws2.append(["날짜", "이름", "통독(장)", "필사(장)", "봉사(회)"])
    detail_rows = []
    for name, user_recs in reports.items():
        for d_str, rec in user_recs.items():
            rv, cv, sv = rec.get("reading", 0), rec.get("copying", 0), rec.get("service", 0)
            if (rv + cv + sv) > 0:
                detail_rows.append((d_str, name, rv, cv, sv))
    detail_rows.sort(key=lambda x: (x[0], x[1]))
    for d_row in detail_rows:
        ws2.append(list(d_row))

    for r in range(1, ws2.max_row + 1):
        for c in range(1, 6):
            cell = ws2.cell(r, c)
            cell.border, cell.alignment = border, center
            cell.fill = header_fill if r == 1 else PatternFill(fill_type=None)
            cell.font = header_font if r == 1 else normal_font
    for col_letter, width in [("A", 14), ("B", 14), ("C", 12), ("D", 12), ("E", 12)]:
        ws2.column_dimensions[col_letter].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================================
# 세션 상태 초기화
# ==========================================================
data = load_data()

if "day_offset" not in st.session_state:
    st.session_state.day_offset = 0
if "selected_fam_idx" not in st.session_state:
    st.session_state.selected_fam_idx = 0
if "my_name" not in st.session_state:
    st.session_state.my_name = ""
if "leader_verified" not in st.session_state:
    st.session_state.leader_verified = False
if "badge_tick" not in st.session_state:
    st.session_state.badge_tick = 0
if "fullscreen_prayer" not in st.session_state:
    st.session_state.fullscreen_prayer = False


# ==========================================================
# 전체 화면 기도문 보기 모드
# ==========================================================
if st.session_state.fullscreen_prayer:
    rotated, _ = get_rotated_families(data, st.session_state.day_offset)
    idx = st.session_state.selected_fam_idx % len(rotated)
    fam = rotated[idx]
    is_today = (idx == 0)

    if st.button("← 뒤로가기", use_container_width=True):
        st.session_state.fullscreen_prayer = False
        st.rerun()

    prefix = "✨ 오늘의 기도  " if is_today else "🙏 "
    st.markdown(f"<div class='fullscreen-title'>{prefix}{html.escape(fam['name'])}</div>", unsafe_allow_html=True)
    safe_prayer = html.escape(fam["prayer"])
    st.markdown(f"<div class='fullscreen-prayer'>{safe_prayer}</div>", unsafe_allow_html=True)
    st.stop()


# ==========================================================
# 상단 헤더 & 클릭 가능한 날씨/한마디 배지 (1분 자동 순환)
# ==========================================================
st.markdown("<div class='header-box'>🙏 중 보 기 도</div>", unsafe_allow_html=True)

@st.fragment(run_every=60)
def weather_memo_banner():
    cur_data = load_data()
    memos = cur_data["daily_memos"]["items"]
    weather_txt = fetch_weather()
    total_slots = 1 + len(memos)
    idx = st.session_state.badge_tick % total_slots
    st.session_state.badge_tick += 1

    if idx == 0 or not memos:
        badge_label = f"{weather_txt}  ✏️"
    else:
        badge_label = f"💬 {memos[idx - 1]}"

    # 날씨/문구 배지를 클릭하면 바로 오늘의 한마디 입력 팝업 표시
    with st.popover(badge_label, use_container_width=True):
        st.caption("구역원들과 나눌 오늘의 한마디를 남겨주세요. (1분마다 순환 · 자정 초기화)")
        memo_in = st.text_input("오늘의 한마디", placeholder="예: 힘내라 화이팅!", label_visibility="collapsed", key="memo_pop_in")
        if st.button("✔ 문구 등록", use_container_width=True, type="primary", key="memo_pop_btn"):
            if memo_in.strip():
                cur_data["daily_memos"]["items"].append(memo_in.strip())
                save_data(cur_data)
                st.session_state.badge_tick = len(cur_data["daily_memos"]["items"])
                st.rerun()

weather_memo_banner()

# 메인 내비게이션 탭 ('신앙 보고서' -> '보고서')
tab_prayer, tab_order, tab_report = st.tabs(["🙏 오늘의 기도", "📋 전체 순서", "📊 보고서"])


# ==========================================================
# 탭 1: 오늘의 중보기도
# ==========================================================
with tab_prayer:
    rotated, current_dt = get_rotated_families(data, st.session_state.day_offset)
    idx = st.session_state.selected_fam_idx % len(rotated)
    fam = rotated[idx]
    is_today = (idx == 0)

    prefix = "✨ 오늘의 기도  " if is_today else "🙏 "
    # 오늘의 기도 칸 클릭 시 기도문 전체 화면으로 전환
    if st.button(f"{prefix}{fam['name']}  🔍", use_container_width=True, key="open_full_btn"):
        st.session_state.fullscreen_prayer = True
        st.rerun()

    edited_prayer = st.text_area(
        "기도제목", value=fam["prayer"], height=300, label_visibility="collapsed"
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("✔ 기도제목 저장", use_container_width=True, type="primary"):
            fam["prayer"] = edited_prayer.strip()
            save_data(data)
            st.success("저장되었습니다!")
    with col2:
        if st.button("▶ 다음 날 미리보기", use_container_width=True):
            st.session_state.day_offset += 1
            st.session_state.selected_fam_idx = 0
            st.rerun()

    if st.session_state.day_offset > 0:
        if st.button("오늘로 복귀", use_container_width=True):
            st.session_state.day_offset = 0
            st.session_state.selected_fam_idx = 0
            st.rerun()


# ==========================================================
# 탭 2: 전체 기도 순서 목록
# ==========================================================
with tab_order:
    rotated, current_dt = get_rotated_families(data, st.session_state.day_offset)
    st.caption("가정을 클릭하면 해당 가정의 기도문으로 이동합니다.")

    for i, f_item in enumerate(rotated):
        sched_date = (current_dt + timedelta(days=i)).strftime("%Y%m%d")
        c1, c2 = st.columns([3, 1])
        with c1:
            label = f"✨ {f_item['name']}" if i == 0 else f_item["name"]
            if st.button(label, key=f"ord_{i}", use_container_width=True):
                st.session_state.selected_fam_idx = i
                st.session_state.fullscreen_prayer = True
                st.rerun()
        with c2:
            st.markdown(f"<div style='padding-top:8px; text-align:right; font-weight:bold;'>{sched_date}</div>", unsafe_allow_html=True)


# ==========================================================
# 탭 3: 보고서 (개인 입력 / 익명 total / 구역장 엑셀)
# ==========================================================
with tab_report:
    if date.today() < RESET_DATE:
        st.markdown("<div class='test-banner'>🧪 12월 테스트 기간입니다 (2027.01.01 기록 자동 초기화)</div>", unsafe_allow_html=True)

    if not st.session_state.my_name:
        name_in = st.text_input("📱 보고서에 사용할 본인 이름(또는 별명)을 입력하세요")
        if st.button("✔ 이름 등록", use_container_width=True, type="primary"):
            if name_in.strip():
                st.session_state.my_name = name_in.strip()
                st.rerun()
    else:
        my_name = st.session_state.my_name
        top_c1, top_c2 = st.columns([2, 1])
        with top_c1:
            st.markdown(f"**👤 현재 사용자:** `{my_name}`")
        with top_c2:
            with st.popover("✏️ 이름변경"):
                new_n = st.text_input("새 이름", value=my_name)
                if st.button("변경 저장"):
                    new_n = new_n.strip()
                    if new_n and new_n != my_name:
                        reps = data["reports"]
                        if my_name in reps:
                            old_recs = reps.pop(my_name)
                            reps[new_n] = {**reps.get(new_n, {}), **old_recs}
                        save_data(data)
                        st.session_state.my_name = new_n
                        st.rerun()

        sub_tabs = [my_name, "total"]
        is_leader = my_name in data.get("leader_names", [])
        if is_leader:
            sub_tabs.append("👑 구역장")

        selected_sub = st.radio("보고서 메뉴", sub_tabs, horizontal=True, label_visibility="collapsed")

        # --- 내 기록 입력 ---
        if selected_sub == my_name:
            sel_dt = st.date_input("날짜 선택", value=date.today())
            sel_str = sel_dt.strftime("%Y-%m-%d")
            my_recs = data["reports"].get(my_name, {})
            day_rec = my_recs.get(sel_str, {"reading": 0, "copying": 0, "service": 0})

            c_r, c_c, c_s = st.columns(3)
            with c_r:
                r_val = st.number_input("1. 통독(장)", min_value=0, value=int(day_rec.get("reading", 0)))
            with c_c:
                c_val = st.number_input("2. 필사(장)", min_value=0, value=int(day_rec.get("copying", 0)))
            with c_s:
                s_val = st.number_input("3. 봉사(회)", min_value=0, value=int(day_rec.get("service", 0)))

            if st.button("✔ 오늘 기록 저장", use_container_width=True, type="primary"):
                if my_name not in data["reports"]:
                    data["reports"][my_name] = {}
                data["reports"][my_name][sel_str] = {"reading": r_val, "copying": c_val, "service": s_val}
                save_data(data)
                st.success(f"{sel_str} 기록이 저장되었습니다!")
                st.rerun()

            checked = {d for d, rec in my_recs.items() if (rec.get("reading", 0) + rec.get("copying", 0) + rec.get("service", 0)) > 0}
            st.markdown(f"**📅 {sel_dt.year}.{sel_dt.month:02d} 체크 현황**")
            st.markdown(render_html_calendar(sel_dt.year, sel_dt.month, checked, sel_str), unsafe_allow_html=True)

        # --- 익명 total 합계 ---
        elif selected_sub == "total":
            st.info("🔒 구역 전체 합계만 표시됩니다 (개인별 기록 비공개)")
            sel_dt = st.date_input("조회 날짜", value=date.today(), key="tot_dt")
            sel_str = sel_dt.strftime("%Y-%m-%d")

            day_tot = {"reading": 0, "copying": 0, "service": 0}
            all_tot = {"reading": 0, "copying": 0, "service": 0}
            active_dates = set()

            for _, u_recs in data["reports"].items():
                for d_s, rec in u_recs.items():
                    rv, cv, sv = rec.get("reading", 0), rec.get("copying", 0), rec.get("service", 0)
                    if (rv + cv + sv) > 0:
                        active_dates.add(d_s)
                    all_tot["reading"] += rv
                    all_tot["copying"] += cv
                    all_tot["service"] += sv
                    if d_s == sel_str:
                        day_tot["reading"] += rv
                        day_tot["copying"] += cv
                        day_tot["service"] += sv

            st.markdown("**✨ 우리 구역 전체 누적 합계**")
            sc1, sc2, sc3 = st.columns(3)
            sc1.markdown(f"<div class='stat-card'>총 통독<br><b>{all_tot['reading']}장</b></div>", unsafe_allow_html=True)
            sc2.markdown(f"<div class='stat-card'>총 필사<br><b>{all_tot['copying']}장</b></div>", unsafe_allow_html=True)
            sc3.markdown(f"<div class='stat-card'>총 봉사<br><b>{all_tot['service']}회</b></div>", unsafe_allow_html=True)

            st.markdown(f"<br>**📅 {sel_str} 합계:** 통독 {day_tot['reading']}장 · 필사 {day_tot['copying']}장 · 봉사 {day_tot['service']}회", unsafe_allow_html=True)
            st.markdown(render_html_calendar(sel_dt.year, sel_dt.month, active_dates, sel_str), unsafe_allow_html=True)

        # --- 구역장 전용 탭 ---
        elif selected_sub == "👑 구역장":
            if not st.session_state.leader_verified:
                pin_in = st.text_input("구역장 비밀번호 입력", type="password")
                if st.button("인증", use_container_width=True):
                    leader_pin = get_secret("LEADER_PIN", data.get("leader_pin", "1234"))
                    if pin_in == leader_pin:
                        st.session_state.leader_verified = True
                        st.rerun()
                    else:
                        st.error("비밀번호가 일치하지 않습니다.")
            else:
                st.markdown("**👑 개인별 누적 기록 취합**")
                rows = []
                for name, u_recs in sorted(data["reports"].items()):
                    days = sum(1 for r in u_recs.values() if (r.get("reading", 0) + r.get("copying", 0) + r.get("service", 0)) > 0)
                    rows.append({
                        "이름": name,
                        "기록일": f"{days}일",
                        "통독(장)": sum(r.get("reading", 0) for r in u_recs.values()),
                        "필사(장)": sum(r.get("copying", 0) for r in u_recs.values()),
                        "봉사(회)": sum(r.get("service", 0) for r in u_recs.values()),
                    })
                st.dataframe(rows, use_container_width=True, hide_index=True)

                excel_bytes = create_excel_bytes(data)
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                st.download_button(
                    label="📊 개인별 기록 엑셀(.xlsx) 다운로드",
                    data=excel_bytes,
                    file_name=f"구역_보고서_{ts}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    type="primary"
                )
