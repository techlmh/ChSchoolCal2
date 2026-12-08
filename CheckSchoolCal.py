import io
import os
from datetime import date, timedelta

import pandas as pd
import streamlit as st

import schoolcal_checker as sc
from holidays_kr import generate_holidays

st.set_page_config(page_title="학사일정 점검 시스템", page_icon="📋", layout="wide")

DOW_NAMES = ["월", "화", "수", "목", "금", "토", "일"]
LEVEL_LABEL = {sc.ERROR: "오류", sc.WARN: "경고"}


def default_school_year(today=None):
    """1~2월은 아직 전년도 학년도"""
    today = today or date.today()
    return today.year if today.month >= 3 else today.year - 1


# ============================================================
# 사이드바
# ============================================================
st.title("📋 중, 고등학교 학사일정 점검 시스템")
st.markdown("---")

with st.sidebar:
    st.header("⚙️ 설정")
    school_year = st.number_input(
        "📅 학년도 선택", min_value=2020, max_value=2040, value=default_school_year(),
        help="학사일정 범위: 선택연도 3월 1일 ~ 다음 연도 2월 말일",
    )
    school_year_start = date(school_year, 3, 1)
    school_year_end = date(school_year + 1, 3, 1) - timedelta(days=1)
    st.caption(f"📆 적용 범위: **{school_year_start:%Y.%m.%d} ~ {school_year_end:%Y.%m.%d}**")

    st.markdown("---")
    st.header("🎚️ 점검 기준")
    min_days = st.number_input("연간 최소 수업일수", 150, 250, 190, help="미만이면 비고란 사유 필요(양식 안내)")
    max_days = st.number_input("비고 사유 필요 수업일수(이상)", 190, 260, 200, help="이상이면 비고란 사유 필요(양식 안내)")
    final_level_label = st.radio(
        "2학기 기말고사 학년 순서 검토 의견의 구분",
        ["경고", "오류"], horizontal=True,
        help="고: 3학년이 1~2학년보다 앞설 때 / 중: 3학년이 뒤일 때 검토 의견을 표시합니다.",
    )
    use_csat = st.checkbox(
        "수능일을 2학기 재량휴업일 필수 포함으로 점검", value=(school_year == 2026),
        help="양식 안내: 수능일 및 개교기념일이 휴업일인 경우 재량휴업일에 반드시 포함",
    )
    csat_date = None
    if use_csat:
        csat_date = st.date_input(
            "수능일", value=date(school_year, 11, 19), min_value=school_year_start, max_value=school_year_end,
            help="2026학년도 양식 기준 11월 19일. 다른 학년도는 공식 일정을 확인해 입력하세요.",
        )
    check_nov = st.checkbox("중3 2학기 기말고사 11월 첫 주 점검", value=True)

    settings = sc.Settings(
        school_year=int(school_year), min_class_days=int(min_days), max_class_days=int(max_days),
        final_order_level=sc.ERROR if final_level_label == "오류" else sc.WARN,
        csat_date=csat_date, nov_deadline_check=check_nov,
    )

    st.markdown("---")
    st.header("📅 공휴일 관리")
    if "holidays" not in st.session_state or st.session_state.get("last_year") != school_year:
        try:
            st.session_state.holidays = generate_holidays(school_year)
        except Exception as e:  # noqa: BLE001
            st.error(f"공휴일 자동 생성 실패: {e}")
            st.session_state.holidays = {}
        st.session_state.last_year = school_year

    if st.button("🔄 공휴일 초기화 (자동 재생성)"):
        st.session_state.holidays = generate_holidays(school_year)
        st.rerun()

    st.subheader(f"현재 공휴일 ({len(st.session_state.holidays)}일)")
    to_delete = None
    for d in sorted(st.session_state.holidays):
        n = st.session_state.holidays[d]
        col1, col2 = st.columns([4, 1])
        col1.write(f"{d:%m/%d}({DOW_NAMES[d.weekday()]}) {n}")
        if col2.button("🗑", key=f"del_{d}", help=f"{n} 삭제"):
            to_delete = d
    if to_delete:
        del st.session_state.holidays[to_delete]
        st.rerun()

    st.markdown("---")
    st.subheader("➕ 공휴일 수동 추가")
    st.caption("선거일 등 임시공휴일을 추가하세요")
    add_date = st.date_input("날짜", value=date(school_year, 6, 1), min_value=school_year_start,
                             max_value=school_year_end, key="add_hol_date")
    add_name = st.text_input("공휴일 이름", value="", placeholder="예: 임시공휴일", key="add_hol_name")
    if st.button("✅ 추가", key="add_hol_btn"):
        if add_name.strip():
            st.session_state.holidays[add_date] = add_name.strip()
            st.rerun()
        else:
            st.warning("공휴일 이름을 입력하세요")

    st.markdown("---")
    st.header("📖 점검 항목")
    st.markdown("""
    0. 양식: 학년도 일치, 날짜 형식, 열 인식
    1. 개학일 (1~2학년 vs 3학년)
    2. 1학기 수업일수
    3. 2학기 수업일수
    4. 재량휴업일: 주말·공휴일·기간·중복·개수·수능일
    5. 중3 2학기 기말고사 11월 첫 주 이내
    6. **2학기 기말고사 순서**: 고=3학년이 앞서면, 중=3학년이 뒤면 검토 의견
    7. 고사 기간: 순서·학기 범위·일수·요일
    8. 주요 일자: 학년도 범위·요일·순서·겨울방학 규칙
    9. 연간 수업일수(190일 이상 200일 미만)
    """)

holidays_dict = st.session_state.holidays

# ============================================================
# 메인
# ============================================================
st.header("📂 파일 업로드")
st.info(f"💡 **{school_year}학년도** 학사일정 파일을 업로드하세요. 여러 파일(학교)을 동시에 올릴 수 있습니다.")
uploaded_files = st.file_uploader("학사일정 엑셀 파일을 선택하세요", type=["xlsx", "xls"], accept_multiple_files=True)


@st.cache_data(show_spinner=False)
def read_excel_cached(data: bytes):
    return pd.read_excel(io.BytesIO(data), sheet_name=0, header=None)


def render_findings(findings):
    by_check = {}
    for f in findings:
        by_check.setdefault(f.check, []).append(f)
    for check, items in by_check.items():
        st.markdown(f"**[{check}]**")
        for f in items:
            where = f" `{f.cell}`" if f.cell else ""
            st.markdown(f"- {sc.ICON[f.level]} {f.msg}{where}")


def make_report(results):
    rows, summary = [], []
    for fr in results:
        for f in fr.file_findings:
            rows.append({"파일": fr.file_name, "학교": "(파일 전체)", "구분": LEVEL_LABEL.get(f.level, f.level),
                         "점검": f.check, "내용": f.msg, "셀": f.cell})
        for s in fr.schools:
            summary.append({"파일": fr.file_name, "학교": s.school, "오류": len(s.errors), "경고": len(s.warnings)})
            for f in s.findings:
                if f.level in (sc.ERROR, sc.WARN):
                    rows.append({"파일": fr.file_name, "학교": s.school, "구분": LEVEL_LABEL[f.level],
                                 "점검": f.check, "내용": f.msg, "셀": f.cell})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pd.DataFrame(summary).to_excel(w, sheet_name="요약", index=False)
        pd.DataFrame(rows, columns=["파일", "학교", "구분", "점검", "내용", "셀"]).to_excel(w, sheet_name="오류·경고", index=False)
    return buf.getvalue(), pd.DataFrame(rows, columns=["파일", "학교", "구분", "점검", "내용", "셀"]), pd.DataFrame(summary)


if uploaded_files:
    st.markdown("---")
    st.header("🔍 점검 결과")

    results = []
    for uf in uploaded_files:
        try:
            df = read_excel_cached(uf.getvalue())
            results.append(sc.check_workbook(uf.name, df, holidays_dict, settings))
        except Exception as e:  # noqa: BLE001
            fr = sc.FileResult(uf.name)
            fr.file_findings.append(sc.Finding(sc.ERROR, "점검0 양식", f"파일 처리 오류: {e}"))
            results.append(fr)

    n_schools = sum(len(r.schools) for r in results)
    n_err = sum(r.n_errors for r in results)
    n_warn = sum(r.n_warnings for r in results)
    n_clean = sum(1 for r in results for s in r.schools if not s.errors and not s.warnings)

    st.subheader("📊 전체 요약")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("점검 학교 수", f"{n_schools}개")
    c2.metric("오류", f"{n_err}건", delta=None if n_err == 0 else f"{n_err}건 발견", delta_color="inverse")
    c3.metric("경고(확인 필요)", f"{n_warn}건")
    c4.metric("오류·경고 없는 학교", f"{n_clean}개")

    xlsx_bytes, report_df, summary_df = make_report(results)

    if n_err or n_warn:
        st.subheader("🔴 오류·경고 목록")
        pick = st.multiselect("표시 구분", ["오류", "경고"], default=["오류", "경고"])
        view = report_df[report_df["구분"].isin(pick)]
        st.dataframe(view, hide_index=True)
        st.download_button("⬇️ 오류·경고 보고서(Excel) 다운로드", xlsx_bytes,
                           file_name=f"학사일정_점검결과_{school_year}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        st.success("🎉 모든 학교가 점검을 통과했습니다!")

    st.markdown("---")
    st.subheader("📝 학교별 상세 결과")
    for fr in results:
        if fr.file_findings:
            with st.expander(f"📄 {os.path.basename(fr.file_name)} - 파일 공통 항목", expanded=fr.n_errors > 0):
                render_findings(fr.file_findings)
        for s in fr.schools:
            icon = "🔴" if s.errors else ("🟡" if s.warnings else "🟢")
            with st.expander(f"{icon} {s.school} (오류 {len(s.errors)}건 · 경고 {len(s.warnings)}건)",
                             expanded=bool(s.errors)):
                render_findings(s.findings)
else:
    st.warning("👆 위에서 학사일정 엑셀 파일을 업로드해 주세요.")
    with st.expander("📖 사용 방법 안내", expanded=True):
        st.markdown("""
        ### 사용 순서
        1. 좌측 사이드바에서 **학년도** 선택 → 공휴일 자동 생성
        2. 필요시 **공휴일 추가/삭제** (선거일 등) 및 점검 기준 조정
        3. 교육청 배포 양식(중·고·각종학교) **엑셀 업로드** → 자동 점검
        4. 결과를 **Excel 보고서**로 내려받아 학교별 회신에 활용

        ### 참고
        - 학교명은 파일명이 아니라 양식의 '학교명' 열에서 읽습니다. (한 파일에 여러 학교가 있어도 학교별로 점검)
        - **오류**는 양식 규칙·계산 불일치, **경고**는 통상과 다르지만 사유가 있을 수 있는 항목(예: 고등학교에서 3학년 기말고사가 앞서거나 중학교에서 뒤인 경우 → 검토 의견)입니다.

        ### 대체공휴일 규칙
        | 구분 | 규칙 |
        |:---|:---|
        | **설날·추석** | 연휴(3일) 중 일요일이 있거나 다른 공휴일과 겹치면 1일 추가 (토요일만 겹치면 없음) |
        | **삼일절·광복절·개천절·한글날·어린이날·부처님오신날·성탄절** | 토/일요일이거나 다른 공휴일과 겹치면 대체공휴일 |
        | **현충일·신정·제헌절** | 대체공휴일 미적용 |
        """)
