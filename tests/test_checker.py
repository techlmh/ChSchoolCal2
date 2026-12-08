import io
import os
from datetime import date

import openpyxl
import pandas as pd
import pytest

import schoolcal_checker as sc
from holidays_kr import generate_holidays

FIX = os.path.join(os.path.dirname(__file__), "fixtures")
HOL = generate_holidays(2026)
D = date


def settings(**kw):
    return sc.Settings(school_year=2026, **kw)


def load_df(path):
    return pd.read_excel(path, sheet_name=0, header=None)


def build(template, rows12, rows3, first_row, name="테스트중학교", level="중"):
    """템플릿을 열어 first_row(1-based), first_row+1 에 1~2학년/3학년 값을 채운 DataFrame 반환.
    rows*: {열키: 값}  (열키는 extract_column_indices 의 키)"""
    path = os.path.join(FIX, template)
    cm, _ = sc.extract_column_indices(load_df(path))
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    for off, (grade, data) in enumerate((("1~2", rows12), ("3", rows3))):
        r = first_row + off
        ws.cell(r, cm["serial"] + 1, "1")
        ws.cell(r, cm["school_level"] + 1, level)
        ws.cell(r, cm["school_name"] + 1, name)
        ws.cell(r, cm["grade"] + 1, grade)
        for k, v in data.items():
            if k == "disc2":
                continue
            ws.cell(r, cm[k] + 1, v)
        for i, v in enumerate(data.get("disc2_dates", [])):
            ws.cell(r, cm["disc_dates_2"][i] + 1, v)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return pd.read_excel(buf, sheet_name=0, header=None)


def good(final_s=D(2026, 12, 17), final_e=D(2026, 12, 21)):
    """내부 일관성이 있는 1~2학년 행(수업일수는 아래 helper로 채움)"""
    return {
        "open": D(2026, 3, 3), "s_close": D(2026, 7, 16), "s_open": D(2026, 8, 18),
        "w_close": D(2027, 1, 5), "w_open": D(2027, 2, 2), "end_12": D(2027, 2, 5),
        "t1m_s": D(2026, 4, 28), "t1m_e": D(2026, 4, 30),
        "t1f_s": D(2026, 7, 6), "t1f_e": D(2026, 7, 8),
        "t2m_s": D(2026, 10, 19), "t2m_e": D(2026, 10, 21),
        "t2f_s": final_s, "t2f_e": final_e,
    }


def fill_days(d, disc1=(), disc2=(D(2026, 11, 19),)):   # 양식에 수능일(11/19)이 미리 입력되어 있음
    d = dict(d)
    d["disc1_dates"], d["disc2_dates"] = list(disc1), list(disc2)
    wd1 = sc.count_weekdays(d["open"], d["s_close"]) - sc.count_holidays_in_range(d["open"], d["s_close"], HOL)
    d["sem1"] = wd1 - len(disc1)
    wd2 = sc.count_weekdays(d["s_open"], d["w_close"]) - sc.count_holidays_in_range(d["s_open"], d["w_close"], HOL)
    extra = sc.count_weekdays(d["w_open"], d["end_12"]) - sc.count_holidays_in_range(d["w_open"], d["end_12"], HOL)
    d["sem2"] = wd2 + extra - len(disc2)
    return d


def prep(d, grade3=False):
    d = dict(d)
    if grade3:
        d["grad_3"] = d.pop("end_12")
    return d


def school(final12, final3, template="template_middle.xlsx", row=11, st=None, **kw):
    a = fill_days(good(*final12))
    b = fill_days(good(*final3))
    a2, b2 = prep(a), prep(b, True)
    # disc*_dates 키는 build 에서 쓰지 않으므로 제거
    for x in (a2, b2):
        x.pop("disc1_dates"); x.pop("disc2_dates")
    df = build(template, a2, b2, row, **kw)
    return sc.check_workbook("x.xlsx", df, HOL, st or settings())


def msgs(res, check_prefix, level=None):
    out = []
    for s in res.schools:
        out += [f for f in s.findings if f.check.startswith(check_prefix) and (level is None or f.level == level)]
    return out


# ---------------------------------------------------------------- 열 인식
@pytest.mark.parametrize("tpl,grad,t2f_s,t2f_e,name", [
    ("template_middle.xlsx", 22, 32, 33, 6),
    ("template_high.xlsx", 22, 32, 33, 6),
    ("template_etc.xlsx", 21, 31, 32, 5),   # 각종학교: 열이 하나 적음, '졸업일' 표기
])
def test_column_detection(tpl, grad, t2f_s, t2f_e, name):
    cm, fb = sc.extract_column_indices(load_df(os.path.join(FIX, tpl)))
    assert cm["grad_3"] == grad
    assert cm["t2f_s"] == t2f_s and cm["t2f_e"] == t2f_e
    assert cm["school_name"] == name
    assert fb == [], f"자동 인식 실패: {fb}"
    assert len(cm["disc_dates_1"]) == 8 and len(cm["disc_dates_2"]) == 8


def test_file_year_ignores_forbidden_note():
    df = load_df(os.path.join(FIX, "template_middle.xlsx"))
    assert sc.detect_file_year(df) == 2026   # 'S2: ※ 2025학년도 서식 활용 금지' 에 속지 않아야 함


# ---------------------------------------------------------------- 날짜 파싱
@pytest.mark.parametrize("v,exp,bad", [
    ("26-3-3", D(2026, 3, 3), False), ("2026.3.3.", D(2026, 3, 3), False),
    ("2026-03-03 00:00:00", D(2026, 3, 3), False), ("3월 4일", D(2026, 3, 4), False),
    ("1/5", D(2027, 1, 5), False), (46084, D(2026, 3, 3), False),
    ("", None, False), (None, None, False), ("미정", None, True), ("2026.13.40", None, True),
])
def test_parse_date(v, exp, bad):
    assert sc.parse_date(v, 2026) == (exp, bad)


# ---------------------------------------------------------------- 3학년 vs 1~2학년 기말고사 (고/중 규칙이 반대)
EARLY3 = ((D(2026, 12, 17), D(2026, 12, 21)), (D(2026, 12, 3), D(2026, 12, 7)))   # 3학년이 앞
LATE3 = ((D(2026, 12, 8), D(2026, 12, 10)), (D(2026, 12, 15), D(2026, 12, 17)))   # 3학년이 뒤
HIGH = dict(template="template_high.xlsx", level="고", name="테스트고등학교")


def levels6(r):
    return [f.level for f in msgs(r, "점검6") if f.level != sc.INFO]


def test_high_grade3_earlier_gets_review_opinion():
    r = school(*EARLY3, **HIGH)
    f = msgs(r, "점검6", sc.WARN)
    assert f and "검토 의견" in f[0].msg and "앞서" in f[0].msg


def test_high_grade3_later_or_same_is_fine():
    assert levels6(school(*LATE3, **HIGH)) == [sc.OK]
    same = ((D(2026, 12, 17), D(2026, 12, 21)),) * 2
    assert levels6(school(*same, **HIGH)) == [sc.OK]


def test_middle_grade3_later_gets_review_opinion():
    r = school(*LATE3)
    f = msgs(r, "점검6", sc.WARN)
    assert f and "검토 의견" in f[0].msg and "뒤에" in f[0].msg


def test_middle_grade3_earlier_is_fine():
    assert levels6(school(*EARLY3)) == [sc.OK]


def test_review_level_configurable():
    r = school(*EARLY3, st=settings(final_order_level=sc.ERROR), **HIGH)
    assert msgs(r, "점검6", sc.ERROR)


def test_final_order_missing_grade3_warns():
    a = fill_days(good()); b = fill_days(good()); b.pop("t2f_s"); b.pop("t2f_e")
    for x in (a, b): x.pop("disc1_dates"); x.pop("disc2_dates")
    df = build("template_middle.xlsx", prep(a), prep(b, True), 11)
    r = sc.check_workbook("x.xlsx", df, HOL, settings())
    assert any("누락" in f.msg for f in msgs(r, "점검6", sc.WARN))


# ---------------------------------------------------------------- 수업일수/기타
def test_clean_school_has_no_errors_in_core_checks():
    r = school((D(2026, 12, 17), D(2026, 12, 21)), (D(2026, 12, 3), D(2026, 12, 7)))
    s = r.schools[0]
    assert s.school == "테스트중학교"            # 파일명이 아닌 양식의 학교명
    core = [f for f in s.findings if f.level == sc.ERROR and f.check.startswith(("점검1", "점검2", "점검3", "점검7", "점검8"))]
    assert core == [], core


def test_sem_mismatch_detected():
    a = fill_days(good()); b = fill_days(good()); a["sem1"] += 1
    for x in (a, b): x.pop("disc1_dates"); x.pop("disc2_dates")
    df = build("template_high.xlsx", prep(a), prep(b, True), 11, level="고")
    r = sc.check_workbook("x.xlsx", df, HOL, settings())
    assert any("1학기" in f.msg for f in msgs(r, "점검2", sc.ERROR))


def test_wrong_year_title():
    r = school((D(2026, 12, 17), D(2026, 12, 21)), (D(2026, 12, 3), D(2026, 12, 7)),
               st=sc.Settings(school_year=2025))
    assert any("2026학년도" in f.msg for f in r.file_findings)


def test_etc_template_absent_grade_is_skipped():
    """각종학교 예시 행 10, 11 처럼 '3학년없음' 은 점검 제외"""
    a = fill_days(good()); a.pop("disc1_dates"); a.pop("disc2_dates")
    df = build("template_etc.xlsx", prep(a), {"sem1": 0, "sem2": 0, "note": "3학년없음"}, 13, level="고")
    r = sc.check_workbook("x.xlsx", df, HOL, settings())
    s = r.schools[0]
    assert any("제외" in f.msg for f in s.findings)
    assert not [f for f in s.findings if f.check.startswith("점검6")]


def test_csat_required_in_disc2():
    st = settings(csat_date=D(2026, 11, 19))
    ok = school((D(2026, 12, 17), D(2026, 12, 21)), (D(2026, 12, 3), D(2026, 12, 7)), st=st)
    assert not msgs(ok, "점검4", sc.ERROR)
    # 1~2학년 행의 수능일 칸을 지우면 오류
    a = fill_days(good(), disc2=()); b = fill_days(good(D(2026, 12, 3), D(2026, 12, 7)))
    for x in (a, b): x.pop("disc1_dates"); x.pop("disc2_dates")
    df = build("template_middle.xlsx", prep(a), prep(b, True), 11)
    cm, _ = sc.extract_column_indices(df)
    df.iat[10, cm["disc_dates_2"][0]] = pd.NaT
    r = sc.check_workbook("x.xlsx", df, HOL, st)
    assert any("수능일" in f.msg and "1~2학년" in f.check for f in msgs(r, "점검4", sc.ERROR))


def test_middle_nov_deadline_only_for_middle_school_level():
    # 이전 코드는 '중' 글자가 파일명/학교명에 있으면 중학교로 오인했음
    hi = school((D(2026, 12, 17), D(2026, 12, 21)), (D(2026, 12, 3), D(2026, 12, 7)),
                template="template_high.xlsx", name="중앙고등학교", level="고")
    assert not msgs(hi, "점검5")
    mid = school((D(2026, 12, 17), D(2026, 12, 21)), (D(2026, 12, 3), D(2026, 12, 7)))
    assert msgs(mid, "점검5", sc.ERROR)         # 12/7 > 11월 첫 주 일요일(11/8)


# ---------------------------------------------------------------- 공휴일
def test_holiday_rules():
    h25 = generate_holidays(2025)
    assert D(2025, 10, 8) in h25                 # 추석 중간이 월요일(일요일과 겹침) -> 대체공휴일
    assert D(2025, 5, 6) in h25                  # 어린이날=부처님오신날 -> 대체공휴일
    h26 = generate_holidays(2026)
    assert D(2026, 6, 3) in h26                  # 지방선거일
    assert D(2026, 10, 5) in h26 and D(2026, 8, 17) in h26
    assert D(2027, 1, 4) not in h26              # 신정(금)에 대체공휴일 없음
    assert not any(d.weekday() >= 5 for d in h26)
