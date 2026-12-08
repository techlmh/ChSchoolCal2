"""학사일정 현황 엑셀(중·고·각종학교 양식) 점검 로직. Streamlit에 의존하지 않아 단독 테스트가 가능하다.

점검 목록
  0. 양식/날짜 형식  : 학년도 일치, 날짜로 읽을 수 없는 셀, 열 자동인식 실패
  1. 개학일 비교      : 1~2학년 vs 3학년
  2. 1학기 수업일수   : 계산값 vs 기재값
  3. 2학기 수업일수   : 계산값 vs 기재값
  4. 재량휴업일       : 주말/공휴일, 학기 범위, 중복, 기재 개수, 수능일 포함 여부
  5. 중3 2학기 기말   : 11월 첫 주 이내 종료 (중학교만)
  6. 학년 간 기말고사 : 고-3학년이 1~2학년보다 앞서면, 중-3학년이 뒤에 하면 검토 의견 (신규)
  7. 고사 기간        : 시작/종료 순서, 학기 범위, 주말·공휴일, 일수 (신규)
  8. 주요 일자        : 학년도 범위, 주말·공휴일, 개학-방학-종업 순서, 겨울방학 규칙 (신규)
  9. 연간 수업일수    : 190일 이상(190 미만/200 이상은 비고 사유 필요) (신규)
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

import numpy as np
import pandas as pd
from openpyxl.utils import get_column_letter

ERROR, WARN, OK, INFO = "error", "warn", "ok", "info"
ICON = {ERROR: "❌", WARN: "⚠️", OK: "✅", INFO: "ℹ️"}
DOW = ["월", "화", "수", "목", "금", "토", "일"]

G12, G3 = "12", "3"
GRADE_LABEL = {G12: "1~2학년", G3: "3학년"}


# ============================================================
# 데이터 구조
# ============================================================
@dataclass
class Finding:
    level: str
    check: str
    msg: str
    cell: str = ""


@dataclass
class Settings:
    school_year: int
    min_class_days: int = 190          # 연간 최소 수업일수
    max_class_days: int = 200          # 이 이상이면 비고 사유 필요
    final_order_level: str = WARN      # 기말고사 학년 간 순서 검토 의견의 심각도 (WARN/ERROR)
    csat_date: date | None = None      # 수능일 (2학기 재량휴업일에 반드시 포함). None이면 점검 생략
    nov_deadline_check: bool = True    # 중3 2학기 기말 11월 첫 주 점검


@dataclass
class SchoolResult:
    school: str
    key: str
    findings: list[Finding] = field(default_factory=list)

    @property
    def errors(self):
        return [f for f in self.findings if f.level == ERROR]

    @property
    def warnings(self):
        return [f for f in self.findings if f.level == WARN]


@dataclass
class FileResult:
    file_name: str
    file_findings: list[Finding] = field(default_factory=list)
    schools: list[SchoolResult] = field(default_factory=list)

    @property
    def n_errors(self):
        return sum(f.level == ERROR for f in self.file_findings) + sum(len(s.errors) for s in self.schools)

    @property
    def n_warnings(self):
        return sum(f.level == WARN for f in self.file_findings) + sum(len(s.warnings) for s in self.schools)


# ============================================================
# 날짜/숫자 유틸
# ============================================================
_DATE_RE = re.compile(r"(?:(\d{2,4})\s*[.\-/년]\s*)?(\d{1,2})\s*[.\-/월]\s*(\d{1,2})")


def parse_date(val, school_year: int | None = None):
    """(date | None, 인식불가 여부). 빈 칸은 (None, False), 해석 못 하는 값은 (None, True)."""
    if val is None:
        return None, False
    try:
        if pd.isna(val):
            return None, False
    except (TypeError, ValueError):
        pass
    if isinstance(val, datetime):          # pd.Timestamp 포함
        return val.date(), False
    if isinstance(val, date):
        return val, False
    if isinstance(val, (int, float, np.integer, np.floating)):
        if 30000 < float(val) < 80000:     # 엑셀 일련번호
            return (datetime(1899, 12, 30) + timedelta(days=float(val))).date(), False
        return None, True
    s = str(val).strip()
    if not s or s.lower() in ("nat", "nan", "-"):
        return None, False
    m = _DATE_RE.search(s)
    if m:
        y, mo, d = m.groups()
        try:
            if y is None:
                if school_year is None:
                    return None, True
                y = school_year if int(mo) >= 3 else school_year + 1
            y = int(y)
            if y < 100:
                y += 2000
            return date(y, int(mo), int(d)), False
        except ValueError:
            return None, True
    return None, True


def to_date(val, school_year=None):
    return parse_date(val, school_year)[0]


def to_int(val):
    if val is None:
        return 0
    try:
        if pd.isna(val):
            return 0
    except (TypeError, ValueError):
        pass
    try:
        return int(float(val))
    except (TypeError, ValueError):
        return 0


def is_blank(val):
    if val is None:
        return True
    try:
        if pd.isna(val):
            return True
    except (TypeError, ValueError):
        pass
    return str(val).strip() == ""


def count_weekdays(start, end):
    if not start or not end or start > end:
        return 0
    return int(np.busday_count(start, end + timedelta(days=1)))


def count_holidays_in_range(start, end, holidays):
    if not start or not end:
        return 0
    return sum(1 for h in holidays if start <= h <= end and h.weekday() < 5)


def day_issue(d, holidays):
    """주말/공휴일이면 설명 문자열, 아니면 None"""
    if d.weekday() >= 5:
        return f"{DOW[d.weekday()]}요일(주말)"
    if d in holidays:
        return f"공휴일({holidays[d]})"
    return None


def fmt(d):
    return f"{d.strftime('%Y-%m-%d')}({DOW[d.weekday()]})" if d else "-"


def get_nov_first_week_deadline(year):
    """11월 첫 주 일요일. 11월 1일이 토/일이면 첫 주를 다음 주로 보아 +7일."""
    first = date(year, 11, 1)
    days_to_sunday = 6 - first.weekday()
    if first.weekday() >= 5:
        days_to_sunday += 7
    return first + timedelta(days=days_to_sunday)


def norm_grade(v):
    if is_blank(v):
        return ""
    s = re.sub(r"\s|학년", "", str(v))
    s = s.replace("∼", "~").replace("-", "~").replace(",", "~")
    if s in ("1~2", "12"):
        return G12
    if s == "3":
        return G3
    return ""


# ============================================================
# 열 자동 인식
# ============================================================
EXAM_KEYS = {  # (학기, 종류) -> 키 접두
    (1, "중간"): "t1m", (1, "기말"): "t1f", (2, "중간"): "t2m", (2, "기말"): "t2f",
}

# 자동 인식 실패 시 기본 위치(중·고 양식, 0-based). 각종학교 양식은 학급수 열이 하나 적어 -1 이동.
_DEFAULTS_MH = {
    "serial": 0, "school_level": 3, "school_name": 6, "grade": 12, "sem1": 13, "sem2": 14,
    "open": 16, "s_close": 17, "s_open": 18, "w_close": 19, "w_open": 20,
    "end_12": 21, "grad_3": 22,
    "t1m_s": 23, "t1m_e": 24, "t1m_d": 25, "t1f_s": 26, "t1f_e": 27, "t1f_d": 28,
    "t2m_s": 29, "t2m_e": 30, "t2m_d": 31, "t2f_s": 32, "t2f_e": 33, "t2f_d": 34,
    "disc1": 51, "disc2": 52, "note": 54,
}


def find_header_end(df):
    """헤더 마지막 행+1. '시작일'이 있는 행을 기준으로 찾는다."""
    last = None
    for i in range(min(len(df), 15)):
        if any(isinstance(x, str) and "시작일" in x for x in df.iloc[i].tolist()):
            last = i
    return (last + 1) if last is not None else 6


def extract_column_indices(df):
    """헤더 문구로 열 위치를 찾는다. 반환: (col_map, 기본값으로 대체된 키 목록)"""
    header = df.iloc[: find_header_end(df)].copy()
    header = header.ffill(axis=1).ffill(axis=0)

    cm = {"disc_dates_1": [], "disc_dates_2": []}
    for col in range(header.shape[1]):
        text = "".join(str(x).replace("\n", "").replace(" ", "") for x in header.iloc[:, col] if pd.notna(x))

        # 고사 기간: "1학기중간고사" + 시작일/종료일/일수
        matched = False
        for (n, kind), key in EXAM_KEYS.items():
            if f"{n}학기{kind}고사" in text:
                matched = True
                if "시작일" in text:
                    cm.setdefault(f"{key}_s", col)
                elif "종료일" in text:
                    cm.setdefault(f"{key}_e", col)
                elif "일수" in text:
                    cm.setdefault(f"{key}_d", col)
        if matched:
            continue

        if "연번" in text and "serial" not in cm:
            cm["serial"] = col
        elif "학교명" in text and "school_name" not in cm:
            cm["school_name"] = col
        elif ("학교급" in text or "학교유형" in text) and "school_level" not in cm and "학교명" not in text:
            cm["school_level"] = col
        elif "적용학년" in text and "grade" not in cm:
            cm["grade"] = col
        elif "수업일수" in text and "1학기" in text and "재량" not in text and "sem1" not in cm:
            cm["sem1"] = col
        elif "수업일수" in text and "2학기" in text and "재량" not in text and "sem2" not in cm:
            cm["sem2"] = col
        elif ("개학일" in text or "입학일" in text) and "방학" not in text and "open" not in cm:
            cm["open"] = col
        elif "여름방학" in text and "방학식일" in text and "s_close" not in cm:
            cm["s_close"] = col
        elif "여름방학" in text and "개학식일" in text and "s_open" not in cm:
            cm["s_open"] = col
        elif "겨울방학" in text and "방학식일" in text and "w_close" not in cm:
            cm["w_close"] = col
        elif "겨울방학" in text and "개학식일" in text and "w_open" not in cm:
            cm["w_open"] = col
        elif "종업식" in text and "end_12" not in cm:
            cm["end_12"] = col
        elif ("졸업식" in text or "졸업일" in text) and "grad_3" not in cm:
            cm["grad_3"] = col
        elif "재량" in text and "1학기" in text and "날짜" in text:
            cm["disc_dates_1"].append(col)
        elif "재량" in text and "2학기" in text and "날짜" in text:
            cm["disc_dates_2"].append(col)
        elif "재량" in text and "1학기" in text and "수" in text and "disc1" not in cm:
            cm["disc1"] = col
        elif "재량" in text and "2학기" in text and "수" in text and "disc2" not in cm:
            cm["disc2"] = col
        elif "비고" in text and "note" not in cm:
            cm["note"] = col

    # 기본값(자동 인식 실패 시). 각종학교 양식은 '학교명'이 5열이므로 이를 기준으로 이동량 계산.
    shift = cm.get("school_name", 6) - 6 if "school_name" in cm else 0
    fallback = []
    for k, v in _DEFAULTS_MH.items():
        if k not in cm:
            cm[k] = v + shift
            fallback.append(k)
    return cm, fallback


# ============================================================
# 행 접근 도우미
# ============================================================
class RowView:
    def __init__(self, idx, row, cm, school_year, bad_cells):
        self.idx, self.row, self.cm, self.y, self.bad = idx, row, cm, school_year, bad_cells

    def cell(self, key, col=None):
        c = self.cm[key] if col is None else col
        return f"{get_column_letter(c + 1)}{self.idx + 1}"

    def raw(self, key):
        return self.row.iloc[self.cm[key]]

    def d(self, key, col=None):
        c = self.cm[key] if col is None else col
        val, bad = parse_date(self.row.iloc[c], self.y)
        if bad:
            self.bad.append((self.cell(key, col), str(self.row.iloc[c])))
        return val

    def n(self, key):
        return to_int(self.raw(key))

    def has(self, key):
        return not is_blank(self.raw(key))

    def disc_dates(self, term):
        out = []
        for c in self.cm[f"disc_dates_{term}"]:
            val, bad = parse_date(self.row.iloc[c], self.y)
            if bad:
                self.bad.append((self.cell("", c), str(self.row.iloc[c])))
            if val:
                out.append((val, self.cell("", c)))
        return out


# ============================================================
# 개별 점검
# ============================================================
class Collector:
    def __init__(self):
        self.items: list[Finding] = []

    def add(self, level, check, msg, cell=""):
        self.items.append(Finding(level, check, msg, cell))

    ok = lambda self, c, m, cell="": self.add(OK, c, m, cell)
    warn = lambda self, c, m, cell="": self.add(WARN, c, m, cell)
    err = lambda self, c, m, cell="": self.add(ERROR, c, m, cell)
    info = lambda self, c, m, cell="": self.add(INFO, c, m, cell)


def _term_windows(v: "GradeData"):
    """2학기 수업 구간 목록 [(시작, 끝)]"""
    w = []
    if v.s_open and v.w_close:
        w.append((v.s_open, v.w_close))
    if v.w_open and v.end:
        w.append((v.w_open, v.end))
    return w


@dataclass
class GradeData:
    rv: RowView
    label: str
    open: date | None
    s_close: date | None
    s_open: date | None
    w_close: date | None
    w_open: date | None
    end: date | None          # 1~2학년: 종업식, 3학년: 졸업일
    sem1: int
    sem2: int
    disc1_listed: list
    disc2_listed: list
    exams: dict               # key -> (start, end, days_entered)


def load_grade(rv: RowView, grade: str, settings: Settings) -> GradeData:
    end_key = "end_12" if grade == G12 else "grad_3"
    end = rv.d(end_key)
    if grade == G3 and end is None:
        alt = rv.d("end_12")  # 종업식 열에 잘못 적은 경우
        end = alt
    exams = {}
    for key in ("t1m", "t1f", "t2m", "t2f"):
        exams[key] = (rv.d(f"{key}_s"), rv.d(f"{key}_e"), to_int(rv.raw(f"{key}_d")))
    return GradeData(
        rv=rv, label=GRADE_LABEL[grade], open=rv.d("open"), s_close=rv.d("s_close"), s_open=rv.d("s_open"),
        w_close=rv.d("w_close"), w_open=rv.d("w_open"), end=end, sem1=rv.n("sem1"), sem2=rv.n("sem2"),
        disc1_listed=rv.disc_dates(1), disc2_listed=rv.disc_dates(2), exams=exams,
    )


def is_absent_grade(rv: RowView, g: GradeData):
    """휴교/해당 학년 없음 행인지"""
    note = str(rv.raw("note")) if rv.has("note") else ""
    if any(w in note for w in ("없음", "휴교", "해당없")):
        return True
    nothing = not any([g.open, g.s_close, g.s_open, g.w_close, g.end])
    return nothing and g.sem1 == 0 and g.sem2 == 0


def check_open_dates(c, g12, g3):
    t = "점검1 개학일 비교"
    if g12.open and g3.open:
        if g12.open == g3.open:
            c.ok(t, f"개학일 동일 ({fmt(g12.open)})")
        else:
            c.err(t, f"개학일 불일치: 1~2학년({fmt(g12.open)}) vs 3학년({fmt(g3.open)})", g3.rv.cell("open"))
    else:
        c.err(t, "개학일 데이터 누락", (g12 if not g12.open else g3).rv.cell("open"))


def entered_or_listed(rv, key, listed):
    return rv.n(key) if rv.has(key) else len(set(d for d, _ in listed))


def check_sem1(c, g, holidays):
    t = f"점검2 {g.label} 1학기 수업일수"
    if not (g.open and g.s_close):
        c.warn(t, "1학기 날짜(개학일/여름방학식일) 누락", g.rv.cell("open"))
        return
    wd = count_weekdays(g.open, g.s_close)
    hol = count_holidays_in_range(g.open, g.s_close, holidays)
    d1 = entered_or_listed(g.rv, "disc1", g.disc1_listed)
    calc = wd - hol - d1
    c.info(t, f"평일 {wd}일 − 공휴일 {hol}일 − 재량휴업 {d1}일 = {calc}일 (기재: {g.sem1}일)")
    if calc == g.sem1:
        c.ok(t, "일치")
    else:
        c.err(t, f"1학기 수업일수 불일치: 계산 {calc}일 vs 기재 {g.sem1}일", g.rv.cell("sem1"))


def check_sem2(c, g, holidays):
    t = f"점검3 {g.label} 2학기 수업일수"
    if not (g.s_open and g.w_close):
        c.warn(t, "2학기 날짜(여름개학식일/겨울방학식일) 누락", g.rv.cell("s_open"))
        return
    wd = count_weekdays(g.s_open, g.w_close)
    hol = count_holidays_in_range(g.s_open, g.w_close, holidays)
    d2 = entered_or_listed(g.rv, "disc2", g.disc2_listed)
    calc = wd - hol - d2
    extra = ""
    if g.w_open is not None and g.end is not None:
        wd2 = count_weekdays(g.w_open, g.end)
        hol2 = count_holidays_in_range(g.w_open, g.end, holidays)
        calc += wd2 - hol2
        extra = f" + 겨울개학~{'종업' if g.label == '1~2학년' else '졸업'} {wd2 - hol2}일"
    c.info(t, f"평일 {wd}일 − 공휴일 {hol}일 − 재량휴업 {d2}일{extra} = {calc}일 (기재: {g.sem2}일)")
    if calc == g.sem2:
        c.ok(t, "일치")
    else:
        c.err(t, f"2학기 수업일수 불일치: 계산 {calc}일 vs 기재 {g.sem2}일", g.rv.cell("sem2"))


def check_discretionary(c, g, holidays, settings):
    t = f"점검4 {g.label} 재량휴업일"
    problems = False
    for term, listed, key in ((1, g.disc1_listed, "disc1"), (2, g.disc2_listed, "disc2")):
        dates = [d for d, _ in listed]
        # (a) 주말/공휴일
        for d, cell in listed:
            why = day_issue(d, holidays)
            if why:
                c.err(t, f"{term}학기 재량휴업일({fmt(d)})은 {why}입니다.", cell)
                problems = True
        # (b) 중복
        seen = set()
        for d, cell in listed:
            if d in seen:
                c.err(t, f"{term}학기 재량휴업일({fmt(d)})이 중복 기재되었습니다.", cell)
                problems = True
            seen.add(d)
        # (c) 학기 범위
        if term == 1:
            win = [(g.open, g.s_close)] if g.open and g.s_close else []
        else:
            win = _term_windows(g)
        if win:
            for d, cell in listed:
                if not any(a <= d <= b for a, b in win):
                    c.err(t, f"{term}학기 재량휴업일({fmt(d)})이 {term}학기 수업 기간(방학 제외)에 속하지 않습니다.", cell)
                    problems = True
        # (d) 기재 개수 vs 날짜 개수
        if g.rv.has(key):
            entered, n_dates = g.rv.n(key), len(seen)
            if entered != n_dates:
                c.err(t, f"{term}학기 재량휴업일 수 기재({entered}) ≠ 날짜 개수({n_dates})", g.rv.cell(key))
                problems = True
    # (e) 수능일 포함
    if settings.csat_date:
        if settings.csat_date not in {d for d, _ in g.disc2_listed}:
            c.err(t, f"수능일({fmt(settings.csat_date)})이 2학기 재량휴업일에 없습니다. (양식 안내: 반드시 포함)")
            problems = True
    if not problems:
        c.ok(t, "재량휴업일에 주말·공휴일·중복·기간 이탈·개수 불일치 없음")


def check_middle3_final(c, g3, settings, school_level_is_middle):
    t = "점검5 중학교 3학년 2학기 기말고사 시기"
    if not (school_level_is_middle and settings.nov_deadline_check):
        return
    _, end, _ = g3.exams["t2f"]
    if not end:
        c.warn(t, "3학년 2학기 기말고사 종료일이 없습니다.", g3.rv.cell("t2f_e"))
        return
    dl = get_nov_first_week_deadline(settings.school_year)
    if end > dl:
        c.err(t, f"3학년 2학기 기말고사 종료일({fmt(end)})이 11월 첫 주(기한 {fmt(dl)})를 초과했습니다.", g3.rv.cell("t2f_e"))
    else:
        c.ok(t, f"기한 내 종료 ({fmt(end)}) / 기한 {fmt(dl)}")


def check_final_exam_order(c, g12, g3, holidays, settings, kind):
    """2학기 기말고사 학년 간 순서 검토 의견.
    kind: 'high'(고) / 'middle'(중) / ''(미상)
      - 고등학교: 3학년이 1~2학년보다 먼저 진행하면 검토 의견
      - 중학교  : 3학년이 1~2학년보다 나중에 진행하면 검토 의견
    """
    t = "점검6 2학기 기말고사 3학년 vs 1~2학년"
    s12, e12, _ = g12.exams["t2f"]
    s3, e3, _ = g3.exams["t2f"]
    if not s12 or not s3:
        missing = [n for n, v in (("1~2학년", s12), ("3학년", s3)) if not v]
        c.warn(t, f"2학기 기말고사 시작일 누락({', '.join(missing)}) - 학년 간 비교 불가",
               (g12 if not s12 else g3).rv.cell("t2f_s"))
        return
    gap = int(np.busday_count(s3, s12, holidays=list(holidays)))  # 3학년이 빠르면 양수
    period = f"3학년 {fmt(s3)}~{fmt(e3)} / 1~2학년 {fmt(s12)}~{fmt(e12)}"
    lvl = settings.final_order_level
    cell = g3.rv.cell("t2f_s")
    if kind == "high":
        if s3 < s12:
            c.add(lvl, t, f"[검토 의견] 고등학교인데 3학년 2학기 기말고사({fmt(s3)})가 1~2학년({fmt(s12)})보다 "
                          f"평일 기준 {gap}일 앞서 진행됩니다. 앞서 진행하는 사유와 학사 운영 영향(3학년 이후 일정, "
                          f"1~2학년 수업일수 등)을 검토하세요. ({period})", cell)
        else:
            c.ok(t, f"고등학교: 3학년 기말고사 시작({fmt(s3)})이 1~2학년({fmt(s12)})보다 앞서지 않음 ({period})")
    elif kind == "middle":
        if s3 > s12:
            c.add(lvl, t, f"[검토 의견] 중학교인데 3학년 2학기 기말고사({fmt(s3)})가 1~2학년({fmt(s12)})보다 "
                          f"평일 기준 {-gap}일 뒤에 진행됩니다. 뒤에 진행하는 사유를 검토하세요. ({period})", cell)
        else:
            c.ok(t, f"중학교: 3학년 기말고사 시작({fmt(s3)})이 1~2학년({fmt(s12)})보다 뒤에 진행되지 않음 ({period})")
    else:
        c.info(t, f"학교급을 알 수 없어 순서 검토를 생략했습니다. ({period})")


EXAM_LABEL = {"t1m": "1학기 중간고사", "t1f": "1학기 기말고사", "t2m": "2학기 중간고사", "t2f": "2학기 기말고사"}


def check_exams(c, g, holidays):
    t = f"점검7 {g.label} 고사 기간"
    bad = False
    for key, (s, e, days) in g.exams.items():
        name = EXAM_LABEL[key]
        if not s and not e:
            (c.warn if key == "t2f" else c.info)(t, f"{name} 미기재")
            continue
        if bool(s) != bool(e):
            c.err(t, f"{name}: 시작일/종료일 중 한쪽만 기재되었습니다.", g.rv.cell(f"{key}_s"))
            bad = True
            continue
        if s > e:
            c.err(t, f"{name}: 시작일({fmt(s)})이 종료일({fmt(e)})보다 늦습니다.", g.rv.cell(f"{key}_s"))
            bad = True
            continue
        for lab, d in (("시작일", s), ("종료일", e)):
            why = day_issue(d, holidays)
            if why:
                c.warn(t, f"{name} {lab}({fmt(d)})이 {why}입니다.", g.rv.cell(f"{key}_{'s' if lab == '시작일' else 'e'}"))
                bad = True
        wd = count_weekdays(s, e)
        if days:
            if days > wd:
                c.err(t, f"{name} 일수({days}일)가 기간 내 평일 수({wd}일)보다 큽니다.", g.rv.cell(f"{key}_d"))
                bad = True
            elif days == wd and count_holidays_in_range(s, e, holidays):
                c.warn(t, f"{name} 기간에 공휴일이 있는데 일수({days}일)에 반영되지 않은 듯합니다. 확인하세요.", g.rv.cell(f"{key}_d"))
                bad = True
    # 순서/학기 범위
    seq = [
        ("1학기 중간고사 종료", g.exams["t1m"][1], "1학기 기말고사 시작", g.exams["t1f"][0], False),
        ("1학기 기말고사 종료", g.exams["t1f"][1], "여름방학식일", g.s_close, True),
        ("2학기 중간고사 종료", g.exams["t2m"][1], "2학기 기말고사 시작", g.exams["t2f"][0], False),
        ("2학기 기말고사 종료", g.exams["t2f"][1], "겨울방학식일" if g.w_close else "종업/졸업식", g.w_close or g.end, True),
        ("개학일", g.open, "1학기 중간고사 시작", g.exams["t1m"][0], True),
        ("여름개학식일", g.s_open, "2학기 중간고사 시작", g.exams["t2m"][0], True),
    ]
    for a_name, a, b_name, b, allow_eq in seq:
        if a and b and (a > b if allow_eq else a >= b):
            c.err(t, f"순서 오류: {a_name}({fmt(a)}) → {b_name}({fmt(b)})")
            bad = True
    if not bad:
        c.ok(t, "고사 기간 순서·일수·요일 이상 없음")


def check_key_dates(c, g, holidays, settings):
    t = f"점검8 {g.label} 주요 일자"
    y = settings.school_year
    lo, hi = date(y, 3, 1), date(y + 1, 3, 1) - timedelta(days=1)
    items = [("개학일", "open", g.open), ("여름방학식일", "s_close", g.s_close), ("여름개학식일", "s_open", g.s_open),
             ("겨울방학식일", "w_close", g.w_close), ("겨울개학식일", "w_open", g.w_open),
             ("종업식일" if g.label == "1~2학년" else "졸업일", "end_12" if g.label == "1~2학년" else "grad_3", g.end)]
    bad = False
    for name, key, d in items:
        if not d:
            continue
        cell = g.rv.cell(key)
        if not (lo <= d <= hi):
            c.err(t, f"{name}({fmt(d)})이 {y}학년도({lo}~{hi}) 범위를 벗어났습니다. (이전 학년도 양식 재사용 여부 확인)", cell)
            bad = True
            continue
        why = day_issue(d, holidays)
        if why:
            lvl = c.warn if key in ("end_12", "grad_3") else c.err
            lvl(t, f"{name}({fmt(d)})이 {why}입니다.", cell)
            bad = True
    chain = [(n, d) for n, _, d in items if d]
    for (n1, d1), (n2, d2) in zip(chain, chain[1:]):
        if d1 > d2:
            c.err(t, f"순서 오류: {n1}({fmt(d1)})이 {n2}({fmt(d2)})보다 늦습니다.")
            bad = True
    # 겨울방학식과 동시에 종업식(겨울 개학식 공란)이면 방학식일 = 종업/졸업일
    if g.w_close and g.end and not g.w_open and g.w_close != g.end:
        c.err(t, f"겨울방학 개학식일이 공란이면 겨울방학식일({fmt(g.w_close)})과 "
                 f"{'종업식일' if g.label == '1~2학년' else '졸업일'}({fmt(g.end)})은 같아야 합니다. (양식 안내)",
              g.rv.cell("w_open"))
        bad = True
    if g.label == "3학년" and not g.rv.has("grad_3") and g.rv.has("end_12"):
        c.warn(t, "3학년은 '졸업일' 열에 기재해야 합니다. (종업식일 열에 입력됨)", g.rv.cell("end_12"))
        bad = True
    if g.label == "1~2학년" and g.rv.has("grad_3"):
        c.warn(t, "1~2학년 행에 '졸업일'이 기재되어 있습니다. 종업식일 열을 사용하세요.", g.rv.cell("grad_3"))
        bad = True
    if not bad:
        c.ok(t, "학년도 범위·요일·순서 이상 없음")


def check_total_days(c, g, settings):
    t = f"점검9 {g.label} 연간 수업일수"
    total = g.sem1 + g.sem2
    if total == 0:
        return
    note = str(g.rv.raw("note")).strip() if g.rv.has("note") else ""
    if total < settings.min_class_days or total >= settings.max_class_days:
        rng = f"{settings.min_class_days}일 미만" if total < settings.min_class_days else f"{settings.max_class_days}일 이상"
        if note:
            c.warn(t, f"연간 수업일수 {total}일({rng}) - 비고 사유 확인: '{note}'", g.rv.cell("note"))
        else:
            c.err(t, f"연간 수업일수 {total}일({rng})인데 비고란에 사유가 없습니다.", g.rv.cell("note"))
    else:
        c.ok(t, f"연간 수업일수 {total}일 (기준 {settings.min_class_days}일 이상 {settings.max_class_days}일 미만)")


def check_grade_pair_vacation(c, g12, g3):
    t = "점검8 1~2학년 vs 3학년 방학 일정"
    diffs = []
    for name, a, b, key in (("여름방학식일", g12.s_close, g3.s_close, "s_close"),
                            ("여름개학식일", g12.s_open, g3.s_open, "s_open"),
                            ("겨울방학식일", g12.w_close, g3.w_close, "w_close")):
        if a and b and a != b:
            diffs.append((name, a, b, key))
    for name, a, b, key in diffs:
        c.warn(t, f"{name} 학년 간 상이: 1~2학년({fmt(a)}) vs 3학년({fmt(b)}) - 의도한 차이인지 확인", g3.rv.cell(key))
    if not diffs:
        c.ok(t, "여름방학·겨울방학식일 학년 간 동일")


# ============================================================
# 파일 단위 점검
# ============================================================
def detect_file_year(df):
    """제목 셀의 'OOOO학년도'. '서식 활용 금지' 같은 안내 문구는 제외."""
    for i in range(min(len(df), 4)):
        for v in df.iloc[i].tolist():
            if isinstance(v, str) and "학년도" in v and "금지" not in v and "서식" not in v:
                m = re.search(r"(20\d\d)\s*학년도", v)
                if m:
                    return int(m.group(1))
    return None


def detect_level_from_title(df):
    for i in range(min(len(df), 4)):
        for v in df.iloc[i].tolist():
            if isinstance(v, str) and "학학교" not in v and "학년도 학사일정" in v:
                for k in ("중학교", "고등학교", "각종학교"):
                    if k in v:
                        return k
    return ""


def check_workbook(file_name, df, holidays, settings: Settings) -> FileResult:
    res = FileResult(file_name)
    fc = Collector()
    base = os.path.basename(file_name)

    ty = detect_file_year(df)
    if ty and ty != settings.school_year:
        fc.err("점검0 양식", f"파일 제목은 {ty}학년도인데 선택한 학년도는 {settings.school_year}입니다. "
                           "학년도 설정 또는 양식(이전 학년도 서식 재사용 여부)을 확인하세요.")
    title_level = detect_level_from_title(df)

    cm, fallback = extract_column_indices(df)
    if fallback:
        fc.warn("점검0 양식", "헤더에서 자동 인식하지 못해 기본 열 위치를 쓴 항목: " + ", ".join(fallback)
                + " (양식 변경/셀 병합·삭제 여부 확인)")

    # --- 학교별 행 묶기 (연번 기준; 연번이 없으면 학교명) ---
    start = find_header_end(df)
    groups: dict[str, dict] = {}
    order: list[str] = []
    last_key = None
    for idx in range(start, df.shape[0]):
        row = df.iloc[idx]
        serial = "" if is_blank(row.iloc[cm["serial"]]) else str(row.iloc[cm["serial"]]).strip()
        if serial == "예시":
            continue
        grade = norm_grade(row.iloc[cm["grade"]])
        if not grade:
            continue
        name = "" if is_blank(row.iloc[cm["school_name"]]) else str(row.iloc[cm["school_name"]]).strip()
        key = serial or name
        if not key:
            key = last_key
        elif key in groups and grade in groups[key]:
            # 같은 연번에 같은 학년 행이 또 있음 -> 다른 학교로 취급
            key = f"{key}#{idx}"
        if not key:
            continue
        if key not in groups:
            groups[key] = {"name": name, "serial": serial}
            order.append(key)
        groups[key][grade] = (idx, row)
        if name and not groups[key]["name"]:
            groups[key]["name"] = name
        last_key = key

    if not groups:
        fc.err("점검0 양식", "데이터 행(적용학년 1~2 / 3)을 찾을 수 없습니다. 양식이 맞는지 확인하세요.")
        res.file_findings = fc.items
        return res

    for key in order:
        grp = groups[key]
        res.schools.append(_check_school(grp, key, base, cm, df, holidays, settings, title_level))
    res.file_findings = fc.items
    return res


def _check_school(grp, key, base, cm, df, holidays, settings, title_level) -> SchoolResult:
    bad_cells: list = []
    y = settings.school_year
    views = {g: RowView(grp[g][0], grp[g][1], cm, y, bad_cells) for g in (G12, G3) if g in grp}

    # 학교 식별 (파일명이 아닌 양식의 학교명 사용)
    sname = grp.get("name") or ""
    if not sname:
        sname = f"(학교명 미기재, 연번 {grp.get('serial') or key})"
    sr = SchoolResult(school=sname, key=key)
    c = Collector()

    # 학교급
    level_raw = ""
    for v in views.values():
        if v.has("school_level"):
            level_raw = str(v.raw("school_level"))
            break
    lv = level_raw.strip()
    is_middle = lv.startswith("중") or (not lv and title_level == "중학교")
    kind = "middle" if is_middle else ("high" if lv.startswith("고") or (not lv and title_level == "고등학교") else "")

    # 학교명 표기
    if grp.get("name") and not grp["name"].endswith(("학교", "분교")):
        c.warn("점검0 양식", f"학교명 '{grp['name']}'은 정식 명칭(OO중학교/OO고등학교)으로 입력해야 합니다.", "")

    if G12 not in views or G3 not in views:
        miss = "1~2학년" if G12 not in views else "3학년"
        c.err("점검0 양식", f"{miss} 행이 없습니다. (휴교/해당 학년 없음도 2개 행을 모두 입력해야 함)")
        sr.findings = c.items
        return sr

    g12 = load_grade(views[G12], G12, settings)
    g3 = load_grade(views[G3], G3, settings)
    absent12, absent3 = is_absent_grade(views[G12], g12), is_absent_grade(views[G3], g3)

    if not grp.get("name") and absent12 and absent3:
        c.warn("점검0 양식", "입력된 데이터가 없는 빈 행입니다. (학교명·날짜·수업일수 모두 공란)")
        sr.findings = c.items
        return sr

    for lab, ab in (("1~2학년", absent12), ("3학년", absent3)):
        if ab:
            c.info("점검0 양식", f"{lab}: 해당 학년 없음/휴교로 판단되어 점검에서 제외했습니다. (비고 또는 수업일수 0·날짜 공란)")

    active = [g for g, ab in ((g12, absent12), (g3, absent3)) if not ab]

    if not absent12 and not absent3:
        check_open_dates(c, g12, g3)
    for g in active:
        check_sem1(c, g, holidays)
    for g in active:
        check_sem2(c, g, holidays)
    for g in active:
        check_discretionary(c, g, holidays, settings)
    if not absent3:
        check_middle3_final(c, g3, settings, is_middle)
    if not absent12 and not absent3:
        check_final_exam_order(c, g12, g3, holidays, settings, kind)
    for g in active:
        check_exams(c, g, holidays)
    for g in active:
        check_key_dates(c, g, holidays, settings)
    if not absent12 and not absent3:
        check_grade_pair_vacation(c, g12, g3)
    for g in active:
        check_total_days(c, g, settings)

    for cell, txt in bad_cells:
        c.err("점검0 양식", f"날짜로 읽을 수 없는 값 '{txt}'", cell)

    sr.findings = c.items
    return sr
