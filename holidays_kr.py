"""학년도(3.1~다음해 2.말) 기준 공휴일 자동 생성 (Streamlit 비의존 모듈)."""
from datetime import date, timedelta

from korean_lunar_calendar import KoreanLunarCalendar

# 법정 공휴일은 아니지만 학사일정에 영향을 주는 임시공휴일/선거일 프리셋.
# 학년도 -> {날짜: 이름}.  매년 갱신 필요(사이드바에서 수동 추가도 가능).
EXTRA_HOLIDAYS = {
    2025: {date(2025, 6, 3): "제21대 대통령선거일"},
    2026: {date(2026, 6, 3): "제9회 전국동시지방선거일"},
}


def lunar_to_solar(lunar_year, lunar_month, lunar_day):
    cal = KoreanLunarCalendar()
    cal.setLunarDate(lunar_year, lunar_month, lunar_day, False)
    return date(*map(int, cal.SolarIsoFormat().split("-")))


def next_weekday_not_in(start, existing):
    """start 이후 첫 평일(기존 공휴일과 겹치지 않는 날)"""
    d = start
    while d.weekday() >= 5 or d in existing:
        d += timedelta(days=1)
    return d


def apply_substitute_single(holiday_date, name, all_dates, no_substitute=False):
    """1일짜리 공휴일의 대체공휴일.
    토/일요일이거나, 이미 등록된 다른 공휴일과 겹치면(예: 어린이날=부처님오신날) 대체공휴일 부여."""
    result = [(holiday_date, name)]
    if no_substitute:
        return result
    if holiday_date.weekday() >= 5 or holiday_date in all_dates:
        occupied = all_dates | {holiday_date}
        sub = next_weekday_not_in(holiday_date + timedelta(days=1), occupied)
        result.append((sub, f"{name} 대체공휴일"))
    return result


def apply_substitute_holiday3(center_date, name, all_dates):
    """설날/추석 3일 연휴. 연휴 3일 중 하루라도 '일요일'이거나 다른 공휴일과 겹치면 대체공휴일 1일.
    (토요일만 겹치는 경우는 대체공휴일 없음 - 예: 2026 추석 9/24~26)"""
    base_days = [center_date - timedelta(days=1), center_date, center_date + timedelta(days=1)]
    result = [(d, f"{name} 연휴") for d in base_days]
    overlap = any(d.weekday() == 6 or d in all_dates for d in base_days)
    if overlap:
        occupied = all_dates | set(base_days)
        sub = next_weekday_not_in(base_days[-1] + timedelta(days=1), occupied)
        result.append((sub, f"{name} 대체공휴일"))
    return result


def generate_holidays(school_year):
    """학년도(school_year) 기준 공휴일(평일만) {date: 이름}"""
    Y = school_year
    all_dates = set()
    holidays = []

    buddha = lunar_to_solar(Y, 4, 8)
    chuseok_center = lunar_to_solar(Y, 8, 15)
    seollal_center = lunar_to_solar(Y + 1, 1, 1)

    # (날짜, 이름, 대체공휴일 미적용 여부)
    fixed = [
        (date(Y, 3, 1), "삼일절", False),
        (date(Y, 5, 5), "어린이날", False),
        (date(Y, 6, 6), "현충일", True),
        (date(Y, 8, 15), "광복절", False),
        (date(Y, 10, 3), "개천절", False),
        (date(Y, 10, 9), "한글날", False),
        (date(Y, 12, 25), "기독탄신일", False),
        (date(Y + 1, 1, 1), "신정", True),  # 신정은 대체공휴일 없음
    ]
    if Y >= 2026:
        # 2026년부터 공휴일 재지정. 대체공휴일 대상 여부는 법령 확인 필요(2026은 금요일이라 영향 없음)
        fixed.append((date(Y, 7, 17), "제헌절", True))

    for hdate, hname, no_sub in fixed:
        for d, n in apply_substitute_single(hdate, hname, all_dates, no_sub):
            all_dates.add(d)
            holidays.append((d, n))

    for d, n in apply_substitute_single(buddha, "부처님오신날", all_dates, False):
        all_dates.add(d)
        holidays.append((d, n))
    for d, n in apply_substitute_holiday3(chuseok_center, "추석", all_dates):
        all_dates.add(d)
        holidays.append((d, n))
    for d, n in apply_substitute_holiday3(seollal_center, "설날", all_dates):
        all_dates.add(d)
        holidays.append((d, n))

    for d, n in EXTRA_HOLIDAYS.get(Y, {}).items():
        if d not in all_dates:
            all_dates.add(d)
            holidays.append((d, n))

    start = date(Y, 3, 1)
    end = date(Y + 1, 3, 1) - timedelta(days=1)
    holidays = [(d, n) for d, n in holidays if start <= d <= end and d.weekday() < 5]
    return dict(sorted(holidays, key=lambda x: x[0]))
