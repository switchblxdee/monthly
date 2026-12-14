"""Conservative Russian month/sheet discovery; ambiguous cases never choose a sheet."""
import re
from datetime import datetime

MONTH_FORMS=(('январь','января'),('февраль','февраля'),('март','марта'),('апрель','апреля'),('май','мая'),('июнь','июня'),('июль','июля'),('август','августа'),('сентябрь','сентября'),('октябрь','октября'),('ноябрь','ноября'),('декабрь','декабря'))
PRIORITY_SHEET = re.compile(r'приоритет(?:ы)?[\s_-]+([а-я]+)(?:[\s_-]+(\d{4}))?')


def parse_month(value):
    if not isinstance(value,str) or not re.fullmatch(r'\d{4}-\d{2}',value): raise ValueError('Отчётный месяц должен иметь формат YYYY-MM')
    try: parsed=datetime.strptime(value,'%Y-%m')
    except ValueError: raise ValueError('Отчётный месяц должен иметь формат YYYY-MM') from None
    return parsed.year,parsed.month


def format_period(value):
    year,month=parse_month(value)
    return f'{MONTH_FORMS[month-1][0]} {year}'


def previous_month(value):
    year,month=parse_month(value)
    return f'{year-1:04d}-12' if month==1 else f'{year:04d}-{month-1:02d}'

def priority_sheet_period(name):
    """Return (year or None, month) for a recognized monthly priority tab."""
    match = PRIORITY_SHEET.fullmatch(name.strip().casefold().replace('ё', 'е'))
    if match:
        month_name, year = match.groups()
        for number, forms in enumerate(MONTH_FORMS, 1):
            if month_name in forms:
                return (int(year) if year else None, number)
    return None


def validate_previous_sheet(current, previous, report_month):
    """Check only the date components actually supplied by the two tabs or CLI."""
    prior = priority_sheet_period(previous)
    period = parse_month(report_month) if report_month else priority_sheet_period(current)
    if not prior or not period:
        return  # Custom sheet names are allowed.
    year, month = period
    expected_year = year - (month == 1) if year is not None else None
    expected_month = month - 1 or 12
    if prior[1] != expected_month or (
            prior[0] is not None and expected_year is not None and prior[0] != expected_year):
        expected = MONTH_FORMS[expected_month - 1][0]
        if expected_year is not None:
            expected += f' {expected_year}'
        raise ValueError(f'Лист {previous!r} не соответствует предыдущему месяцу ({expected})')


def dated_priority_months(sheet_names):
    periods = []
    for name in sheet_names:
        parsed = priority_sheet_period(name)
        if parsed is not None and parsed[0]:
            year, month = parsed
            periods.append(f'{year:04d}-{month:02d}')
    return periods


def discover_priority_sheet(sheet_names,month,required):
    year,number=parse_month(month)
    qualified=[];unqualified=[]
    for name in sheet_names:
        parsed = priority_sheet_period(name)
        if parsed == (None, number): unqualified.append(name)
        elif parsed == (year, number): qualified.append(name)
    candidates=qualified or unqualified
    if len(candidates)>1:
        raise ValueError(f'Несколько листов приоритетов для {month}; укажите лист явно')
    if not candidates:
        if required: raise ValueError(f'Не найден лист приоритетов для {month}; укажите --current-sheet')
        return None,False
    return candidates[0],not bool(qualified)
