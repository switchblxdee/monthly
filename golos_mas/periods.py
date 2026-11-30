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
