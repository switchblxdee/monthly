"""Compute the monthly Summary and retain the Excel rows behind its claims."""
from collections import defaultdict
from datetime import date
from fractions import Fraction
import re
from statistics import median
import textwrap

from .agents import norm, valid_signal
from .periods import parse_month

MONTHS = ('январе', 'феврале', 'марте', 'апреле', 'мае', 'июне',
          'июле', 'августе', 'сентябре', 'октябре', 'ноябре', 'декабре')


def ref(row):
    return {'sheet': row['sheet'], 'row': row['row']}


def number(value):
    return f'{value:,}'.replace(',', ' ')


def percentage(change):
    absolute = abs(change) * 100
    rounded = int(absolute + Fraction(1, 2))
    return f'{"+" if change > 0 else "−"}{rounded}%'


def aggregate(rows, field, keys):
    grouped = defaultdict(list)
    for row in rows:
        grouped[tuple(norm(row.get(key)) for key in keys)].append(row)
    return {key: {'rows': [ref(r) for r in group],
                  'name': str(group[0].get(keys[-1]) or '').strip(),
                  'total': sum(int(r[field]) for r in group) if all(valid_signal(r.get(field)) for r in group) else None}
            for key, group in grouped.items()}


def examples(rows, omitted, last):
    names = {}
    amounts = defaultdict(int)
    for row in rows:
        key = norm(row['product'])
        if key not in omitted and row['signal'] > 0:
            names.setdefault(key, str(row['product']).strip())
            amounts[key] += int(row['signal'])
    order = sorted(names, key=lambda key: (-amounts[key], key))
    listed = ', '.join(names[key] for key in order[:3])
    return listed + ' и др.' if len(names) > 3 and last else listed


class MonthlySummaryAgent:
    def __call__(self, state):
        current = state.get('signals', [])
        previous = state.get('previous_topics', [])
        warnings = list(state.get('warnings', []))
        date_filter = state.get('date_filter')
        skipped = state.get('skipped_rows', [])
        excluded_detail = (date_filter.get('unknown_date_references', []) + date_filter.get('skipped_detail_references', [])
                           if date_filter else [ref(r) for r in skipped if r['kind'] == 'detail'])
        excluded_previous = [ref(r) for r in skipped if r['kind'] == 'previous']
        numeric_rows = [r for r in current if valid_signal(r.get('signal'))]
        total = sum(int(r['signal']) for r in numeric_rows) if numeric_rows else None
        complete = len(numeric_rows) == len(current) and total is not None and not excluded_detail
        previous_complete = previous and not excluded_previous and all(valid_signal(r.get('count')) for r in previous)
        baseline = sum(int(r['count']) for r in previous) if previous_complete else None
        change = Fraction(total - baseline, baseline) if complete and baseline else None

        source_count = len({norm(r.get('source')) for r in current if norm(r.get('source'))})
        product_count = len({norm(r.get('product')) for r in current if norm(r.get('product'))})
        shown_sources, shown_products = max(306, source_count), max(214, product_count)
        month = state.get('report_month')
        label = 'За отчётный период'
        if month:
            year, month_number = parse_month(month)
            label = f'В {MONTHS[month_number - 1]}' + (f' {year} года' if year != date.today().year else '')
        last_digit = shown_sources % 10 if not 11 <= shown_sources % 100 <= 14 else 0
        source_word = {1: 'источник', 2: 'источника', 3: 'источника', 4: 'источника'}.get(last_digit, 'источников')
        header = (f'{label} SberF1 проанализировал {number(shown_sources)} {source_word} обратной связи '
                  f'по {number(shown_products)} продуктам.')
        if total is None:
            header += ' Число сигналов не определено.'
        else:
            header += (' По учтённым строкам зафиксировано ' if not complete else ' Зафиксировано ')
            last_digit = total % 10 if not 11 <= total % 100 <= 14 else 0
            signal_word = {1: 'сигнал', 2: 'сигнала', 3: 'сигнала', 4: 'сигнала'}.get(last_digit, 'сигналов')
            header += f'{number(total)} {signal_word}'
            if change is not None:
                delta = 'без изменений' if abs(change) < Fraction(1, 100) else f'{percentage(change)} к прошлому месяцу'
                header += f' ({delta})'
            header += '.'

        # Detail tabs can be a subset. Keep the requested full historical
        # baseline, but flag owners absent from this month's loaded products.
        current_products = {norm(r.get('product')) for r in current}
        loaded_owners = {norm(r.get('owner')) for r in state.get('topics', [])
                         if norm(r.get('owner')) and (r.get('matches') or norm(r.get('product')) in current_products)}
        previous_owners = {norm(r.get('owner')) for r in previous if norm(r.get('owner'))}
        outside_owners = sorted(previous_owners - loaded_owners) if loaded_owners else []
        if change is not None and outside_owners:
            warnings.append('Summary: состав направлений различается. В прошлом месяце есть направления, '
                            'не найденные в текущей детализации (' + ', '.join(outside_owners) +
                            '). Для дельты взят весь предыдущий лист. Проверьте сопоставимость.')
        if excluded_detail:
            warnings.append('Summary: часть строк детализации не отнесена к отчётному месяцу или пропущена; сравнение и доли опущены.')
        if (previous or excluded_previous) and baseline is None:
            warnings.append('Summary: в предыдущем листе есть пропущенные строки или строки без корректного числа сигналов; сравнение опущено.')
        elif baseline == 0:
            warnings.append('Summary: в предыдущем листе нулевая база; процентное сравнение опущено.')

        paragraphs = [header]
        drivers, driver_pool = [], []
        if change:
            products = aggregate(current, 'signal', ('product',))
            old_products = aggregate(previous, 'count', ('product',))
            comparable = []
            for key, item in products.items():
                prior = old_products.get(key)
                if item['total'] is not None and prior and prior['total']:
                    growth = Fraction(item['total'] - prior['total'], prior['total'])
                    comparable.append((key, item, prior, growth))
            top = sorted(comparable, key=lambda x: (-x[1]['total'], x[0]))[:10]
            driver_pool = [{'product': item['name'], 'current': item['total'], 'previous': prior['total'],
                            'display_change': percentage(growth) if growth else '0%',
                            'current_rows': item['rows'], 'previous_rows': prior['rows']}
                           for _, item, prior, growth in top]
            ranked = sorted((x for x in top if x[3] * change > 0),
                            key=lambda x: (-abs(x[3]), -x[1]['total'], x[0]))[:4]
            for key, item, prior, growth in ranked:
                drivers.append({'product': item['name'], 'current': item['total'], 'previous': prior['total'],
                                'display_change': percentage(growth),
                                'current_rows': item['rows'], 'previous_rows': prior['rows']})
            if drivers:
                direction = 'роста' if change > 0 else 'снижения'
                entries = ', '.join(f"{d['product']} ({d['display_change']})" for d in drivers)
                paragraphs.append(f'Драйверы {direction} количества сигналов — {entries}.')

        comparable_previous = [] if excluded_previous else previous
        themes, conclusion_products = self.conclusion(current, comparable_previous, total, paragraphs, drivers) if complete and total else ([], [])
        trends = []
        for theme in sorted(themes, key=lambda t: (-t['total'], t['theme']))[:3]:
            percent = int(Fraction(theme['total'] * 100, total) + Fraction(1, 2))
            name = textwrap.shorten(theme['theme'], width=105, placeholder='…')
            line = f'«{name}» — {percent}% сигналов месяца.'
            if theme.get('display_change'):
                line += f" Динамика к прошлому месяцу: {theme['display_change']}."
            trends.append({'text': line, 'current_rows': theme['current_rows'], 'previous_rows': theme['previous_rows']})
        facts = {'report_month': month, 'sources': {'actual': source_count, 'shown': shown_sources},
                 'products': {'actual': product_count, 'shown': shown_products},
                 'previous_owners_outside_current_detail': outside_owners,
                 'current_total': total, 'current_complete': complete, 'previous_total': baseline,
                 'delta': ('без изменений' if abs(change) < Fraction(1, 100) else percentage(change)) if change is not None else None,
                 'current_signal_rows': [ref(r) for r in numeric_rows],
                 'current_inventory_rows': [ref(r) for r in current],
                 'excluded_detail_rows': excluded_detail, 'excluded_previous_rows': excluded_previous,
                 'previous_rows': [ref(r) for r in previous], 'driver_pool': driver_pool,
                 'drivers': drivers, 'themes': themes, 'conclusion_products': conclusion_products, 'trends': trends,
                 'paragraphs': paragraphs}
        refs = {(r['sheet'], r['row']): r for item in themes + conclusion_products for r in item['current_rows']}
        return {'monthly_summary': facts, 'narrative': '\n\n'.join(paragraphs),
                'narrative_sources': list(refs.values()), 'warnings': warnings}

    def conclusion(self, current, previous, total, paragraphs, drivers):
        grouped = defaultdict(list)
        by_product = defaultdict(list)
        for row in current:
            grouped[norm(row['topic'])].append(row)
            by_product[norm(row['product'])].append(row)
        old = defaultdict(dict)
        for (theme, product), item in aggregate(previous, 'count', ('topic', 'product')).items():
            old[theme][product] = item
        amounts = {key: sum(int(r['signal']) for r in rows) for key, rows in grouped.items()}
        omitted = {norm(d['product']) for d in drivers}
        eligible = sorted((key for key, value in amounts.items() if value * 100 >= total * 3),
                          key=lambda key: (-amounts[key], key))
        background = median([v for v in amounts.values() if v])
        elevated = next((key for key in eligible[1:] if amounts[key] >= 2 * background), None)
        theme_products = {norm(r['product']) for key in eligible for r in grouped[key] if r['signal'] > 0}
        product_options = {}
        for key, rows in by_product.items():
            if key in omitted or key in theme_products:
                continue
            amount = sum(int(r['signal']) for r in rows)
            if amount * 100 >= total * 3:
                product_options[key] = {'product': str(rows[0]['product']).strip(), 'total': amount,
                                        'current_rows': [ref(r) for r in rows]}
        focus_options = [(amounts[key], 'theme', key) for key in eligible if key != elevated]
        focus_options += [(item['total'], 'product', key) for key, item in product_options.items()]
        selected = sorted(focus_options, key=lambda item: (-item[0], item[1] != 'theme', item[2]))[:2]
        focus = [key for _, kind, key in selected if kind == 'theme']
        conclusion_products = [product_options[key] for _, kind, key in selected if kind == 'product']

        trend = None
        prior_total = None
        for key in eligible:
            current_products = {norm(r['product']) for r in grouped[key]}
            previous_products = old.get(key, {})
            if current_products != previous_products.keys() or any(p['total'] is None for p in previous_products.values()):
                continue
            baseline = sum(p['total'] for p in previous_products.values())
            if baseline and abs(amounts[key] - baseline) * 5 >= baseline:
                trend, prior_total = key, baseline
                break
        used = list(dict.fromkeys(focus + [k for k in (elevated, trend) if k]))
        entries = {}
        for key in used:
            rows = grouped[key]
            name = ' '.join(str(rows[0]['topic']).split()).rstrip('.')
            entries[key] = {'theme': name, 'total': amounts[key], 'current_rows': [ref(r) for r in rows],
                            'previous_rows': [r for p in old[key].values() for r in p['rows']] if key == trend else []}
        def mention(key, last=False):
            name = entries[key]['theme']
            # Topic wording may already include a driver name. Avoid repeating it in the conclusion.
            for driver in drivers:
                name = re.sub(r'(?<!\w)' + re.escape(driver['product']) + r'(?!\w)', '', name, flags=re.IGNORECASE)
            name = ' '.join(name.split()).strip(' ,:–—-()')
            name = textwrap.shorten(name, width=115, placeholder='…') or name[:114] + '…'
            products = examples(grouped[key], omitted, last)
            return f'«{name}»' + (f' ({products})' if products else '') if name else products

        attention = ', '.join(filter(None, (mention(k, not elevated and not trend and not conclusion_products and k == focus[-1]) for k in focus)))
        product_names = ', '.join(p['product'] for p in conclusion_products)
        subjects = []
        if attention:
            subjects.append(f'темы {attention}')
        if product_names:
            product_word = 'продукту' if len(conclusion_products) == 1 else 'продуктам'
            subjects.append(f'обратная связь по {product_word} {product_names}')
        if subjects:
            paragraphs.append(f'В центре внимания — {" и ".join(subjects)}.')
        if elevated and (label := mention(elevated, not trend)):
            paragraphs.append(f'Повышенный поток сигналов зафиксирован по теме {label}.')
        if trend and (label := mention(trend, True)):
            delta=Fraction(amounts[trend]-prior_total, prior_total)
            entries[trend].update(previous=prior_total, display_change=percentage(delta))
            movement = 'выросло' if delta > 0 else 'снизилось'
            paragraphs.append(f'По теме {label} число сигналов {movement} на {percentage(abs(delta))[1:]} к прошлому месяцу.')
        return list(entries.values()), conclusion_products
