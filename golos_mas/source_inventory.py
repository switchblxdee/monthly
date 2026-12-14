"""Keep source provenance and counts with the report throughout the graph."""
from collections import Counter, defaultdict
import re

def product_identity(value):
    return re.sub(r'\s+',' ',str(value or '').strip().casefold().replace('ё','е'))

def source_label(record):
    return ' '.join(str(record.get('source') or '').split())


def unique_sources(records):
    """Match the Summary key and preserve first spelling, order and all raw references."""
    labels = {}
    for record in records:
        name = source_label(record)
        if name:
            labels.setdefault(product_identity(name), name)
    return list(labels.values())


def compatible_owner(topic, record):
    owner = product_identity(topic.get('owner'))
    record_owner = product_identity(record.get('owner'))
    return not owner or not record_owner or owner == record_owner


def product_source_rows(topics, signals, allow_product_lookup=True):
    """Sources across all product rows; topic links and direct product lookup stay traceable."""
    product=product_identity(topics[0].get('product')) if topics else ''
    rows={}
    for topic in topics:
        for record in topic.get('matches',[]):
            key=(record['sheet'],record['row'])
            rows[key]={'sheet':key[0],'row':key[1],'source':record.get('source'),'basis':'topic_match'}
    if product:
        owner = product_identity(topics[0].get('owner'))
        for record in signals:
            if product_identity(record.get('product')) != product or not compatible_owner(topics[0], record):
                continue
            if not allow_product_lookup and not (owner and owner == product_identity(record.get('owner'))):
                continue
            key=(record['sheet'],record['row'])
            rows.setdefault(key,{'sheet':key[0],'row':key[1],'source':record.get('source'),'basis':'product'})
    return list(rows.values())


class SourceInventory:
    def __call__(self, state):
        sheets = defaultdict(lambda: {'rows': 0, 'sources': Counter(), 'missing_source_rows': 0})
        labels = defaultdict(dict)
        for record in state.get('signals', []):
            stats = sheets[record['sheet']]
            stats['rows'] += 1
            name = source_label(record)
            if name:
                display = labels[record['sheet']].setdefault(product_identity(name), name)
                stats['sources'][display] += 1
            else:
                stats['missing_source_rows'] += 1
        detail = [{'sheet': sheet, 'rows_in_period': s['rows'],
                   'source_count': len(s['sources']), 'sources': dict(sorted(s['sources'].items())),
                   'missing_source_rows': s['missing_source_rows']}
                  for sheet, s in sorted(sheets.items())]
        represented = {x['sheet'] for x in detail}
        detail.extend({'sheet': name, 'rows_in_period': 0, 'source_count': 0,
                       'sources': {}, 'missing_source_rows': 0}
                      for name in state.get('detail_sheets') or [] if name not in represented)
        date_filter = state.get('date_filter') or {}
        other = Counter(ref['sheet'] for ref in date_filter.get('other_month_references', []))
        unknown = Counter(ref['sheet'] for ref in date_filter.get('unknown_date_references', []))
        skipped = Counter(ref['sheet'] for ref in state.get('skipped_rows', []) if ref.get('kind') == 'detail')
        for sheet in detail:
            name = sheet['sheet']
            sheet['rows_excluded_other_month'] = other[name]
            sheet['rows_excluded_unknown_date'] = unknown[name]
            sheet['skipped_invalid_rows'] = skipped[name]
            sheet['parsed_rows_all_periods'] = sheet['rows_in_period'] + other[name] + unknown[name]
            sheet['nonempty_rows_seen'] = sheet['parsed_rows_all_periods'] + skipped[name]
        return {'source_inventory': {'priority_sheet': state.get('current_sheet'),
                'priority_rows': len(state.get('topics', [])),
                'previous_sheet': state.get('previous_sheet'),
                'previous_rows': len(state.get('previous_topics', [])),
                'detail_sheets': detail, 'detail_rows_in_period': len(state.get('signals', [])),
                'skipped_rows': len(state.get('skipped_rows', [])),
                'date_filter': state.get('date_filter')}}
