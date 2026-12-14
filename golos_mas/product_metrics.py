"""Product-level scores: retain source rows and report observed ranges."""
from decimal import Decimal, InvalidOperation

FIELDS=('csat','csat_delta','opinion_score','opinion_delta')

def parse_metric(value):
    if value is None or isinstance(value,bool): return None
    if isinstance(value, float):
        value = format(value, '.12g')
    text=''.join(str(value).split()).replace(',', '.').replace('−', '-').replace('–', '-')
    if not text: return None
    try: number=Decimal(text)
    except InvalidOperation: return None
    return number if number.is_finite() else None


def product_signal_values(topics):
    values = {}
    for topic in topics:
        value = parse_metric(topic.get('product_signal_count'))
        if value is not None and value >= 0 and value == value.to_integral_value():
            values.setdefault(int(value), []).append({'sheet': topic['sheet'], 'row': topic['row']})
    return values


def report_product_signals(state, topics, allow_product_lookup):
    """Keep PPTX badges, QA warnings and audit in sync for incomplete workbooks."""
    from .source_inventory import product_identity
    result = product_signal_summary(topics, state.get('signals', []), allow_product_lookup)
    missing = state.get('incomplete_products', {}).get(product_identity(topics[0]['product']), [])
    if missing and result['basis'] in ('detail_rows', 'incomplete_detail_rows', 'missing'):
        return {**result, 'value': None, 'basis': 'incomplete_detail_rows',
                'invalid_references': result['invalid_references'] + missing}
    return result


def product_signal_summary(topics, signals=(), allow_product_lookup=True):
    """Use the explicit total, or sum every unique, valid detail row for the product."""
    from .agents import valid_signal
    from .source_inventory import product_source_rows,product_identity

    values=product_signal_values(topics)
    explicit=[];invalid=[]
    missing={'','-','—','–','н.д.','н/д','нет данных'}
    for topic in topics:
        raw=topic.get('product_signal_count');reference={'sheet':topic['sheet'],'row':topic['row']}
        if 'product_signal_count' in topic.get('uncached_formulas',[]):
            invalid.append(reference);continue
        if raw is None or str(raw).strip().casefold() in missing: continue
        number=parse_metric(raw)
        if number is None or number<0 or number!=number.to_integral_value(): invalid.append(reference)
        else: explicit.append({**reference,'value':int(number)})
    result={'value':None,'basis':'missing','references':explicit,'invalid_references':invalid}
    if len(values)>1: return {**result,'basis':'conflict'}
    if invalid: return {**result,'basis':'invalid_priority_total'}
    if values: return {**result,'value':next(iter(values)),'basis':'priority_column'}

    records={(r['sheet'],r['row']):r for topic in topics for r in topic.get('matches',[])}
    records.update({(r['sheet'],r['row']):r for r in signals})
    refs=product_source_rows(topics,signals,allow_product_lookup)
    if not refs: return result
    owner=product_identity(topics[0].get('owner'))
    if not allow_product_lookup and any(not owner or product_identity(records[(r['sheet'],r['row'])].get('owner'))!=owner for r in refs):
        return {**result,'basis':'ambiguous_owner'}
    references=[];invalid=[]
    for ref in refs:
        row=records[(ref['sheet'],ref['row'])];value=row.get('signal')
        reference={**ref,'value':int(value) if valid_signal(value) else None}
        references.append(reference)
        if not valid_signal(value): invalid.append(reference)
    return {'value':None if invalid else sum(ref['value'] for ref in references),
            'basis':'incomplete_detail_rows' if invalid else 'detail_rows',
            'scope':'loaded_product_detail_rows_in_period','references':references,'invalid_references':invalid}


def product_metrics(topics):
    result={}
    for key in FIELDS:
        found=[];invalid=[]
        for t in topics:
            raw=t.get(key)
            if key in t.get('uncached_formulas',[]):
                invalid.append({'sheet':t.get('sheet'),'row':t.get('row')});continue
            if raw is None or (isinstance(raw, str) and raw.strip().casefold() in ('', '-', '—', '–', 'н.д.', 'н/д', 'нет данных')): continue
            value=parse_metric(raw)
            ref={'sheet':t.get('sheet'),'row':t.get('row')}
            if value is None: invalid.append(ref)
            else: found.append((value,ref))
        distinct={v for v,_ in found}
        result[key]={'value':format(next(iter(distinct)),'f') if len(distinct)==1 else None,
                     'references':[ref for _,ref in found], 'invalid_references':invalid,
                     'conflict':len(distinct)>1,
                     'observed_values':[format(value, 'f') for value in sorted(distinct)]}
    return result

def format_metric(entry, signed=False):
    def display(value):
        number = Decimal(value)
        text = format(number, 'f').replace('.', ',')
        return ('+' if signed and number > 0 else '') + text

    value = entry.get('value')
    if value is not None:
        return display(value)
    observed = entry.get('observed_values', [])
    if len(observed) > 1:
        return f'{display(observed[0])}…{display(observed[-1])}'
    return '—'
