import argparse
import json
import os
import tempfile
from decimal import Decimal
from pathlib import Path
from . import __version__
from .graph import create_graph
from .verify import file_sha256


class MeteredModel:
    """Track token usage reported by the model during one CLI run."""

    RATE_RUB_PER_TOKEN = Decimal(800) / 1_000_000

    def __init__(self, model):
        self.model = model
        self.tokens = 0
        self.counted_requests = 0
        self.requests_without_usage = 0

    def invoke(self, messages):
        self.requests_without_usage += 1
        response = self.model.invoke(messages)
        usage = getattr(response, 'usage_metadata', None) or {}
        total = usage.get('total_tokens')
        if total is None:
            metadata = getattr(response, 'response_metadata', None) or {}
            total = (metadata.get('token_usage') or {}).get('total_tokens')
        if type(total) is int and total >= 0:
            self.tokens += total
            self.counted_requests += 1
            self.requests_without_usage -= 1
        return response

    def format_summary(self):
        if self.requests_without_usage and not self.counted_requests:
            return 'токены GigaChat: нет данных; оценка стоимости недоступна'
        tokens = f'{self.tokens:,}'.replace(',', ' ')
        cost = f'{self.tokens * self.RATE_RUB_PER_TOKEN:.4f}'.replace('.', ',')
        summary = f'токены GigaChat: {tokens}; оценка стоимости: {cost} ₽'
        if self.requests_without_usage:
            summary += f' (учтены только ответы со статистикой; без статистики: {self.requests_without_usage})'
        return summary


def main():
    p=argparse.ArgumentParser(description='Голос IT: сборка отчёта из Excel')
    p.add_argument('--version', action='version', version=f'golos-it {__version__}')
    p.add_argument('workbook'); p.add_argument('--current-sheet',help='Лист приоритетов; при отсутствии определяется по --report-month')
    previous=p.add_mutually_exclusive_group()
    previous.add_argument('--previous-sheet')
    previous.add_argument('--no-previous',action='store_true',help='Не искать лист предыдущего месяца')
    p.add_argument('--schema-json',help='Необязательное сопоставление столбцов книги')
    p.add_argument('--mau-boundaries',choices=['ambiguous','upper','lower'],default='upper',help='Правило границ 1000 и 20000 при проверке методики')
    p.add_argument('--detail-sheet',action='append',dest='detail_sheets',help='Лист детализации; можно указать несколько раз')
    p.add_argument('--report-month',help='Фильтр дат детализации в формате YYYY-MM')
    p.add_argument('--topic-map-json',help='Явные сопоставления тем приоритетов и детализации')
    p.add_argument('--promises-json',help='Необязательный снимок реестра обещаний')
    p.add_argument('--statuses-json',help='Дополнительный файл статусов и сроков')
    p.add_argument('--template',help='Исходный PPTX образца для сохранения оформления')
    p.add_argument('--target-platform',choices=['native','windows','macos','linux'],default='native',help='ОС получателя: windows — Arial и проверка вёрстки; macos/linux — исходные шрифты; native — ОС сборки')
    p.add_argument('--windows-ready',action='store_true',help='Синоним --target-platform windows')
    p.add_argument('--keep-sb-sans',action='store_true',help='Для Windows сохранить и встроить SB Sans вместо стандартного Arial')
    p.add_argument('--font-dir',action='append',dest='font_dirs',default=[],help='Дополнительный каталог статических TTF; можно указать несколько раз')
    p.add_argument('--period',help='Название периода на слайдах; по умолчанию из --report-month'); p.add_argument('--output',required=True)
    p.add_argument('--gigachat-match',action='store_true',help='Сопоставлять темы через внутренний GigaChat')
    p.add_argument('--gigachat-max-candidates',type=int,default=0,help='Лимит уникальных обращений на тему: 0 — без лимита')
    p.add_argument('--max-quotes-per-topic',type=int,choices=[1,2,3],default=3,help='Максимум выбранных цитат на детальных страницах темы (по умолчанию 3)')
    p.add_argument('--gigachat-quotes',action='store_true',help='Отправлять маскированные обращения во внутренний GigaChat для выбора цитат')
    p.add_argument('--gigachat',action='store_true',help='Разрешить запросы к внутреннему GigaChat для сопоставления тем или выбора цитат')
    args=p.parse_args()
    from .portable import resolve_target_platform
    args.target_platform = resolve_target_platform(args.target_platform, args.windows_ready)
    args.windows_ready=args.target_platform=='windows'
    if args.font_dirs and not args.windows_ready:p.error('--font-dir требует --windows-ready')
    if args.keep_sb_sans and not args.windows_ready:p.error('--keep-sb-sans используется с --target-platform windows')
    from .portable import WindowsFontPreflight
    font_state={'windows_ready':args.windows_ready,'target_platform':args.target_platform,'windows_font_policy':'sb-sans' if args.keep_sb_sans else 'standard','font_dirs':args.font_dirs,'template':args.template}
    if args.gigachat_max_candidates<0: p.error('--gigachat-max-candidates должен быть неотрицательным')
    if args.gigachat_max_candidates and not args.gigachat_quotes: p.error('--gigachat-max-candidates требует --gigachat-quotes')
    if (args.gigachat_quotes or args.gigachat_match) and not args.gigachat: p.error('--gigachat-quotes и --gigachat-match требуют --gigachat')
    if args.report_month:
        from datetime import datetime
        import re
        if not re.fullmatch(r'\d{4}-\d{2}', args.report_month): p.error('--report-month должен быть в формате YYYY-MM')
        try: datetime.strptime(args.report_month, '%Y-%m')
        except ValueError: p.error('--report-month должен быть в формате YYYY-MM')
    if not args.period:
        if args.report_month:
            from .periods import format_period
            args.period=format_period(args.report_month)
    output_path=Path(args.output).resolve()
    audit_path=output_path.with_suffix('.audit.json')
    inputs=[Path(value).resolve() for value in (args.workbook,args.template,args.statuses_json,args.promises_json,args.topic_map_json,args.schema_json) if value]
    if any(path.resolve() in inputs for path in (output_path,audit_path)):
        p.error('Выходная презентация и файл аудита не должны совпадать с исходными файлами')
    try:font_state.update(WindowsFontPreflight()(font_state))
    except (OSError,ValueError) as exc:p.error(str(exc))
    llm=None
    if args.gigachat_match or args.gigachat_quotes:
        from .gigachat_config import configuration_error, configured_model, ConnectionConfigurationError
        if error:=configuration_error(): p.error(error)
        from langchain_gigachat import GigaChat
        try: llm=configured_model(GigaChat)
        except ConnectionConfigurationError as exc: p.error(str(exc))
    usage = MeteredModel(llm)
    if llm is not None:
        llm = usage
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='.golos-report-', dir=output_path.parent) as workdir:
        staged_deck = Path(workdir) / 'report.pptx'
        staged_audit = Path(workdir) / 'report.audit.json'
        from .portable import CompatibilityError
        from .font_embedding import FontEmbeddingError
        try:
            result=create_graph(llm, use_model_quotes=args.gigachat_quotes, use_model_matching=args.gigachat_match,max_quote_candidates=args.gigachat_max_candidates).invoke({**font_state,'workbook':args.workbook,'schema_json':args.schema_json,'mau_boundaries':args.mau_boundaries,'template':args.template,'statuses_json':args.statuses_json,'promises_json':args.promises_json,'topic_map_json':args.topic_map_json,'current_sheet':args.current_sheet,'previous_sheet':args.previous_sheet,'auto_previous':not args.no_previous,'detail_sheets':args.detail_sheets,'period':args.period,'report_month':args.report_month,'infer_period':True,'max_quotes_per_topic':args.max_quotes_per_topic,'output':str(staged_deck)})
        except CompatibilityError as exc:
            with tempfile.NamedTemporaryFile(prefix='golos-failed-check-',suffix='.json',dir=output_path.parent,mode='w',encoding='utf-8',delete=False) as diagnostic:
                json.dump({'native_powerpoint_windows':{'verified':False},'failure':str(exc),**exc.report},diagnostic,ensure_ascii=False,indent=2)
            p.exit(2,f'{exc} Диагностика: {diagnostic.name}; {usage.format_summary()}\n')
        except (FontEmbeddingError, ValueError) as exc:
            p.exit(2,f'{exc} {usage.format_summary()}\n')
        with open(staged_audit, 'x', encoding='utf8', opener=_private_file) as handle:
            json.dump(audit_payload(result, args.schema_json), handle, ensure_ascii=False, indent=2, default=str)
        publish_report(staged_deck, staged_audit, output_path, audit_path)
    print(f"Готово: {output_path}; слайдов: {result['slide_count']}; предупреждений: {len(result['warnings'])}; "
          f"аудит: {audit_path}; {usage.format_summary()}")
    compatibility=result.get('compatibility',{})
    print(f'Профиль PPTX: {compatibility.get("profile","standard")}; встроенных начертаний: {len(compatibility.get("embedded_fonts",[]))}; проверка настоящим PowerPoint на Windows: ещё не выполнена.')
    if compatibility.get('missing_custom_fonts'):print('Для Windows не встроены шрифты: '+', '.join(compatibility['missing_custom_fonts'])+'. Для стандартного Arial используйте --target-platform windows; для встраивания SB Sans добавьте --keep-sb-sans --font-dir /путь/к/SB-Sans.')


def _private_file(path, flags):
    return os.open(path, flags, 0o600)


def publish_report(staged_deck, staged_audit, output_path, audit_path):
    backup = staged_audit.with_name('previous.audit.json')
    try:
        os.link(audit_path, backup, follow_symlinks=False)
    except FileNotFoundError:
        backup = None
    os.replace(staged_audit, audit_path)
    try:
        os.replace(staged_deck, output_path)
    except BaseException:
        if backup is None:
            audit_path.unlink()
        else:
            os.replace(backup, audit_path)
        raise


def audit_payload(result, schema_json):
    from .product_metrics import product_metrics, product_signal_values, report_product_signals
    from .template_render import product_key, recurrence_code
    from .source_inventory import product_source_rows, unique_sources

    source_columns = result.get('source_columns', {})
    audit_topics=[]
    for topic in result['topics']:
        entry={k:v for k,v in topic.items() if k not in ('matches','quote_candidates')}
        columns = source_columns.get(topic['sheet'], {})
        entry['recurrence_icon'] = {
            'code': recurrence_code(topic),
            'input_cells': {field: f"{columns[field]}{topic['row']}"
                            for field in ('duration', 'comment') if field in columns},
        }
        entry['matched_references']=[{'sheet':r['sheet'],'row':r['row']} for r in topic.get('matches',[])]
        entry['source_references']=[{'sheet':r['sheet'],'row':r['row'],'source':r.get('source')} for r in topic.get('matches',[])]
        audit_topics.append(entry)
    digest=file_sha256(result['output'])
    grouped={}
    for topic in result['topics']:
        grouped.setdefault((product_key(topic.get('owner')),product_key(topic.get('product'))),[]).append(topic)
    metrics_audit=[{'owner':topics[0].get('owner'),'product':topics[0].get('product'),'metrics':product_metrics(topics)} for topics in grouped.values()]
    for product in metrics_audit:
        for field, metric in product['metrics'].items():
            for reference in metric['references'] + metric['invalid_references']:
                letter = source_columns.get(reference['sheet'], {}).get(field)
                if letter:
                    reference['cell'] = f"{letter}{reference['row']}"
    owners_by_product={}
    for owner,product in grouped: owners_by_product.setdefault(product,set()).add(owner)
    product_sources = []
    for (owner, product), topics in grouped.items():
        high = [topic for topic in topics if topic.get('zone') == 'высокое внимание']
        product_sources.append({
            'owner': topics[0].get('owner'), 'product': topics[0].get('product'),
            'references': product_source_rows(topics, result.get('signals', []), len(owners_by_product[product]) == 1),
            'high_attention_references': product_source_rows(high, []),
            'product_signal_values': product_signal_values(topics),
            'signal_count':report_product_signals(result,topics,len(owners_by_product[product])==1),
        })
        product_entry = product_sources[-1]
        product_entry['source_count'] = len(unique_sources(product_entry['references']))
        product_entry['high_attention_sources'] = unique_sources(product_entry['high_attention_references'])
        summary=product_entry['signal_count']
        field='product_signal_count' if summary['basis']=='priority_column' else 'signal'
        for ref in summary['references']+summary['invalid_references']:
            key = {'unknown_date': 'date', 'missing_topic': 'topic'}.get(ref.get('reason'), field)
            letter=source_columns.get(ref['sheet'],{}).get(key)
            if letter: ref['cell']=f"{letter}{ref['row']}"
    return {'compatibility':result.get('compatibility'),'presentation_sha256':digest,'warnings':result['warnings'],'agent_decisions':result.get('agent_decisions',[]),'source_inventory':result.get('source_inventory'),'source_columns':source_columns,'product_metrics':metrics_audit,'product_sources':product_sources,'topics':audit_topics,'rendered_quotes':result.get('rendered_quotes'),'slide_count':result['slide_count'],'promise_report':result.get('promise_report'),'coverage':result.get('coverage'),'date_filter':result.get('date_filter'),'skipped_rows':result.get('skipped_rows',[]),'narrative':result.get('narrative',''),'narrative_sources':result.get('narrative_sources',[]),'monthly_summary':result.get('monthly_summary'),'source_sheets':{'current':result.get('current_sheet'),'previous':result.get('previous_sheet'),'detail':result.get('detail_sheets'),'schema':schema_json}}


if __name__=='__main__': main()
