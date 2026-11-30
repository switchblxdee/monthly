import os
from zipfile import ZipFile

import pytest

from golos_mas.monthly_summary import MonthlySummaryAgent


def detail(row, product, theme, value, source=None):
    return {'sheet': 'SW', 'row': row, 'product': product, 'topic': theme,
            'signal': value, 'source': source or f'Канал {row}'}


def prior(row, product, theme, value):
    return {'sheet': 'приоритет октябрь', 'row': row, 'product': product, 'topic': theme, 'count': value}


def summary(current, previous=()):
    return MonthlySummaryAgent()({'signals': current, 'previous_topics': previous,
                                  'report_month': '2026-11', 'warnings': []})['monthly_summary']


def test_drivers_require_both_rankings_and_do_not_repeat_in_conclusion():
    current = [detail(i, f'Продукт {i}', 'Доступ к сервису', signals)
               for i, signals in enumerate((200, 180, 160, 150, 140, 130, 120, 110, 100, 90, 80), 1)]
    current.append(detail(12, 'Редкий продукт', 'Редкое обращение', 1))
    previous = [prior(i, f'Продукт {i}', 'Доступ к сервису', signals)
                for i, signals in enumerate((100, 60, 160, 180, 100, 70, 120, 120, 120, 80, 1), 1)]
    result = summary(current, previous)
    assert result['sources'] == {'actual': 12, 'shown': 306}
    assert result['products'] == {'actual': 12, 'shown': 214}
    assert result['current_total'] == sum(r['signal'] for r in current)
    assert result['previous_total'] == sum(r['count'] for r in previous)
    assert len(result['driver_pool']) == 10
    assert 'Продукт 11' not in {r['product'] for r in result['driver_pool']}
    assert [(p['product'], p['display_change']) for p in result['drivers']] == [
        ('Продукт 2', '+200%'), ('Продукт 1', '+100%'), ('Продукт 6', '+86%'), ('Продукт 5', '+40%')]
    assert result['drivers'][0]['previous_rows'] == [{'sheet': 'приоритет октябрь', 'row': 2}]
    conclusion = ' '.join(result['paragraphs'][2:])
    assert '«Доступ к сервису»' in conclusion and 'Редкое обращение' not in conclusion
    assert all(p['product'] + ')' not in conclusion and p['product'] + ',' not in conclusion for p in result['drivers'])


@pytest.mark.parametrize(('value', 'delta', 'driver'), [
    (107, '+7%', '+7%'), (93, '−7%', '−7%'), (100, 'без изменений', None),
])
def test_monthly_volume_delta_and_direction(value, delta, driver):
    result = summary([detail(2, 'Продукт', 'Тема', value)], [prior(2, 'Продукт', 'Тема', 100)])
    assert result['delta'] == delta
    assert [d['display_change'] for d in result['drivers']] == ([driver] if driver else [])


def test_decimal_change_below_one_percent_and_theme_share_at_three_percent():
    current = [detail(2, 'A', 'Частая тема', 970), detail(3, 'B', 'Редкая тема', 30)]
    previous = [prior(2, 'A', 'Частая тема', 975), prior(3, 'B', 'Редкая тема', 30)]
    facts = summary(current, previous)
    assert facts['delta'] == 'без изменений'
    assert 'Редкая тема' in {t['theme'] for t in facts['themes']}


def test_missing_comparison_and_actual_counts_above_minimums():
    rows = [detail(i, f'Продукт {i}', 'Общая тема', 1) for i in range(321)]
    facts = summary(rows)
    assert facts['sources'] == {'actual': 321, 'shown': 321}
    assert facts['products'] == {'actual': 321, 'shown': 321}
    assert facts['delta'] is None and facts['drivers'] == []
    assert 'к прошлому месяцу' not in facts['paragraphs'][0]
    incomplete = summary(rows + [detail(400, 'Дополнительный продукт', 'Тема', None)],
                         [prior(2, 'Продукт 1', 'Общая тема', 1)])
    assert not incomplete['current_complete'] and incomplete['delta'] is None
    assert not incomplete['themes']


def test_product_is_eligible_when_its_individual_themes_are_below_threshold():
    rows = [detail(i, 'Сервис A', f'Тема {i}', 2) for i in range(1, 6)]
    rows += [detail(i, 'Фоновый сервис', 'Массовая тема', 2) for i in range(6, 51)]
    facts = summary(rows)
    assert [p['product'] for p in facts['conclusion_products']] == ['Сервис A']
    assert facts['conclusion_products'][0]['total'] == 10
    assert all(f'Тема {i}' not in facts['paragraphs'][-1] for i in range(1, 6))


def test_same_theme_under_another_product_is_not_a_comparable_baseline():
    rows = [detail(2, 'Сервис A', 'Сбой входа', 40)]
    facts = summary(rows, [prior(2, 'Сервис B', 'Сбой входа', 80)])
    assert facts['delta'] == '−50%'
    assert 'previous' not in facts['themes'][0]
    assert all('снизилось на' not in p for p in facts['paragraphs'])
    comparable = summary(rows, [prior(2, 'Сервис A', 'Сбой входа', 80)])
    assert comparable['themes'][0]['display_change'] == '−50%'


@pytest.mark.parametrize('excluded_field', ['unknown_date_references', 'skipped_detail_references'])
def test_excluded_current_rows_do_not_produce_complete_comparisons(excluded_field):
    missing = {'sheet': 'SW', 'row': 3}
    state = {'signals': [detail(2, 'Сервис A', 'Проблема', 40)],
             'previous_topics': [prior(2, 'Сервис A', 'Проблема', 80)],
             'date_filter': {excluded_field: [missing]}}
    facts = MonthlySummaryAgent()(state)['monthly_summary']
    assert facts['current_total'] == 40 and not facts['current_complete']
    assert facts['excluded_detail_rows'] == [missing]
    assert facts['delta'] is None and not facts['drivers'] and not facts['themes']


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'), reason='Set GOLOS_TEST_TEMPLATE')
def test_long_summary_is_split_without_losing_any_names_or_percentages():
    from golos_mas.template_render import summary_pages, xml

    with ZipFile(os.environ['GOLOS_TEST_TEMPLATE']) as template:
        slide = xml(template.read('ppt/slides/slide2.xml'))
    header = 'В ноябре зафиксировано 1 461 сигнал (+31% к прошлому месяцу).'
    name = 'Очень длинное название корпоративной платформы сопровождения процессов'
    drivers = 'Драйверы роста — ' + ', '.join(f'{name} {i} (+100%)' for i in range(120))
    paragraphs = [header, drivers]
    pages = summary_pages(slide, paragraphs)
    assert len(summary_pages(slide, [header])) == 1
    assert len(pages) > 2
    assert ''.join(c for page in pages for part in page for c in part if not c.isspace()) == ''.join(
        c for part in paragraphs for c in part if not c.isspace()
    )


@pytest.mark.parametrize('template_env', ['GOLOS_TEST_TEMPLATE', 'GOLOS_TEST_SUMMARY_TEMPLATE'])
def test_updated_slide_two_binds_all_reference_panels(tmp_path, template_env):
    if not os.environ.get(template_env):
        pytest.skip(f'Set {template_env}')
    import json
    from openpyxl import Workbook
    from golos_mas.graph import create_graph
    from golos_mas.template_render import N, content, xml

    workbook = Workbook()
    priority = workbook.active
    priority.title = 'приоритет ноябрь 2026'
    priority.append(['продукт', 'тема', 'кол-во сигналов', 'общий балл', 'статус для Summary'])
    priority.append(['Продукт A', 'Ошибки подключения', 70, 11, 'Ожидается поставка'])
    priority.append(['Продукт B', 'Задержки запуска', 30, 10, None])
    detail = workbook.create_sheet('SW')
    detail.append(['дата', 'источник', 'продукт', 'тема', 'сигнал'])
    detail.append(['10.11.2026', 'Чат', 'Продукт A', 'Ошибки подключения', 70])
    detail.append(['10.11.2026', 'Чат', 'Продукт B', 'Задержки запуска', 30])
    path = tmp_path / 'book.xlsx'
    workbook.save(path)
    statuses = tmp_path / 'statuses.json'
    statuses.write_text(json.dumps([{'product': 'Продукт B', 'topic': 'Задержки запуска',
                                     'summary_text': 'Проверка у команды'}], ensure_ascii=False))
    output = tmp_path / 'report.pptx'
    create_graph().invoke({'workbook': str(path), 'template': os.environ[template_env],
                           'statuses_json': str(statuses), 'output': str(output)})
    with ZipFile(output) as deck:
        slide = xml(deck.read('ppt/slides/slide2.xml'))
        text = content(slide)
        assert all(s in text for s in ('Тренды:', 'ТОП тем', '70% сигналов месяца', '30% сигналов месяца',
                                      'Ожидается поставка', 'Проверка у команды', 'Все выпуски доступны'))
        assert 'Данные выпуска' not in text and 'импортозамещения' not in text
        badges = [s for s in slide.findall('.//p:spTree/p:sp', N) if content(s).strip() == 'высокое внимание']
        assert len(badges) == 2
        assert 'https://mapp.sberbank.ru/' in deck.read('ppt/slides/_rels/slide2.xml.rels').decode()
        assert '825CFF' in deck.read('ppt/slides/slide2.xml').decode()
