"""Regression cases for monthly report notes. All workbook data here is synthetic."""
import json
import os
from types import SimpleNamespace
import xml.etree.ElementTree as ET
from zipfile import ZipFile

import pytest
from openpyxl import Workbook

from golos_mas.agents import EvidenceAgent, QuoteSelectionAgent, QuoteLimitAgent
from golos_mas.contents_layout import display_name, ordered_sections, place_cards, paginate_cards
from golos_mas.detail_widgets import detail_quote_excerpts
from golos_mas.excerpts import display_phrase
from golos_mas.graph import create_graph
from golos_mas.quality import QualityAgent
from golos_mas.template_render import N

BAD = [
    'Добрый день! Вам доступны к установке другие программы?',
    'Действия: Пользователь выбирает пункт в списке моделей.',
    'Править нужно файл в домашней директории.',
    'Режим редактирования здесь не поможет — он разрешает только правки.',
    'Чот не помогает',
    'Скорее всего переполнена папка с журналами.',
    'Возможно, заполнен диск.',
    'Поправили замедление, прошу подтвердить на вашей стороне.',
    'Опишите ситуацию: Добрый день!',
    'Мой логин ********',
    'Как можно сбросить сессию ?',
    'Подключение происходит через VPN.',
    'Инженер подключится к этому чату и свяжется с вами.',
    'Помогите пожалуйста решить проблему',
    'Поддержка: Ваш доступ ограничен. У вас не работает клиент?',
    'Оператор 2: У клиента не работает вход.',
    'Бот: Ошибка зарегистрирована.',
]
GOOD = 'После обновления при входе в приложение вижу ошибку 403 и не могу открыть ни один свой документ.'
SECOND = 'Загрузка зависает.'
THEME = 'Ошибка входа в приложение после обновления'
OWNERS = ['SberUser', 'SberWorks', 'SberInfra', 'SberData', 'SberНадежность', 'ДОПС', 'Прочее']
RLM = 'Автоматизация инфраструктурных изменений (RLM)'
IDM = 'Система учёта и управления ПУЗ и ТУЗ (инфраструктурный IDM)'


@pytest.mark.parametrize('bad', BAD)
def test_service_messages_are_not_quotes(bad):
    assert display_phrase(bad, THEME) is None


def test_keep_user_complaint_in_dialogue_and_ignore_support_answer():
    service = 'На сервере замечена ошибка входа после обновления приложения.'
    message = f'Оператор: {service} Пользователь 1: {GOOD} Поддержка: Подождите.'
    assert display_phrase(message, THEME)['text'] == GOOD
    assert display_phrase(service + ' ' + SECOND, THEME, support_text=service)['text'] == SECOND
    assert display_phrase('Пишут, что ошибка устранена, но я снова не могу войти.', THEME)


class Fake:
    def __init__(self, answer='{"номера":[1]}'):
        self.answer = answer
        self.payloads = []

    def invoke(self, messages):
        self.payloads.append(json.loads(messages[-1].content))
        return SimpleNamespace(content=self.answer)


def select(rows, model, cap=0):
    matches = [dict(sheet='SW', row=n, source=f'Канал {n}', text=text, likes=100-n, support=support)
               for n, (text, support) in enumerate(rows, 2)]
    state = {'topics':[dict(sheet='P', row=2, product='Демо', topic=THEME, zone='высокое внимание', matches=matches)]}
    state.update(EvidenceAgent()(state))
    if model:
        state.update(QuoteSelectionAgent(model, True, cap)(state))
    state.update(QuoteLimitAgent()(state))
    return state['topics'][0]


def test_pool_filters_before_limit_and_keeps_model_choice_during_layout():
    model = Fake()
    rows = [(BAD[0], ''), (SECOND, SECOND), (GOOD + ' ' + SECOND, ''), (GOOD, '')]
    topic = select(rows, model, 1)
    assert model.payloads == [{'продукт':'Демо','тема':THEME,
                               'кандидаты':[{'номер':1,'источник':'Канал 4','текст':GOOD}]}]
    assert topic['quote_selection_stats']['filtered_count'] == 3
    assert topic['quote_candidate_count'] == 4
    assert topic['selected_phrases'][0]['row'] == 4
    assert topic['presentation_quote_originals'][0]['text'] == GOOD + ' ' + SECOND
    assert detail_quote_excerpts(topic, 72)[0]['text'] == GOOD


def test_no_model_call_or_user_quote_for_only_rejected_content():
    model = Fake()
    topic = select([(text,'') for text in BAD] + [(GOOD,GOOD)], model)
    assert topic['quote_selection_stats']['model_calls'] == 0
    assert not model.payloads and not topic['presentation_quotes']


def test_model_abstention_does_not_restore_high_likes():
    topic = select([(GOOD, '')], Fake('{"номера":[]}'))
    assert topic['quote_selection'] == 'gigachat'
    assert topic['selected_phrases'] == topic['presentation_quotes'] == []


@pytest.mark.parametrize('model', [None, Fake('{"номера":[9]}'), Fake('{"текст":"придуманный текст"}')])
def test_local_and_invalid_reply_skip_support(model):
    topic = select([(BAD[0], ''), (SECOND, SECOND), (GOOD, '')], model)
    assert [q['text'] for q in topic['presentation_quotes']] == [GOOD]
    if model:
        assert topic['quote_selection'] == 'likes_fallback'


def test_order_on_multiple_contents_pages_and_partial_workbooks():
    groups = {k:[] for k in ['Другое 1','Прочее','Другое 2','SberНадёжность','SberUser','SberWorks']}
    assert list(ordered_sections(groups)) == ['SberUser','SberWorks','SberНадёжность','Прочее','Другое 1','Другое 2']
    cards = [(name, [(f'Продукт {n}',None) for n in range(i+8)]) for i,name in enumerate(OWNERS)]
    pages = paginate_cards(cards)
    assert len(pages)>1
    assert [owner for page in pages for owner,_ in page] == OWNERS
    for page in pages:
        entries=place_cards(page)
        assert [idx for idx,*_ in sorted(entries,key=lambda p:(p[1],p[2]))] == list(range(len(page)))
        assert all(y+h<=6.481 for _,x,y,h in entries)
    assert [display_name(p) for p in (IDM,RLM,'IDM для теста')] == ['IDM','RLM','IDM для теста']


def synthetic_report(directory, template):
    book = Workbook()
    priority = book.active
    priority.title = 'приоритет ноябрь'
    priority.append(['владелец','продукт','тема','MAU','кол-во сигналов','сигналы','длительность',
                     'влияние','общий балл','Комментарий','CSAT','дельта CSAT','ПроМнение','дельта ПроМнения'])
    data = book.create_sheet('прочее')
    data.append(['дата','источник','продукт','тема','Маскированный текст из источника',
                 'Ответы поддержки','лайки','сигнал'])
    products=['Демо Офис','Демо Студия',RLM,'Демо Данные','Демо Статус','Демо Портал','Демо Чат',IDM]
    for i, product in reversed(list(enumerate(products))):
        owner = OWNERS[i] if i < 7 else 'SberInfra'
        title = THEME if not i else f'Зависание при загрузке документов в сервисе «{product}»'
        high = i < 3
        priority.append([owner,product,title,30000,1919-i if high else 30,4 if high else 2,3,4 if high else 2,
                         11 if high else 7,'',4.46,-0.03,4.3,1])
        if high:
            problem = GOOD if not i else f'При выборе документа в сервисе «{product}» загрузка зависает.'
            for j,(text,support,count) in enumerate([(BAD[0],'',700),(SECOND,SECOND,690),
                                                   (problem+' '+SECOND,'',529-i)]):
                data.append(['04.11.2026',f'Демо {j+1}',product,title,text,support,count-1,count])
    path = directory/'demo.xlsx'
    book.save(path)
    model = Fake()
    result = create_graph(llm=model,use_model_quotes=True).invoke(
        dict(workbook=str(path), period='Ноябрь 2026', template=template, output=str(directory/'demo.pptx')))
    return result,model


@pytest.mark.parametrize('env', ['GOLOS_TEST_TEMPLATE','GOLOS_TEST_SUMMARY_TEMPLATE'])
def test_end_to_end_with_real_template(tmp_path, env):
    if not os.environ.get(env):
        pytest.skip('Specify a reference template')
    result,model = synthetic_report(tmp_path,os.environ[env])
    assert len(model.payloads) == 3 and all(len(p['кандидаты'])==1 for p in model.payloads)
    assert len(result['rendered_quotes']) == 3
    assert any(q['text']==GOOD and q['source_reference']['row']==10 for q in result['rendered_quotes'])
    with ZipFile(result['output']) as deck:
        def slide(n):
            return ET.fromstring(deck.read(f'ppt/slides/slide{n}.xml'))
        def strings(n):
            return [t.text for t in slide(n).findall('.//a:t',N) if t.text]
        rows = slide(2).findall('.//a:tbl/a:tr',N)[1:]
        assert len(rows)==3
        for row in rows:
            para = row.findall('a:tc',N)[1].find('a:txBody/a:p',N)
            parts = [n for n in para if n.tag.split('}')[-1] in ('r','br')]
            assert parts[0].find('a:t',N).text.endswith('/12,')
            assert parts[1].tag.endswith('}br')
            assert 'сигнал' in parts[2].find('a:t',N).text
        toc = strings(3)
        headings=[f'{i:02} {label}' for i,label in enumerate(OWNERS+['Мониторинг обещаний'],1)]
        assert [text for text in toc if text in headings] == headings
        assert 'RLM' in toc and 'IDM' in toc and RLM not in toc and IDM not in toc
        body = ' '.join(text for i in range(5,result['slide_count']+1) for text in strings(i))
        assert RLM in body and IDM in body and '«'+GOOD+'»' in body
        assert BAD[0] not in body and '«'+SECOND+'»' not in body
    first = result['rendered_quotes'][0]
    wrong = {**first, 'source_reference':{**first['source_reference'],'row':9999}}
    with pytest.raises(ValueError,match='выбора GigaChat'):
        QualityAgent()({**result,'staging_target':None,'rendered_quotes':[wrong]})


def test_long_but_displayable_symptom_survives_short_context():
    symptom = ('Когда открываю сервис из новой рабочей среды, после нескольких попыток входа '
               'с авторизацией через корпоративную сеть я снова получаю ошибку 403 '
               'и не могу загрузить договор для отправки на согласование.')
    assert 180 < len(symptom) <= 240
    assert display_phrase('У меня новая среда. ' + symptom, THEME)['text'] == symptom
    assert display_phrase('Опишите ситуацию: ' + GOOD, THEME)['text'] == GOOD


def test_repeated_candidate_can_supply_a_second_distinct_symptom():
    model = Fake('{"номера":[1,2]}')
    topic = select([(GOOD,''),(GOOD+' '+SECOND,''),(GOOD+' '+SECOND,'')],model)
    assert [item['текст'] for item in model.payloads[0]['кандидаты']] == [GOOD,SECOND]
    assert [item['text'] for item in topic['presentation_quotes']] == [GOOD,SECOND]


def test_removed_platform_options_are_absent_from_help():
    import subprocess
    import sys
    result = subprocess.run([sys.executable,'-m','golos_mas.cli','--help'], capture_output=True, text=True, check=True)
    assert '--font-dir' in result.stdout
    for option in ('--target-platform','--windows-ready','--keep-sb-sans'):
        assert option not in result.stdout
