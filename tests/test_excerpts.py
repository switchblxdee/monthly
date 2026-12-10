from golos_mas.excerpts import presentation_excerpt


def test_excerpt_selects_problem_after_long_intro():
    problem = 'VS Code после обновления зависает при запуске.'
    original = 'Добрый день! ' + 'Вчера мы обсуждали рабочие вопросы. ' * 20 + problem + ' Спасибо за помощь.'
    excerpt = presentation_excerpt(original, 'Зависание VS Code')
    assert excerpt == '…' + problem + '…'
    assert excerpt.strip('…') in original


def test_excerpt_keeps_negation_and_technical_versions():
    problem = 'GigaCode 3.7.0 не запускается: ошибка RESOURCE_STATUS_ERROR.'
    original = 'Коллеги, здравствуйте! ' + problem + ' ' + 'Прикладываю дополнительные сведения. ' * 20
    excerpt = presentation_excerpt(original, 'GigaCode не запускается')
    assert excerpt == '…' + problem + '…'


def test_excerpt_limits_unpunctuated_messages_without_rewriting():
    original = ' '.join(f'слово{i}' for i in range(1000))
    for limit in (96, 120, 180):
        excerpt = presentation_excerpt(original, 'Тема', limit)
        assert len(excerpt) <= limit and excerpt.endswith('…')
        assert original.startswith(excerpt[:-1] + ' ')


def test_short_comment_is_kept_as_is():
    assert presentation_excerpt('Не могу войти в приложение.', 'Ошибка входа') == 'Не могу войти в приложение.'


def test_long_error_identifier_does_not_leave_only_product_name():
    original = 'GigaCode ' + 'ошибка_конфигурации_длинный_идентификатор_' * 500
    excerpt = presentation_excerpt(original, 'Сбой подключения GigaCode')
    assert 100 <= len(excerpt) <= 180 and excerpt.endswith('…')
    assert original.startswith(excerpt[:-1]) and 'ошибка_конфигурации' in excerpt


def test_model_sees_relevant_passage_and_full_selected_message_is_retained():
    import json
    from types import SimpleNamespace
    from golos_mas.agents import QuoteSelectionAgent

    problem = 'VS Code после обновления зависает при запуске.'
    original = 'Добрый день! ' + 'Обсуждали рабочие вопросы. ' * 100 + problem
    candidate = {'text': original, 'source': 'Чат', 'sheet': 'SW', 'row': 2}

    class Model:
        def invoke(self, messages):
            payload = json.loads(messages[-1].content)
            excerpt = payload['кандидаты'][0]['текст']
            assert problem in excerpt and len(excerpt) <= 800
            return SimpleNamespace(content='{"номера": [1]}')

    result = QuoteSelectionAgent(Model(), True)({
        'topics': [{'topic': 'Зависание VS Code', 'zone': 'высокое внимание', 'quote_candidates': [candidate]}],
        'warnings': [],
    })
    assert result['topics'][0]['quotes'] == [candidate]
    assert result['topics'][0]['quote_selection_stats']['model_calls'] == 1
