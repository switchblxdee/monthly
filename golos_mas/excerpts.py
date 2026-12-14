"""Select complete source phrases from one participant, without clipping words."""
import re

DEFAULT_EXCERPT_LENGTH = 180
MAX_PHRASE_LENGTH = 240
EXCERPT_LENGTHS = (DEFAULT_EXCERPT_LENGTH, 120, 96, 72)
STOPWORDS = {'после', 'когда', 'который', 'которая', 'проблема', 'работа', 'пользователь',
             'коллеги', 'добрый', 'день', 'здравствуйте', 'подскажите', 'пожалуйста',
             'всем', 'привет', 'спасибо', 'заранее'}
WORD = re.compile(r'[a-zа-яё0-9_]+', re.IGNORECASE)
SENTENCE_END = re.compile(r'[.!?…]+[»"\)\]]*(?=\s|$)')
ABBREVIATION = re.compile(r'(?i)\b(?:т\.[дпекн]|e\.g|i\.e|др|рис|стр|им|г)\.$')
PARTICIPANT = re.compile(
    r'(?i)(?<!\w)(?P<role>(?:тех(?:ническая\s*)?поддержка|поддержка|оператор|бот|агент поддержки|support|специалист поддержки|пользователь|клиент)(?:\s+№?\d+)?)\s*:\s*|'
    r'\bпользователь\s*\d+\b\s*[:,-]?\s*|'
    r'(?<!\w)(?:\d+\s*[-–]\s*)?\d{1,2}:\d{2}(?::\d{2})?\s*[-–:]\s*(?:\d{7,}\s*[-–:]\s*)+|'
    r'(?<![\w/])\d{7,}\s*:\s*')
ATTACHMENT = re.compile(r'(?i)(?<![\w/])(?:[\w()-]+\.(?:png|jpe?g|gif|webp|bmp|heic|tiff?))(?![\w/])')
PROBLEM = re.compile(r'(?i)\b(?:не\s+\w+|ошиб\w*|сбо\w*|недоступ\w*|завис\w*|невозмож\w*|'
                     r'долго|медлен\w*|пропал\w*|пада\w*|отвали\w*|блокир\w*|перестал\w*|тормоз\w*|нет доступа|не уда[её]тся|'
                     r'error|fail\w*|unable|cannot|unavailable|timeout|403|404|500)\b')
RESOLVED = re.compile(r'(?i)работы? заверш|ошибка устранена|проблема решена|инцидент закрыт|успешно работает')
GREETING = re.compile(r'(?i)^(?:коллеги[,! ]*)?(?:добрый день|доброе утро|добрый вечер|здравствуйте|всем привет|привет|спасибо)[!. ]*$')


def phrase_key(value):
    return ' '.join(str(value).casefold().replace('ё', 'е').split()).strip(' «»".!?…')


def clean_customer_text(value):
    text = str(value or '').strip()
    text = re.split(r'(?is)\[АНАЛИЗ ИЗОБРАЖЕНИЯ', text, maxsplit=1)[0]
    text = re.sub(r'^\s*(?:\d+\s*[-–]\s*)?\d{1,2}:\d{2}(?::\d{2})?\s*[-–:]\s*(?:\d{7,}\s*[-–:]\s*)*', '', text)
    text = re.sub(r'^\s*№\s*\d+\s*/\s*\d+\s*[,;:–-]?\s*', '', text)
    text = re.sub(r'(?i)^\s*пользователь\s*\d+\b\s*[:,-]?\s*', '', text)
    # Treat a ticket form prompt as metadata. Its answer may be a genuine complaint.
    text = re.sub(r'(?i)^\s*опишите\s+(?:нам\s+)?(?:ситуацию|проблему)\s*:\s*', '', text)
    text = ATTACHMENT.sub('', text)
    text = re.sub(r'(?i)\s*\bред\.\s*(?:\d{1,2}:\d{2}(?::\d{2})?)?\s*$', '', text)
    text = re.sub(r'\s+', ' ', text).strip(' \t\r\n-–:;,')
    return '' if re.fullmatch(r'[\s\d:–-]*', text) else text


def customer_messages(value):
    """Keep the source row intact elsewhere; delimit its exported participants here."""
    raw = str(value or '')
    parts = []
    start = 0
    participant = None
    support = False
    for boundary in PARTICIPANT.finditer(raw):
        value = clean_customer_text(raw[start:boundary.start()])
        if value and not support:
            parts.append({'text': value, 'participant': participant})
        participant = boundary[0].strip(' :-–,')
        role = boundary.group('role')
        support = bool(role and not role.casefold().startswith(('пользователь', 'клиент')))
        start = boundary.end()
    tail = clean_customer_text(raw[start:])
    if tail and not support:
        parts.append({'text': tail, 'participant': participant})
    return parts


def phrase_spans(text):
    start = 0
    sentences = []
    for boundary in SENTENCE_END.finditer(text):
        if ABBREVIATION.search(text[start:boundary.end()]): continue
        sentences.append((start, boundary.end(), 'sentence'))
        start = boundary.end()
        while start < len(text) and text[start].isspace():
            start += 1
    if start < len(text):
        sentences.append((start, len(text), 'message'))
    for left, right, kind in sentences:
        yield left, right, kind
        if ';' in text[left:right]:
            clause = left
            for boundary in re.finditer(r';\s*', text[left:right]):
                yield clause, left + boundary.start(), 'clause'
                clause = left + boundary.end()
            yield clause, right, 'clause'


# Do not rely on the model to identify the most common replies from support.
# These exclusions apply before ranking, including on the local fallback path.
SUPPORT_REPLY = re.compile(
    r'(?i)\b(?:подтвердите|(?:прошу|просим)\s+(?:вас\s+)?подтвердить|уточните|'
    r'предоставьте|направьте|пришлите|приложите|проверьте|попробуйте|перезапустите|'
    r'сообщите|опишите\s+(?:нам\s+)?(?:ситуацию|проблему)|ожидайте|'
    r'(?:вам|у вас)\s+(?:доступн\w*|получается|сохраняется|воспроизводится)|'
    r'(?:инженер|оператор|специалист)\s+(?:скоро\s+)?(?:подключится|свяжется|ответит)|'
    r'(?:ваш[ае]?\s+)?(?:обращение|заявка)\s+(?:принят\w*|зарегистрирован\w*|передан\w*)|'
    r'по проблеме заведен\w*|(?:править|менять|установить|перезапустить)\s+нужно|вам\s+(?:нужно|необходимо|следует)|'
    r'рекоменду(?:ю|ем)|(?:тут|здесь)\s+не поможет\s*[-—–,]|(?:исправили|поправили)\s+(?:ошибку|замедление))')
NARRATION = re.compile(
    r'(?i)^(?:(?:шаги(?: воспроизведения)?|действия|описание действий|ожидаемый результат|'
    r'фактический результат|анализ изображения)\s*:|(?:пользователь|клиент|сотрудник)\s+'
    r'(?:выбирает|нажимает|открывает|запускает|переходит|пытается|сообщает|вводит|обращается)\b)')
HYPOTHESIS = re.compile(
    r'(?i)^(?:скорее всего|вероятно|предполагаю|по всей видимости|видимо|может быть|'
    r'возможно(?=,)|похоже,? что причина|предположительно)\b')
LOW_INFORMATION = re.compile(
    r'(?i)^(?:коллеги\s+)?(?:добрый день|доброе утро|всем привет|спасибо(?: за (?:информацию|помощь|ответ))?|'
    r'благодарю|аналогично|та же (?:ошибка|проблема)|у меня (?:так же|то же самое|тоже)|'
    r'(?:(?:чот|что то|чето|все еще|ничего|тоже|мне)\s+)?не (?:помогает|помогло|работает)|'
    r'(?:помогите|прошу|помогите мне|подскажите)(?: пожалуйста)?(?: помочь)?'
    r'(?: решить(?: данную| эту)? проблему| разобраться| с решением проблемы| что делать)?|'
    r'как (?:можно )?(?:сбросить|настроить|поменять|открыть|получить) \w+(?: \w+)?|'
    r'(?:вот )?(?:скриншот|скрин|логи|ссылка|файл)|'
    r'(?:(?:всем|коллеги) )?(?:доброго дня|добрый день|привет|доброе утро)(?: коллеги| всем)?|'
    r'(?:(?:мой|ваш) )?(?:логин|табельный номер|телефон|идентификатор)(?: \S+)?|'
    r'подписаться закрепленное сообщение|добрый вечер|здравствуйте|ок|понял)$')


CONTEXT_ONLY = re.compile(
    r'(?:подключение|доступ|вход)(?: происходит| осуществляется)? через \w+(?: \w+)?|'
    r'(?:я )?(?:подключаюсь|захожу) через \w+')


def rejection_reason(phrase, support_text=''):
    """Only deterministic exclusions. Model still judges topic and author context."""
    key = phrase_key(phrase)
    simple = ' '.join(WORD.findall(key))
    if not simple or GREETING.fullmatch(phrase) or LOW_INFORMATION.fullmatch(simple):
        return 'no_detail'
    if CONTEXT_ONLY.fullmatch(simple) and not PROBLEM.search(simple):
        return 'no_detail'
    if support_text and key and key in phrase_key(support_text):
        return 'support_column'
    if SUPPORT_REPLY.search(phrase) or (RESOLVED.search(phrase) and not re.search(r'(?i)\b(?:но|однако|снова|опять)\b', phrase)):
        return 'support_or_resolution'
    if NARRATION.search(phrase):
        return 'third_person'
    if HYPOTHESIS.search(phrase):
        return 'hypothesis'
    return None


def presentation_phrase(value, topic='', max_chars=DEFAULT_EXCERPT_LENGTH, excluded=(), *, support_text=''):
    keywords = {word[:6] for match in WORD.finditer(topic.lower().replace('ё', 'е'))
                if len(word := match[0]) >= 4 and word not in STOPWORDS}
    excluded = set(excluded)
    candidates = []
    for message_index, message in enumerate(customer_messages(value)):
        text = message['text']
        if NARRATION.search(text):
            continue
        for left, right, kind in phrase_spans(text):
            while left < right and text[left].isspace():
                left += 1
            while right > left and text[right-1].isspace():
                right -= 1
            phrase = text[left:right]
            if not phrase or len(phrase) > max_chars or phrase_key(phrase) in excluded or rejection_reason(phrase, support_text):
                continue
            words = {word[:6] for word in WORD.findall(phrase.casefold().replace('ё', 'е'))
                     if len(word) >= 4 and word not in STOPWORDS}
            score = (bool(PROBLEM.search(phrase)),
                     len(words & keywords), min(len(words), 8), -len(phrase), -message_index, -left)
            candidates.append((score, {
                'text': phrase, 'source_message_index': message_index,
                'source_participant': message['participant'], 'source_message_text': text,
                'source_phrase_span': [left, right], 'phrase_kind': kind,
            }))
    return max(candidates, key=lambda item: item[0])[1] if candidates else None


def presentation_excerpt(value, topic='', max_chars=DEFAULT_EXCERPT_LENGTH):
    phrase = presentation_phrase(value, topic, max_chars)
    return phrase['text'] if phrase else ''


def display_phrase(value, topic='', excluded=(), *, support_text=''):
    short = presentation_phrase(value, topic, DEFAULT_EXCERPT_LENGTH, excluded, support_text=support_text)
    if short and PROBLEM.search(short['text']):
        return short
    # A shorter bit of context must not displace the actual symptom in the same row.
    extended = presentation_phrase(value, topic, MAX_PHRASE_LENGTH, excluded, support_text=support_text)
    if extended and PROBLEM.search(extended['text']):
        return extended
    return short or extended
