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
    r'(?i)\bпользователь\s*\d+\b\s*[:,-]?\s*|'
    r'(?<!\w)(?:\d+\s*[-–]\s*)?\d{1,2}:\d{2}(?::\d{2})?\s*[-–:]\s*(?:\d{7,}\s*[-–:]\s*)+|'
    r'(?<![\w/])\d{7,}\s*:\s*')
ATTACHMENT = re.compile(r'(?i)(?<![\w/])(?:[\w()-]+\.(?:png|jpe?g|gif|webp|bmp|heic|tiff?))(?![\w/])')
PROBLEM = re.compile(r'(?i)\b(?:не\s+\w+|ошиб\w*|сбо\w*|недоступ\w*|завис\w*|невозмож\w*|'
                     r'долго|медлен\w*|пропал\w*|пада\w*|отвали\w*|блокир\w*|'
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
    for boundary in PARTICIPANT.finditer(raw):
        value = clean_customer_text(raw[start:boundary.start()])
        if value:
            parts.append({'text': value, 'participant': participant})
        participant = boundary[0].strip(' :-–,')
        start = boundary.end()
    tail = clean_customer_text(raw[start:])
    if tail:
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


def presentation_phrase(value, topic='', max_chars=DEFAULT_EXCERPT_LENGTH, excluded=()):
    keywords = {word[:6] for match in WORD.finditer(topic.lower().replace('ё', 'е'))
                if len(word := match[0]) >= 4 and word not in STOPWORDS}
    excluded = set(excluded)
    candidates = []
    for message_index, message in enumerate(customer_messages(value)):
        text = message['text']
        for left, right, kind in phrase_spans(text):
            while left < right and text[left].isspace():
                left += 1
            while right > left and text[right-1].isspace():
                right -= 1
            phrase = text[left:right]
            if not phrase or len(phrase) > max_chars or phrase_key(phrase) in excluded or GREETING.fullmatch(phrase):
                continue
            words = {word[:6] for word in WORD.findall(phrase.casefold().replace('ё', 'е'))
                     if len(word) >= 4 and word not in STOPWORDS}
            score = (not bool(RESOLVED.search(phrase)), bool(PROBLEM.search(phrase)),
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


def display_phrase(value, topic='', excluded=()):
    return (presentation_phrase(value,topic,DEFAULT_EXCERPT_LENGTH,excluded)
            or presentation_phrase(value,topic,MAX_PHRASE_LENGTH,excluded))
