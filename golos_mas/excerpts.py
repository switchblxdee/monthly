"""Short, traceable excerpts for the presentation, using only source words."""
import re
from bisect import bisect_right


DEFAULT_EXCERPT_LENGTH = 180
EXCERPT_LENGTHS = (DEFAULT_EXCERPT_LENGTH, 120, 96, 72)
STOPWORDS = {'после', 'когда', 'который', 'которая', 'проблема', 'работа', 'пользователь',
             'коллеги', 'добрый', 'день', 'здравствуйте', 'подскажите', 'пожалуйста',
             'всем', 'привет', 'спасибо', 'заранее'}
WORD = re.compile(r'[a-zа-яё0-9_]+', re.IGNORECASE)
SENTENCE_END = re.compile(r'[.!?…][»"\)\]]*(?=\s+[А-ЯЁA-Z«"\(]|$)')


def presentation_excerpt(value, topic='', max_chars=DEFAULT_EXCERPT_LENGTH):
    """Choose a relevant source passage and mark removed text with an ellipsis."""
    text = ' '.join(str(value or '').split())
    if len(text) <= max_chars:
        return text

    keywords = {word[:6] for match in WORD.finditer(topic.lower().replace('ё', 'е'))
                if len(word := match[0]) >= 4 and word not in STOPWORDS}
    sentences = []
    start = 0
    for boundary in SENTENCE_END.finditer(text):
        sentences.append((start, boundary.end()))
        start = boundary.end()
        while start < len(text) and text[start].isspace():
            start += 1
    if start < len(text):
        sentences.append((start, len(text)))

    passages = []
    for left, right in sentences:
        words = list(re.finditer(r'\S+', text[left:right]))
        word_ends = [left + word.end() for word in words]
        # Include context before a matching word, including preceding negation.
        starts = {0}
        for i, word in enumerate(words):
            normalized = WORD.findall(word[0].lower().replace('ё', 'е'))
            if any(token[:6] in keywords for token in normalized):
                starts.add(max(0, i - 4))
        for i in sorted(starts):
            begin = left + words[i].start()
            budget = max_chars - int(begin > 0) - 1
            last_word = bisect_right(word_ends, begin + budget) - 1
            # A single long technical token still gets an explicit cut marker.
            end = word_ends[last_word] if last_word >= i else min(right, begin + budget)
            if last_word + 1 < len(words):
                next_word = words[last_word + 1]
                if len(next_word[0]) > budget and left + next_word.start() < begin + budget:
                    end = min(right, begin + budget)
            passage = text[begin:end]
            matches = {token[:6] for token in WORD.findall(passage.lower().replace('ё', 'е'))
                       if len(token) >= 4 and token not in STOPWORDS}
            score = len(matches & keywords)
            complete = begin == left and end == right
            passages.append(((score, min(len(matches), 6), complete, -begin), begin, end))

    _, begin, end = max(passages)
    return ('…' if begin else '') + text[begin:end] + ('…' if end < len(text) else '')
