"""Contents cards share one type size and grow to fit their own product lists."""
import re

from .detail_widgets import paragraph_lines
from .source_inventory import product_identity

SECTION_ORDER = ('SberUser', 'SberWorks', 'SberInfra', 'SberData', 'SberНадежность', 'ДОПС', 'Прочее')
SECTION_RANK = {product_identity(label): rank for rank, label in enumerate(SECTION_ORDER)}


def ordered_sections(groups):
    # Unknown owners retain their Excel order, after the named product sections.
    return dict(sorted(groups.items(), key=lambda pair: SECTION_RANK.get(product_identity(pair[0]), len(SECTION_RANK))))


FONT_POINTS = 11
CARD_WIDTH = 3.10
AREA_HEIGHT = 5.50
GAP = .12
COLUMNS = 4


def display_name(value):
    text=' '.join(str(value).split())
    # Abbreviations apply only to labels. Full product names remain join keys.
    if alias := re.search(r'\(\s*(?:инфраструктурный\s+)?(RLM|IDM)\s*\)$', text, re.I):
        return alias[1].upper()
    if len(text)<=250: return text
    prefix=text[:249]
    return (prefix.rpartition(' ')[0] or prefix)+'…'


def card_height(owner,products):
    width=CARD_WIDTH-.24
    lines=paragraph_lines('00 '+str(owner),FONT_POINTS,width)
    if products:
        lines+=1+sum(paragraph_lines('◉ '+display_name(product),FONT_POINTS,width) for product,_ in products)
    return .65+lines*FONT_POINTS*1.2/72


def split_cards(cards):
    result=[]
    for owner,products in cards:
        chunk=[]
        for product in products:
            if chunk and card_height(owner,chunk+[product])>AREA_HEIGHT:
                result.append((owner,chunk));chunk=[]
            chunk.append(product)
        result.append((owner,chunk))
    return result


def place_cards(cards):
    """Read down each column, then across. Keep the same order on subsequent pages."""
    heights = [card_height(*card) for card in cards]

    def pack(limit):
        result = []
        column, used = 0, 0.0
        for i, height in enumerate(heights):
            if height > limit + 1e-8:
                break
            if used + height > limit + 1e-8:
                column += 1
                used = 0.0
            if column == COLUMNS:
                break
            result.append((i, .35 + column * 3.22, .98 + used, height))
            used += height + GAP
        return result

    # Fit the largest ordered prefix, then balance those cards over the columns.
    best = pack(AREA_HEIGHT)
    if not best:
        return []
    low, high = max(item[3] for item in best), AREA_HEIGHT
    for _ in range(16):
        limit = (low + high) / 2
        trial = pack(limit)
        if len(trial) == len(best):
            high, best = limit, trial
        else:
            low = limit
    return best


def paginate_cards(cards):
    rest=split_cards(cards);pages=[]
    while rest:
        placed=place_cards(rest)
        if not placed: raise ValueError('Не удалось разместить плашку оглавления')
        indexes={i for i,*_ in placed}
        pages.append([card for i,card in enumerate(rest) if i in indexes])
        rest=[card for i,card in enumerate(rest) if i not in indexes]
    return pages
