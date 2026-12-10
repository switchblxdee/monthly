"""Contents cards share one type size and grow to fit their own product lists."""
from .detail_widgets import paragraph_lines

FONT_POINTS = 11
CARD_WIDTH = 3.10
AREA_HEIGHT = 5.50
GAP = .12
COLUMNS = 4


def display_name(value):
    text=' '.join(str(value).split())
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
    used=[0.0]*COLUMNS
    placements=[]
    for i in sorted(range(len(cards)),key=lambda i:-card_height(*cards[i])):
        height=card_height(*cards[i])
        column=next((column for column in range(COLUMNS) if used[column]+height<=AREA_HEIGHT+1e-8),None)
        if column is None: continue
        placements.append((i,.35+column*3.22,.98+used[column],height))
        used[column]+=height+GAP
    # Packing large cards first must not put group 07 before group 01.
    columns={}
    for item in placements:
        columns.setdefault(item[1],[]).append(item)
    ordered=sorted(columns.values(),key=lambda column:min(item[0] for item in column))
    placements=[]
    for column,items in enumerate(ordered):
        y=.98
        for i,_,_,height in sorted(items):
            placements.append((i,.35+column*3.22,y,height));y+=height+GAP
    return sorted(placements)


def paginate_cards(cards):
    rest=split_cards(cards);pages=[]
    while rest:
        placed=place_cards(rest)
        if not placed: raise ValueError('Не удалось разместить плашку оглавления')
        indexes={i for i,*_ in placed}
        pages.append([card for i,card in enumerate(rest) if i in indexes])
        rest=[card for i,card in enumerate(rest) if i not in indexes]
    return pages
