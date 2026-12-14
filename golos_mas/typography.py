"""Conservative font-file metrics; native PowerPoint remains the final renderer."""
from contextlib import contextmanager
from contextvars import ContextVar
from io import BytesIO
import math
import re

from .font_embedding import FontEmbeddingError,index_fonts,match_font,_ttfont

_active=ContextVar('golos_font_catalog',default=None)


class FontCatalog:
    def __init__(self,paths=(), *, include_system=True, windows_standard=False):
        self.faces,self.unreadable=index_fonts(paths,include_system=include_system)
        self._metrics={}
        self.windows_standard=windows_standard
        self.metric_substitutions={}
        self.used_faces={}

    def find(self,family,bold=False,italic=False):
        if self.windows_standard and family.casefold().startswith('sb sans'):
            bold=bold or 'semibold' in family.casefold();family='Arial'
        face=match_font(self.faces,family,bold,italic)
        if face is None and self.windows_standard and family.casefold()=='arial':
            face=match_font(self.faces,'Liberation Sans',bold,italic)
            if face is not None:self.metric_substitutions['Arial']='Liberation Sans (metrics only; PPTX requests Arial)'
        if face is not None:self.used_faces[face.sha256]=face
        return face

    def metrics(self,face):
        if face.sha256 not in self._metrics:
            font=_ttfont(BytesIO(face.path.read_bytes()))
            try:
                bounds={}
                for name,glyph in font['glyf'].glyphs.items():
                    glyph=font['glyf'][name]
                    if hasattr(glyph,'yMin'):bounds[name]=(glyph.yMin,glyph.yMax)
                self._metrics[face.sha256]=(font.getBestCmap(),dict(font['hmtx'].metrics),font['head'].unitsPerEm,
                                          font['hhea'].ascent,font['hhea'].descent,bounds)
            finally:font.close()
        return self._metrics[face.sha256]

    def require_characters(self,face,characters):
        cmap,*_=self.metrics(face)
        missing=sorted(ord(c) for c in characters if not c.isspace() and c not in '\u200b\u200c\u200d\ufeff\ufe0e\ufe0f' and ord(c) not in cmap)
        if missing:raise FontEmbeddingError(f'{face.full_name}: отсутствуют символы '+', '.join(f'U+{c:04X}' for c in missing[:15])+'. Добавьте корректный шрифт; автоматическая подмена не допускается.')

    def width(self,text,size,family='SB Sans Display Light',bold=False,italic=False,spacing=0):
        face=self.find(family,bold,italic)
        if face is None:return None
        cmap,widths,em,*_=self.metrics(face)
        width=sum(widths.get(cmap.get(ord(c),'.notdef'),(em,0))[0] for c in text)
        # Unkerned advances and a small reserve avoid depending on OS kerning defaults.
        return width/em*size*1.025+max(0,len(text)-1)*spacing/100

    def ink_height(self,text,size,family,bold=False,italic=False):
        face=self.find(family,bold,italic)
        if face is None:return size
        cmap,_,em,_,_,bounds=self.metrics(face)
        boxes=[bounds[cmap[ord(c)]] for c in text if ord(c) in cmap and cmap[ord(c)] in bounds and not c.isspace()]
        if not boxes:return size*.7
        return (max(b[1] for b in boxes)-min(b[0] for b in boxes))/em*size+size*.04

    def lines(self,text,size,width,family='SB Sans Display Light',bold=False):
        if self.find(family,bold) is None:return None
        line=0;count=1
        for token in re.findall(r'\n|[^\S\n]+|[^\s]+',text):
            if token=='\n':count+=1;line=0;continue
            measured=self.width(token,size,family,bold)
            if token.isspace():
                if line:line+=measured
                continue
            if line and line+measured>width:count+=1;line=0
            if measured>width:
                # PowerPoint can wrap long identifiers at character boundaries.
                for char in token:
                    advance=self.width(char,size,family,bold)
                    if line and line+advance>width:count+=1;line=0
                    line+=advance
            else:line+=measured
        return count

    def validate(self,usage, *, custom_only=False, require_embedding=True):
        from .compatibility import COMMON_WINDOWS_FONTS
        missing=[]
        for item in usage:
            if custom_only and item['family'].casefold() in COMMON_WINDOWS_FONTS:continue
            face=self.find(item['family'],item['bold'],item['italic'])
            if face is None:missing.append(item['family']);continue
            if self.windows_standard and (face.bold!=item['bold'] or face.italic!=item['italic']):
                raise FontEmbeddingError('Для Arial нужны четыре настоящих начертания: Regular, Bold, Italic, Bold Italic. Установите полный набор Arial или Liberation Sans.')
            if (require_embedding and not face.editable_embedding) or face.variable or not face.true_type:
                raise FontEmbeddingError(f'{face.full_name}: требуется статический TTF с разрешением на редактируемое встраивание (fsType={face.fs_type}).')
            self.require_characters(face,item['characters'])
        if missing:
            hint='Установите Arial или пакет fonts-liberation (Liberation Sans) на Linux.' if self.windows_standard else 'Укажите --font-dir с файлами SB Sans.'
            raise FontEmbeddingError('Не найдены шрифты: '+', '.join(sorted(set(missing)))+'. '+hint+' Вызовы GigaChat не требуются для исправления этой ошибки.')


@contextmanager
def use_catalog(catalog):
    token=_active.set(catalog)
    try:yield
    finally:_active.reset(token)


def measured_lines(text,size,width,family='SB Sans Display Light',bold=False):
    catalog=_active.get()
    return catalog.lines(text,size,width*72,family,bold) if catalog is not None else None


def measured_width(text,size,family='SB Sans Display Light',bold=False):
    catalog=_active.get()
    return catalog.width(text,size,family,bold) if catalog is not None else None
