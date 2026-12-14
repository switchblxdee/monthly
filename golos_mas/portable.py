"""Package validation with optional measurement and embedding of supplied fonts."""
from pathlib import Path
import os
import tempfile
from zipfile import ZipFile,ZIP_DEFLATED
import xml.etree.ElementTree as ET

from .compatibility import A,required_fonts,inspect_package
from .font_embedding import FontEmbeddingError,embed_package_fonts

# These are stray template UI/default faces, not a replacement for SB Sans.
LEGACY_FONTS={'tw cen mt':'SB Sans Display Light','calibri':'SB Sans Display'}


class CompatibilityError(ValueError):
    def __init__(self,message,report):
        super().__init__(message)
        self.report=report


def normalize_brand_fonts(parts):
    from .template_render import serial
    changed=0
    for part in list(parts):
        if not part.endswith('.xml') or not part.startswith(('ppt/slides/','ppt/slideLayouts/','ppt/slideMasters/','ppt/theme/')):continue
        root=ET.fromstring(parts[part]);count=0
        for node in root.iter():
            if node.tag in (f'{{{A}}}latin',f'{{{A}}}cs') and node.get('typeface','').casefold() in LEGACY_FONTS:
                node.set('typeface',LEGACY_FONTS[node.get('typeface').casefold()]);count+=1
        if count:parts[part]=serial(root);changed+=count
    return changed


class FontPreflight:
    def __call__(self, state):
        if not state.get('font_dirs') or state.get('font_catalog') is not None:
            return {}
        from .typography import FontCatalog
        if not state.get('template'):
            raise FontEmbeddingError('--font-dir требует --template с фирменным оформлением SB Sans.')
        if state.get('template'):
            if not Path(state['template']).is_file():raise FontEmbeddingError('Не найден файл шаблона: '+str(state['template']))
            with ZipFile(state['template']) as archive:
                if not all(f'ppt/slides/slide{i}.xml' in archive.namelist() for i in (1,2,3,4,5,6,12,47)):
                    raise FontEmbeddingError('Шаблон не содержит ожидаемых слайдов образца «Голос IT».')
        catalog = FontCatalog(state['font_dirs'])
        with ZipFile(state['template']) as archive:parts={n:archive.read(n) for n in archive.namelist()}
        normalize_brand_fonts(parts)
        # Check recurring output families before any optional GigaChat calls.
        # Fonts belonging only to unused template examples are checked later if
        # they actually appear in the generated report.
        core={'SB Sans Display','SB Sans Display Light','SB Sans Display Semibold','SB Sans Text'}
        usage=[{**entry,'characters':set()} for entry in required_fonts(parts) if entry['family'] in core]
        present={item['family'] for item in usage}
        usage.extend(dict(family=family,bold=False,italic=False,characters=set()) for family in core-present)
        catalog.validate(usage,custom_only=True)
        return {'font_catalog': catalog}


class CompatibilityAgent:
    def __call__(self,state):
        path = Path(state['output'])
        catalog = state.get('font_catalog')
        details = {'font_policy': 'template'}
        try:
            if catalog is not None:
                from .text_styles import explicit_text_styles
                from .text_bounds import freeze_and_check
                with ZipFile(path) as archive:parts={n:archive.read(n) for n in archive.namelist()}
                details['font_policy'] = 'embedded-sb-sans'
                details['font_declarations_normalized'] = normalize_brand_fonts(parts)
                details.update(explicit_text_styles(parts))
                # The bounds model wraps long technical identifiers at character
                # boundaries. Make that same behavior explicit in PowerPoint.
                from .compatibility import N,slide_parts
                from .template_render import serial
                for part in slide_parts(parts):
                    root=ET.fromstring(parts[part])
                    for props in root.findall('.//a:pPr',N):props.set('latinLnBrk','1')
                    parts[part]=serial(root)
                catalog.validate(required_fonts(parts),custom_only=True)
                details['text_bounds']=freeze_and_check(parts,catalog)
                bounds=details['text_bounds']
                if bounds['overflows']:
                    first=bounds['overflows'][0]
                    raise CompatibilityError(f'Проверка вёрстки остановила публикацию: слайд {first["slide"]}, блок {first["block"]}.',details)
                if bounds['unsupported_blocks']:
                    raise CompatibilityError('Не все текстовые блоки удалось измерить.',details)
                from .compatibility import COMMON_WINDOWS_FONTS
                if any(u['family'].casefold() not in COMMON_WINDOWS_FONTS for u in required_fonts(parts)):
                    details['font_embedding']=embed_package_fonts(parts,catalog=catalog)
                else:details['font_embedding']={'embedded_faces':[],'reason':'no custom font payload required'}
                details['font_metrics_substitutions']=dict(catalog.metric_substitutions)
                details['font_metrics_files']=[{'family':face.family,'subfamily':face.subfamily,'file':face.path.name,'sha256':face.sha256}
                                               for face in sorted(catalog.used_faces.values(),key=lambda f:(f.family,f.subfamily))]
                with tempfile.NamedTemporaryFile(prefix='.golos-fonts-',suffix='.pptx',dir=path.parent,delete=False) as handle:temporary=Path(handle.name)
                try:
                    with ZipFile(temporary,'w',ZIP_DEFLATED) as archive:
                        for name,data in parts.items():archive.writestr(name,data)
                    os.replace(temporary,path)
                finally:temporary.unlink(missing_ok=True)
            report=inspect_package(path)
            import sys
            from . import __version__
            report.update(generator_version=__version__, build_platform=sys.platform, **details)
            if report['structural_errors']:
                raise CompatibilityError('Ошибки структуры PPTX.', report)
            if catalog is not None and (report['missing_font_styles'] or report['svg_without_raster_fallback'] or report['text_auto_fit'].get('spAutoFit')):
                raise CompatibilityError('Проверка вёрстки или встраивания шрифтов не пройдена.', report)
            warnings = list(state.get('warnings', []))
            if catalog is None and report['missing_custom_fonts']:
                warnings.append('Шрифты не встроены: ' + ', '.join(report['missing_custom_fonts']) + '. Для одинакового отображения установите шрифты шаблона.')
            return {'compatibility':report,'warnings':warnings}
        except BaseException:
            if state.get('staging_target'):path.unlink(missing_ok=True)
            raise
