"""Native PowerPoint writer for the SMU layout model. No external editor."""
from lxml import etree as ET
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt


def node(parent, tag, **attrs):
    return ET.SubElement(parent, qn(tag), **attrs)


def fill(obj, color):
    obj.fill.solid()
    obj.fill.fore_color.rgb = RGBColor.from_string(color.lstrip('#'))


def text(obj, spec, cell=False):
    frame = obj.text_frame
    frame.word_wrap = True
    if not cell:
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.margin_left = frame.margin_right = Pt(0)
        frame.margin_top = frame.margin_bottom = Pt(0)
    horizontal, vertical = spec['align']
    obj_or_frame = obj if cell else frame
    obj_or_frame.vertical_anchor = MSO_ANCHOR.TOP if vertical == 'top' else MSO_ANCHOR.MIDDLE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
                           'right': PP_ALIGN.RIGHT}[horizontal]
    paragraph.line_spacing = float(spec['lineHeight'])
    paragraph.space_before = paragraph.space_after = Pt(0)
    run = paragraph.add_run()
    run.text = spec['text']
    run.font.name = spec['fontFamily']['latin']
    run.font.size = Pt(spec['fontSize'])
    run.font.bold = spec['bold']
    run.font.color.rgb = RGBColor.from_string(spec['color'][1:])
    node(run._r.get_or_add_rPr(), 'a:ea', typeface=spec['fontFamily']['ea'])


def validate_transition_order(xml, kind):
    slide = ET.fromstring(xml)
    children = [ET.QName(x).localname for x in slide]
    pos = 2 if 'clrMapOvr' in children else 1
    if (children.count('transition') != 1 or children[pos] != 'transition'
            or len(slide[pos]) != 1 or slide[pos][0].tag != qn('p:' + kind)):
        raise ValueError('页面切换类型或位置不正确')


def export(plan, dest):
    deck = Presentation()
    deck.core_properties.last_modified_by = "open-kimi-ppt-smu"
    deck.core_properties.title = "SMU Presentation"
    deck.slide_width, deck.slide_height = Pt(960), Pt(540)
    for page, media, _ in plan:
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        _, rid = slide.part.get_or_add_image_part(str(media[page['background']['src']]))
        background = ET.Element(qn('p:bg'))
        slide._element.cSld.insert(0, background)
        image = node(node(background, 'p:bgPr'), 'a:blipFill')
        node(image, 'a:blip').set(qn('r:embed'), rid)
        node(node(image, 'a:stretch'), 'a:fillRect')
        node(node(slide._element, 'p:transition'), 'p:fade')
        for el in page['elements']:
            box = [Pt(x) for x in el['bounds']]
            kind = el['elementType']
            if kind == 'text':
                obj = slide.shapes.add_textbox(*box)
                text(obj, el['content'])
            elif kind == 'shape':
                obj = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *box)
                fill(obj, el['fill']['color'])
                obj.line.fill.background()
            elif kind == 'image':
                obj = slide.shapes.add_picture(str(media[el['src']]), *box)
                for side, amount in el.get('crop', {}).items():
                    setattr(obj, 'crop_' + side, amount)
            elif kind == 'table':
                rows, cols = el['rows'], el['columnWidths']
                obj = slide.shapes.add_table(len(rows), len(cols), *box)
                table = obj.table
                table.first_row = table.horz_banding = False
                for j, ratio in enumerate(cols):
                    table.columns[j].width = round(box[2]*ratio)
                for i, row in enumerate(rows):
                    table.rows[i].height = round(box[3]*el['rowHeights'][i])
                    for j, spec in enumerate(row):
                        cell = table.cell(i, j)
                        fill(cell, spec['fill']['color'])
                        text(cell, spec, True)
            else:
                raise ValueError(kind)
            obj.name = el['elementId']
    deck.save(str(dest))

