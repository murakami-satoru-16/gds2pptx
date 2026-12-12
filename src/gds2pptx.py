import sys, re
import numpy as np
import gdstk
import json

from pptx import Presentation
from pptx.shapes.freeform import FreeformBuilder
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_PATTERN, MSO_LINE, MSO_FILL

# ============================================================
# Utility
# ============================================================

def hex_to_rgb(hex_color: str) -> RGBColor:
    hex_color = hex_color.replace('#', '')
    r = int(hex_color[0:2], 16)
    g = int(hex_color[2:4], 16)
    b = int(hex_color[4:6], 16)
    return RGBColor(r, g, b)

def get_fill_type_enum(fill_type: str):
    fill_type_str = fill_type.upper()
    if fill_type_str == 'BACKGROUND':
        return MSO_FILL.BACKGROUND
    elif fill_type_str == 'PATTERNED':
        return MSO_FILL.PATTERNED
    elif fill_type_str == 'SOLID':
        return MSO_FILL.SOLID
    else:
        return MSO_FILL.SOLID

def get_line_style_enum(line_style: str):
    line_style = line_style.upper()
    if line_style == 'DASH':
        return MSO_LINE.DASH
    elif line_style == 'DASH_DOT':
        return MSO_LINE.DASH_DOT
    elif line_style == 'LONG_DASH':
        return MSO_LINE.LONG_DASH
    elif line_style == 'LONG_DASH_DOT':
        return MSO_LINE.LONG_DASH_DOT
    elif line_style == 'ROUND_DOT':
        return MSO_LINE.ROUND_DOT
    elif line_style == 'SQUARE_DOT':
        return MSO_LINE.SQUARE_DOT
    else:
        return MSO_LINE.SOLID

# ============================================================
# Layer Map
# ============================================================

class LayerMap:
    def __init__(self, d: dict) -> None:
        self.cds_layer = d['cds_layer']
        self.gds_number = d['gds_number']
        self.fill_color = d['fill_color']
        self.line_color = d['line_color']
        self.merge = d['merge']
        self.invert = d['invert']

# ============================================================
# Coordinate Transformer
# ============================================================

class CoordinateTransformer:
    def __init__(self, bbox: tuple, slide_width: float,
                slide_height: float, magnification: float) -> None:
        # boundary box
        bbx = Inches(bbox[1][0] - bbox[0][0])
        bby = Inches(bbox[1][1] - bbox[0][1])

        #
        ax = slide_width * magnification / float(bbx)
        ay = slide_height * magnification / float(bby)
        self.scale = min(ax, ay)

        # center of the slide
        self.cx = slide_width / Inches(1) * 0.5
        self.cy = slide_height / Inches(1) * 0.5

    def to_slide(self, x: float, y: float) -> tuple:
        return (x * self.scale + self.cx,
                y * -self.scale + self.cy)
    
# ============================================================
# GDS Processor
# ============================================================

class GdsProcessor:
    def __init__(self, gds_file: str, angle: int) -> None:
        self.cell = gdstk.read_gds(gds_file)
        self.top = gdstk.Library().new_cell('flat')
        self.inst = self.cell.top_level()[0]
        self.instname = self.inst.name
        self.angle = angle

    def flatten(self) -> None:
        #chip center
        bbox = self.inst.bounding_box()
        cx: float = (bbox[0][0] + bbox[1][0]) * 0.5
        cy: float = (bbox[0][1] + bbox[1][1]) * 0.5

        # Move chip center to origin and flatten cells.
        if self.angle == 0:
            self.top.add(gdstk.Reference(self.inst, (-cx, -cy)))
        elif self.angle == 90:
            self.top.add(gdstk.Reference(self.inst, (cx, -cy), rotation = np.pi * 0.5))
        elif self.angle == 180:
            self.top.add(gdstk.Reference(self.inst, (cx, cy), rotation = np.pi))
        elif self.angle == 270:
            self.top.add(gdstk.Reference(self.inst, (-cx, cy), rotation = np.pi * 0.5))

        self.top.flatten()

    def convert_paths_to_polygons(self) -> None:
        paths = [obj for obj in self.top.paths]
        polys = [obj.to_polygons()[0] for obj in paths]
        self.top.add(*polys)
        self.top.remove(*paths)

    def merge_layer(self, layer_map: LayerMap, bbox: tuple) -> None:
        if layer_map.merge == True or layer_map.invert == True:
            lst = [obj for obj in self.top.polygons if obj.layer == layer_map.gds_number]
            merged: list = []

            for obj in lst:
                merged = gdstk.boolean(merged, obj, 'or', layer=layer_map.gds_number)

            self.top.remove(*lst)

            if layer_map.invert == True:
                rect = gdstk.rectangle(tuple(bbox[0]), tuple(bbox[1]), layer_map.gds_number)
                merged = gdstk.boolean(rect, merged, 'not', layer=layer_map.gds_number)

            self.top.add(*merged)

# ============================================================
# PPTX Drawer
# ============================================================

class PptxDrawer:
    def __init__(self, template_file: str, slide_no: int, multi_slides:bool, cell_name: str) -> None:
        self.prs = Presentation(template_file)
        self.slide_layout = self.prs.slide_layouts[slide_no]
        self.multi_slides = multi_slides
        self.shapes = None
        if not multi_slides:
            self.slide = self.prs.slides.add_slide(self.slide_layout)
            self.slide.shapes.title.text = cell_name
            self.shapes = self.slide.shapes

    def draw_polygon(self, pts, fill_color: str, fill_type: str, line_color: str, line_type: str):
        fb = FreeformBuilder(self.shapes, Inches(pts[0][0]), Inches(pts[0][1]), 1, 1)

        for x, y in pts[1:]:
            fb._add_line_segment(Inches(x), Inches(y))
        fb._add_line_segment(Inches(pts[0][0]), Inches(pts[0][1]))

        shape = fb.convert_to_shape()
        self.apply_fill(shape, fill_type, fill_color)
        self.apply_line(shape, line_type, line_color)
        return shape

    def apply_fill(self, shape, fill_type:str, fore_color:str) -> None:
        fill = shape.fill

        if get_fill_type_enum(fill_type) == MSO_FILL.BACKGROUND:
            fill.background()

        elif get_fill_type_enum(fill_type) == MSO_FILL.PATTERNED:
            fill.patterned()
            fill.fore_color.rgb = hex_to_rgb(fore_color)
            fill.back_color.rgb = RGBColor(239, 169, 6)
            fill.pattern = MSO_PATTERN.PERCENT_50

        elif get_fill_type_enum(fill_type) == MSO_FILL.SOLID:
            fill.solid()
            fill.fore_color.rgb = hex_to_rgb(fore_color)
            fill.transparency = 0.25

    def apply_line(self, shape, line_type: str, line_color: str) -> None:
        line = shape.line
        line.color.rgb = hex_to_rgb(line_color)
        line.dash_style = get_line_style_enum(line_type)
        line.width = Pt(0.25)

    def add_new_slide(self, slide_title: str):
        self.slide = self.prs.slides.add_slide(self.slide_layout)
        self.slide.shapes.title.text = slide_title
        self.shapes = self.slide.shapes

# ============================================================
# GDS -> PPTX Converter
# ============================================================

class Gds2PptxConverter:
    def __init__(self, gds_file: str, pptx_file: str, layermap_file: str,
                template_file: str, slide_no: int,
                magnification: float, angle: int, 
                multi_slides: bool, reverse_layer: bool) -> None:

        self.gds_file = gds_file
        self.pptx_file = pptx_file
        self.magnification = magnification
        self.angle = angle
        self.multi_slides = multi_slides
        self.reverse_layer = reverse_layer
        self.layermap = self.load_layermap(layermap_file)
        self.processor = GdsProcessor(gds_file, self.angle)
        self.drawer = PptxDrawer(template_file, slide_no, multi_slides, self.processor.instname)

    def load_layermap(self, file: str) -> list:
        with open(file, 'r') as f:
            text = f.read()
            f.close()
            re_text = re.sub(r'/\*[\s\S]*?\*/|//.*', '', text)
            d = json.loads(re_text)

        return [LayerMap(d[k]) for k in d]

    def run(self) -> None:
        self.processor.flatten()
        self.processor.convert_paths_to_polygons()
        bbox = self.processor.top.bounding_box()
        trans = CoordinateTransformer(
            bbox,
            self.drawer.prs.slide_width,
            self.drawer.prs.slide_height,
            self.magnification
        )

        for lm in self.layermap:
            self.processor.merge_layer(lm, bbox)

        if self.reverse_layer:
            self.layermap = reversed(self.layermap)

        for lm in self.layermap:
            polys = [obj for obj in self.processor.top.polygons if obj.layer == lm.gds_number]

            if self.multi_slides:
                self.drawer.add_new_slide(lm.cds_layer)

            shapes = []
            frame = [tuple(bbox[0]), (bbox[1][0], bbox[0][1]),
                    tuple(bbox[1]), (bbox[0][0], bbox[1][1])]

            pts = [trans.to_slide(x, y) for x, y in frame]

            shapes.append(
                self.drawer.draw_polygon(pts, '#000000', 'BACKGROUND', '#000000','DASH')
            )

            for poly in polys:
                pts = [trans.to_slide(x, y) for x, y in poly.points]

                shapes.append(
                    self.drawer.draw_polygon(pts, lm.fill_color, 'SOLID', lm.line_color, 'SOLID')
                )

            if shapes:
                groupShapes = self.drawer.shapes.add_group_shape(shapes)
                groupShapes.name = lm.cds_layer

        self.drawer.prs.save(self.pptx_file)

def main() -> None:
    if len(sys.argv) < 6:
        print('Usage: python gds2pptx.py gds_file pptx_file layermap template slide_no'
            + 'magnification angle multi_slides reverse_layer')
        return

    gds_file = sys.argv[1]
    pptx_file = sys.argv[2]
    layermap_file = sys.argv[3]
    template_file = sys.argv[4]
    slide_no = int(sys.argv[5])
    magnification = float(sys.argv[6])
    angle = int(sys.argv[7])
    multi_slides = True if int(sys.argv[8]) == 1 else False
    reverse_layer = True if int(sys.argv[9]) == 1 else False

    conv = Gds2PptxConverter(gds_file, pptx_file, layermap_file,
            template_file, slide_no, magnification, angle, multi_slides, reverse_layer)
    conv.run()

def test():
    conv = Gds2PptxConverter('input.gds', 'out.pptx', 'layermap.json', 'template.pptx', 1, 0.5, 0, 1, 1)
    conv.run()

if __name__ == '__main__':
    #main()
    test()