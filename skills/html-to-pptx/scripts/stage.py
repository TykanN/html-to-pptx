"""Assemble a native presentation with python-pptx before DrawingML finishing."""
from datetime import datetime, timezone

from pptx import Presentation
from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE as Chart
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as Rel

from office import cx, emu, tag
from runtime import child, write_json

CHARTS = {
    "bar": Chart.BAR_CLUSTERED, "col": Chart.COLUMN_CLUSTERED,
    "barstack": Chart.BAR_STACKED, "colstack": Chart.COLUMN_STACKED,
    "barstack100": Chart.BAR_STACKED_100, "colstack100": Chart.COLUMN_STACKED_100,
    "line": Chart.LINE, "scatter": Chart.XY_SCATTER, "bubble": Chart.BUBBLE,
    "pie": Chart.PIE, "doughnut": Chart.DOUGHNUT,
}


def chart_data(spec):
    kind = spec["type"]
    if kind in ("scatter", "bubble"):
        data = BubbleChartData() if kind == "bubble" else XyChartData()
        for series in spec["series"]:
            target = data.add_series(series["name"])
            for i, value in enumerate(series["vals"]):
                x = series["xvals"][i]
                if kind == "bubble":
                    target.add_data_point(x, value, series["sizes"][i])
                else:
                    target.add_data_point(x, value)
        return data
    data = CategoryChartData()
    data.categories = spec["cats"]
    for series in spec["series"]:
        data.add_series(series["name"], series["vals"])
    return data


def map_slides(deck, mapping):
    # Add slides before dropping any relationship so part names and slide IDs stay unique.
    slides = deck.slides
    original = list(slides)
    blank = next((layout for layout in deck.slide_layouts
                  if layout.name.casefold() == "blank"), None)
    if blank is None:
        blank = min(deck.slide_layouts, key=lambda layout: len(layout.placeholders))
    ordered = [original[n - 1] if n else slides.add_slide(blank) for n in mapping]
    if not original:
        return ordered

    # python-pptx has no public slide reorder API. Move the original ID elements,
    # keeping retained slides attached to their own layout and speaker notes.
    ids = slides._sldIdLst
    by_id = {entry.id: entry for entry in ids}
    keep = [by_id[slide.slide_id] for slide in ordered]
    for entry in list(ids):
        ids.remove(entry)
        if entry not in keep:
            deck.part.drop_rel(entry.rId)
    ids.extend(keep)
    deck.part.rename_slide_parts(entry.rId for entry in keep)
    return ordered


def clear_body(slide):
    # Old shapes, animations and background may refer to obsolete media or charts.
    tree = slide.shapes._spTree
    for element in list(tree):
        if element.tag not in (tag("p:nvGrpSpPr"), tag("p:grpSpPr")):
            tree.remove(element)
    for element in list(slide.element):
        if element.tag in (tag("p:timing"), tag("p:transition")):
            slide.element.remove(element)
    slide.element.attrib.pop("show", None)
    background = slide.element.cSld.find(tag("p:bg"))
    if background is not None:
        slide.element.cSld.remove(background)
    referenced = {v for node in slide.element.iter() for k, v in node.attrib.items()
                  if k in (tag("r:embed"), tag("r:link"), tag("r:id"))}
    for rid, rel in list(slide.part.rels.items()):
        if rel.reltype not in (Rel.SLIDE_LAYOUT, Rel.NOTES_SLIDE, Rel.COMMENTS) and rid not in referenced:
            slide.part.drop_rel(rid)


def add_object(shapes, item, job):
    box = tuple(int(emu(value)) for value in item["box"])
    kind = item["k"]
    if kind == "table":
        return shapes.add_table(len(item["rows"]), len(item["cols"]), *box)
    if kind == "chart":
        spec = item["spec"]
        return shapes.add_chart(CHARTS[spec["type"]], *box, chart_data(spec))
    if kind == "image":
        return shapes.add_picture(str(child(job, item["im"])), *box)
    # The DrawingML pass assigns precise paths, text, fills and lines in plan order.
    return shapes.add_shape(MSO_SHAPE.RECTANGLE, *box)


def export(plan, base, job, dest):
    mapping = plan.get("baseMap") or [None] * len(plan["slides"])
    deck = Presentation(str(base) if any(mapping) else None)
    if not any(mapping):
        deck.slide_width = int(emu(plan["width"]))
        deck.slide_height = int(emu(plan["height"]))
        deck._element.sldSz.attrib.pop("type", None)
        deck.core_properties.author = ""
        deck.core_properties.last_modified_by = ""
        deck.core_properties.comments = ""
        deck.core_properties.created = datetime.now(timezone.utc).replace(tzinfo=None)
    deck.core_properties.modified = datetime.now(timezone.utc).replace(tzinfo=None)
    # A saved preview could show content removed from the source deck.
    package = deck.part.package
    for rid, rel in list(package._rels.items()):
        if rel.reltype == Rel.THUMBNAIL:
            package.drop_rel(rid)
    slides = map_slides(deck, mapping)
    index = []
    for slide, page in zip(slides, plan["slides"], strict=True):
        clear_body(slide)
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string(cx(page.get("bg") or "#FFFFFF"))
        shapes = slide.shapes
        shapes.turbo_add_enabled = True
        ids = []
        for item in page["items"]:
            key = f"n{page['page']}-{item['uid']}"
            try:
                shape = add_object(shapes, item, job)
                shape.name = key
                ids.append([key, shape.shape_id, item["k"]])
            except (KeyError, ValueError, TypeError, IndexError) as error:
                raise ValueError(f"Cannot stage {key} ({item['k']}): {error}") from error
        index.append(ids)
    write_json(dest / "stage_index.json", index)
    deck.save(str(dest / "stage.pptx"))
