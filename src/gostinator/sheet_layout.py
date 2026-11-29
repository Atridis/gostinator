"""Choose a native GOST sheet format, readable scale, and view positions."""
from dataclasses import dataclass, replace
from math import ceil, floor
import os
from pathlib import Path

from pythoncom import com_error

from .model_geometry import choose_section, needs_reverse, perpendicular_flange_profile, primary_axis
from .solidworks import as_dispatch, get_value


@dataclass(frozen=True)
class Paper:
    name: str
    width: float
    height: float
    sw_code: int

    @property
    def drawable(self):
        # ESKD sheet margins: 20 mm on the binding side and 5 mm elsewhere.
        # A first-sheet title block occupies the bottom 55 mm of the frame.
        return .020, .060, self.width - .005, self.height - .005


PAPERS = (
    Paper("A4", .210, .297, 7),
    Paper("A3", .420, .297, 8),
    Paper("A2", .594, .420, 9),
    Paper("A1", .841, .594, 10),
    Paper("A0", 1.189, .841, 11),
)
A5 = Paper("A5", .210, .148, 12)  # swDwgPapersUserDefined
SCALES = (1., .5, .4, .25, .2, .1, .05, .025)
VIEW_AXES = ((2, 1), (0, 2), (0, 1))
EDGE_LANE = .014
SCALE_STEP = .5


@dataclass(frozen=True)
class ViewSlot:
    axis: int
    sign: int
    column: int
    row: int | None
    role: str = "ordinary"
    turn: bool = False
    factor: float = 1.
    align_right: bool = False


@dataclass(frozen=True)
class Layout:
    paper: Paper
    scale: float
    positions: tuple[tuple[float, float], ...]
    slots: tuple[ViewSlot, ...]

    def scale_for(self, slot):
        return _stepped_scale(self.scale * slot.factor)


def view_slots(model, first_angle, flat):
    axis = primary_axis(model)
    cut = choose_section(model, axis)
    if cut:
        normal = next(i for i in range(3) if i not in (axis, cut.along))
        horizontal = cut.along == VIEW_AXES[axis][0]
        central_through_bore = (len({b.center for b in cut.bores}) == 1
                                and any(b.high-b.low >= .85*model.spans[axis] for b in cut.bores))
        turn = not horizontal and central_through_bore
        if horizontal or turn:
            top = int(first_angle)
            return (ViewSlot(axis, 1, 0, top, turn=turn),
                    ViewSlot(normal, 1, 0, 1-top, "section", turn=turn))
        left = int(not first_angle)
        return (ViewSlot(axis, 1, left, 0), ViewSlot(normal, 1, 1-left, 0, "section"))
    axes = sorted((i for i in range(3) if i != axis), key=lambda i: model.spans[i])
    side, other = axes
    side_sign = -1 if side == 0 else 1
    if model.sheet_metal:
        profile = perpendicular_flange_profile(model)
        if profile is not None:
            horizontal, vertical = VIEW_AXES[profile]
            folded = (
                ViewSlot(profile, 1, 0, 1),
                ViewSlot(vertical, 1 if first_angle else -1, 0, 0,
                         turn=VIEW_AXES[vertical][0] != horizontal),
                ViewSlot(horizontal, -1 if first_angle else 1, 1, 1,
                         turn=VIEW_AXES[horizontal][1] != vertical),
            )
            if flat:
                return (*folded, ViewSlot(vertical, 1, 1, 0, "flat", turn=True))
            return folded
        offset = int(flat)
        folded = (ViewSlot(side, side_sign, 0, 1+offset), ViewSlot(axis, 1, 0, offset))
        if flat:
            return (*folded, ViewSlot(axis, 1, 0, 0, "flat", factor=.5, align_right=True))
        return folded
    if needs_reverse(model, axis):
        return (ViewSlot(axis, 1, 0, 0), ViewSlot(side, side_sign, 1, 0),
                ViewSlot(axis, -1, 2, 0))
    if axis in model.prism_axes:
        # The face view shows the profile in full, the second gives the
        # extrusion depth. The remaining side repeats those dimensions.
        top = int(first_angle)
        horizontal, vertical = VIEW_AXES[axis]
        return (ViewSlot(axis, 1, 0, top),
                ViewSlot(vertical, 1, 0, 1-top, turn=VIEW_AXES[vertical][0] != horizontal))
    return (ViewSlot(axis, 1, 0, 1), ViewSlot(side, side_sign, 1, 1),
            ViewSlot(other, -1 if other == 0 else 1, 0, 0))


def _allocate(limit_low, limit_high, spans, gap, lane):
    available = limit_high - limit_low - 2*lane
    total = sum(spans) + gap * (len(spans) - 1)
    if total > available + 1e-9:
        return None
    # Use part of the remaining room to separate the labels on adjacent views.
    surplus = available - total
    if len(spans) > 1:
        gap += min(.035, surplus / len(spans))
        total = sum(spans) + gap * (len(spans)-1)
    cursor = (limit_low + limit_high - total) / 2
    offsets = []
    for span in spans:
        offsets.append(cursor+span/2)
        cursor += span+gap
    return offsets


def _grid(slots, extents, *, sheet_scale=None):
    widths = [0.] * (max(slot.column for slot in slots) + 1)
    heights = [0.] * (max(slot.row for slot in slots if slot.row is not None) + 1)
    side_height = 0.
    for slot, (w, h) in zip(slots, extents):
        scale = slot.factor if sheet_scale is None else _stepped_scale(sheet_scale*slot.factor)
        widths[slot.column] = max(widths[slot.column], scale * w)
        height = scale * h
        if slot.row is not None:
            heights[slot.row] = max(heights[slot.row], height)
        else:
            side_height = max(side_height, height)
    return widths, heights, side_height


def pack(paper, scale, slots, extents, gap, *, outline_margin=(0., 0.)):
    left, bottom, right, top = paper.drawable
    lane_x, lane_y = (EDGE_LANE + extra for extra in outline_margin)
    widths, heights, side_height = _grid(slots, extents, sheet_scale=scale)
    if side_height > top - bottom - 2*lane_y + 1e-9:
        return None
    xs = _allocate(left, right, widths, gap, lane_x)
    ys = _allocate(bottom, top, heights, gap, lane_y)
    if xs is not None and ys is not None:
        return tuple((right - lane_x - w*_stepped_scale(scale*s.factor)/2 if s.align_right else xs[s.column],
                      (bottom + top)/2 if s.row is None else ys[s.row])
                     for s, (w, _) in zip(slots, extents))
    return None


def view_spacing(model):
    return .024 + min(.025, len(model.bores) * .00055)


def _stepped_scale(limit):
    # Increment the numerator for enlargement and the denominator for
    # reduction. Round in the direction that still fits the sheet.
    if limit >= 1.:
        return floor(limit/SCALE_STEP + 1e-9)*SCALE_STEP
    return 1./(ceil(1./(limit*SCALE_STEP) - 1e-9)*SCALE_STEP)


def fit_scale(paper, slots, extents, gap, *, maximum=None, outline_margin=(0., 0.)):
    """Fit the projections into the sheet while preserving their proportions."""
    left, bottom, right, top = paper.drawable
    widths, heights, side_height = _grid(slots, extents)
    width = right-left-2*(EDGE_LANE + outline_margin[0])
    height = top-bottom-2*(EDGE_LANE + outline_margin[1])
    limits = [(width-gap*(len(widths)-1))/sum(widths),
              (height-gap*(len(heights)-1))/sum(heights)]
    if side_height:
        limits.append(height/side_height)
    limit = min(limits)
    if limit <= 0:
        return None
    if maximum is not None and maximum <= limit:
        return maximum
    return _stepped_scale(limit)


def choose_layout(model, first_angle, flat, *, papers=PAPERS, fixed=False):
    slots = view_slots(model, first_angle, flat)
    def projected_extents(views):
        extents = []
        for slot in views:
            axes = VIEW_AXES[slot.axis]
            extents.append(tuple(model.spans[axis] for axis in (axes[::-1] if slot.turn else axes)))
        return extents

    extents = projected_extents(slots)
    if flat:
        # The flat blank can grow in the bend direction; check its actual
        # outline after inserting it and before placing any dimensions.
        if slots[-1].turn:
            profile = slots[0].axis
            extents[-1] = (model.spans[profile], sum(model.spans[axis] for axis in VIEW_AXES[profile]))
        else:
            extents[-1] = (extents[-1][0] * 1.15, extents[-1][1] * 1.15)
    gap = view_spacing(model)
    choices = [(paper, scale) for paper in papers
               for scale in ((4., 2., 1.) if paper.name == "A4" else (1.,))]
    # A simple part can still be read comfortably at 1:2. Keep the
    # smaller format when the two projections and their labels fit.
    simple = model.prism_axes and len(slots) == 2 and all(slot.role == "ordinary" for slot in slots)
    if simple and not fixed:
        a4 = next((paper for paper in papers if paper.name == "A4"), None)
        if a4 is not None:
            choices.insert(3, (a4, .5))
    choices.extend((paper, scale) for scale in SCALES[1:] for paper in papers)

    def arrangements(paper):
        candidates = [(slots, extents)]
        if fixed and flat and paper.width > paper.height:
            folded = slots[:-1]
            side_blank = replace(slots[-1], column=max(slot.column for slot in folded)+1,
                                 row=None, align_right=False)
            candidates.append(((*folded, side_blank), extents))
        if simple and paper.width > paper.height:
            main = slots[0].axis
            side, vertical = VIEW_AXES[main]
            column = int(first_angle)
            beside = (ViewSlot(main, 1, column, 0),
                      ViewSlot(side, 1, 1-column, 0, turn=VIEW_AXES[side][1] != vertical))
            candidates.insert(0, (beside, projected_extents(beside)))
        return candidates

    if fixed:
        paper, = papers
        candidates = [(scale, candidate, dimensions)
                      for candidate, dimensions in arrangements(paper)
                      if (scale := fit_scale(paper, candidate, dimensions, gap)) is not None]
        if candidates:
            scale, candidate, dimensions = max(candidates, key=lambda row: row[0])
            return Layout(paper, scale, pack(paper, scale, candidate, dimensions, gap), candidate)
    else:
        for paper, scale in choices:
            for candidate, dimensions in arrangements(paper):
                positions = pack(paper, scale, candidate, dimensions, gap)
                if positions is not None:
                    return Layout(paper, scale, positions, candidate)
    raise RuntimeError("Модель и размерные поля не помещаются на доступные листы")


def _format_paths(app):
    locations = []
    try:
        configured = get_value(app, "GetUserPreferenceStringValue", 7)  # swFileLocationsSheetFormat
    except (AttributeError, com_error):
        configured = ""
    for raw in (configured or "").split(";"):
        if raw.strip():
            locations.append(Path(os.path.expandvars(raw.strip().strip('"'))))
    program_data = os.environ.get("PROGRAMDATA")
    if program_data:
        root = Path(program_data) / "SOLIDWORKS"
        try:
            major = int(str(get_value(app, "RevisionNumber")).split(".")[0])
            current = root / f"SOLIDWORKS {major + 1992}"
        except (AttributeError, TypeError, ValueError, com_error):
            current = None
        releases = sorted(root.glob("SOLIDWORKS 20[0-9][0-9]"), reverse=True)
        if current is not None:
            releases = [current, *(p for p in releases if p != current)]
        for release in releases:
            for language in ("russian", "english"):
                locations.append(release / "lang" / language / "sheetformat")
    return locations


def installed_formats(app):
    folders = _format_paths(app)
    result = {}
    for paper in (*PAPERS, A5):
        filename = f"{paper.name.lower()} - gost_sh1.slddrt"
        for folder in folders:
            path = folder / filename
            if path.is_file():
                result[paper] = path
                break
    return result


def _ratio(scale):
    return (scale, 1.) if scale >= 1. else (1., 1./scale)


def _fit_a4_format_to_a5(doc, sheet):
    # Keep the first-sheet title block and the upper designation cell at
    # their original sizes. Only the frame between them becomes shorter.
    a4 = PAPERS[0]
    bottom = a4.drawable[1]
    top_band = .025
    original_top = a4.height - top_band
    new_top = A5.height - top_band

    def resize(y):
        if y <= bottom:
            return y
        if y >= original_top:
            return y + A5.height - a4.height
        return bottom + (y-bottom) * (new_top-bottom) / (original_top-bottom)

    get_value(doc, "EditTemplate")
    try:
        sketch = get_value(sheet, "GetTemplateSketch")
        manager = get_value(doc, "SketchManager")
        selection = get_value(get_value(doc, "SelectionManager"), "CreateSelectData")
        get_value(doc, "ClearSelection2", True)
        replacements = []
        for raw in get_value(sketch, "GetSketchSegments") or ():
            segment = as_dispatch(raw)
            if get_value(segment, "GetType") != 0:
                continue
            points = [get_value(segment, method) for method in ("GetStartPoint2", "GetEndPoint2")]
            ends = [tuple(get_value(point, axis) for axis in ("X", "Y", "Z")) for point in points]
            if max(point[1] for point in ends) <= bottom + 1e-7:
                continue
            style = tuple(get_value(segment, name) for name in ("Color", "Style", "Width"))
            replacements.append(([(x, resize(y), z) for x, y, z in ends], style))
            if not get_value(segment, "Select4", True, selection):
                raise RuntimeError("SolidWorks не выбрал линию рамки A4")
        extension = get_value(doc, "Extension")
        if not replacements or not get_value(extension, "DeleteSelection2", 0):
            raise RuntimeError("SolidWorks не заменил линии рамки A4")
        get_value(doc, "ClearSelection2", True)
        manager.AddToDB = True
        try:
            for (a, b), (color, style, width) in replacements:
                line = get_value(manager, "CreateLine", *a, *b)
                if line is None:
                    raise RuntimeError("SolidWorks не создал линию рамки A5")
                line.Color, line.Style, line.Width = color, style, width
        finally:
            manager.AddToDB = False
        for raw in get_value(get_value(doc, "GetFirstView"), "GetNotes") or ():
            note = as_dispatch(raw)
            annotation = get_value(note, "GetAnnotation")
            position = get_value(annotation, "GetPosition")
            if position and position[1] > bottom + 1e-7:
                x, y, z = position
                get_value(annotation, "SetPosition2", x, resize(y), z)
            if str(get_value(note, "GetText")).strip() in ("Формат А4", "Формат A4"):
                get_value(note, "SetText", "Формат A5")
    finally:
        get_value(doc, "EditSheet")
    if not get_value(sheet, "SetSize", A5.sw_code, A5.width, A5.height):
        raise RuntimeError("SolidWorks не применил размер A5")
    from .title_block import _sheet_lines

    if not any(all(abs(point[1] - A5.drawable[3]) < .00025 for point in ends)
               and abs(ends[1][0]-ends[0][0]) >= A5.width - .026 for ends in _sheet_lines(sheet)):
        raise RuntimeError("Верхняя линия рамки A5 отсутствует")


def configure_sheet(doc, layout, format_file, first_angle, *, resize_a4=False):
    sheet = get_value(doc, "GetCurrentSheet")
    scale1, scale2 = _ratio(layout.scale)
    paper = layout.paper
    original = get_value(sheet, "GetProperties2")
    if not resize_a4 and max(abs(original[5]-paper.width), abs(original[6]-paper.height)) <= .0005:
        sketch = get_value(sheet, "GetTemplateSketch")
        if sketch is not None and get_value(sketch, "GetSketchSegments"):
            sheet.SheetFormatVisible = True
            if get_value(sheet, "SetScale", scale1, scale2, False, False) is False:
                current = get_value(sheet, "GetProperties2")
                if abs(current[2]/current[3] - layout.scale) > 1e-6:
                    raise RuntimeError("SolidWorks не применил масштаб существующего листа")
            return
    source_paper = PAPERS[0] if resize_a4 else paper
    if not get_value(doc, "SetupSheet5", get_value(sheet, "GetName"), source_paper.sw_code, 12,
                     scale1, scale2, first_angle, str(format_file), source_paper.width, source_paper.height,
                     "", False):
        raise RuntimeError(f"SolidWorks не применил формат листа {paper.name}")
    sheet = get_value(doc, "GetCurrentSheet")
    sheet.SheetFormatVisible = True
    if resize_a4:
        _fit_a4_format_to_a5(doc, sheet)
    get_value(doc, "EditRebuild3")
    props = get_value(sheet, "GetProperties2")
    if max(abs(props[5]-paper.width), abs(props[6]-paper.height)) > .0005:
        raise RuntimeError(f"Размер листа SolidWorks отличается от формата {paper.name}")
    sketch = get_value(sheet, "GetTemplateSketch")
    if sketch is None or not get_value(sketch, "GetSketchSegments"):
        raise RuntimeError(f"SolidWorks не загрузил рамку {paper.name} из {format_file.name}")


def synchronize_sheet_scale(doc, scale):
    # Inserting the first model view can auto-scale the sheet. The individual
    # views already have explicit scales, which SetScale must leave alone.
    sheet = get_value(doc, "GetCurrentSheet")
    get_value(sheet, "SetScale", *_ratio(scale), False, False)
    get_value(doc, "EditRebuild3")
    props = get_value(sheet, "GetProperties2")
    if abs(props[2] / props[3] - scale) > 1e-6:
        raise RuntimeError("Масштаб в основной надписи не совпадает с масштабом главного вида")
