"""Group equal exterior 45° chamfers on native drawing views."""
from collections import defaultdict
from dataclasses import dataclass
from math import dist
from re import fullmatch

from .annotation_layout import (
    CHAIN_TOLERANCE, DimensionTextLayout, _linear_span, dimension_lines, envelope_span,
    geometry_outline, text_geometry,
)
from .drawing_dimensions import (
    LINEAR, VISIBLE, Task, _create, _discard, _hide, _model_feature, _optional, _witness_roots,
)
from .drawing_views import project, transform_of
from .model_geometry import POSITION_TOLERANCE, axis_of
from .solidworks import get_value


@dataclass(frozen=True)
class Corner:
    edge: object
    rails: tuple
    point: tuple[float, float]
    size: float


def chamfer_groups(lines, outline, scale):
    if outline is None:
        return ()
    tolerance = max(scale * POSITION_TOLERANCE, 1e-6)
    rails = defaultdict(list)
    diagonals = []

    def station(anchor):
        return tuple(round(x/tolerance) for x in anchor.sheet)

    for line in lines:
        a, b = line.ends
        dx, dy, dz = (abs(x-y) for x, y in zip(a.sheet, b.sheet))
        if dz > tolerance or max(dx, dy) <= tolerance:
            continue
        if min(dx, dy) <= tolerance:
            axis = int(dy > dx)
            for first, second in ((a, b), (b, a)):
                rails[station(first)].append((axis, second, line))
        elif abs(dx-dy) <= tolerance:
            diagonals.append((line, (dx+dy)/(2*scale)))

    corners = defaultdict(dict)
    for edge, size in diagonals:
        a, b = edge.ends
        for axis, far_a, rail_a in rails[station(a)]:
            across = 1-axis
            for other, far_b, rail_b in rails[station(b)]:
                if axis == other:
                    continue
                # The two rails must be on the exterior and extend away
                # from their virtual corner. A notch fails either test.
                if (not any(abs(a.sheet[across]-outline[i]) <= tolerance
                            for i in (across, across+2))
                        or not any(abs(b.sheet[axis]-outline[i]) <= tolerance
                                   for i in (axis, axis+2))
                        or (far_a.sheet[axis]-a.sheet[axis])*(b.sheet[axis]-a.sheet[axis]) >= 0
                        or (far_b.sheet[across]-b.sheet[across])*(a.sheet[across]-b.sheet[across]) >= 0):
                    continue
                point = tuple(b.sheet[i] if i == axis else a.sheet[i] for i in (0, 1))
                key = tuple(round(x/tolerance) for x in point)
                family = round(size/POSITION_TOLERANCE)
                cut = Corner(edge, (rail_a, rail_b), point, size)
                previous = corners[key].get(family)
                if previous is None or a.sheet[2] > previous.edge.ends[0].sheet[2]:
                    corners[key][family] = cut
    groups = defaultdict(list)
    for variants in corners.values():
        if len(variants) == 1:
            family, corner = next(iter(variants.items()))
            groups[family].append(corner)
    return tuple(tuple(group) for group in groups.values() if len(group) > 1)


def _covered_segments(group, overall_axes):
    # A straight exterior rail shortened at both ends is determined
    # by the overall extent and the two chamfer setbacks.
    ends = {anchor.model for corner in group for anchor in corner.edge.ends}
    shortened = []
    for corner in group:
        for rail in corner.rails:
            a, b = (endpoint.model for endpoint in rail.ends)
            length = dist(a, b)
            if (a in ends and b in ends and length > 0
                    and axis_of(tuple((x-y)/length for x, y in zip(a, b))) in overall_axes):
                shortened.append(rail)
    return tuple(tuple(anchor.model for anchor in line.ends)
                 for line in (*(corner.edge for corner in group), *shortened))


def _feature_names(group):
    names = set()
    for corner in group:
        for face in _optional(corner.edge.entity, "GetTwoAdjacentFaces2") or ():
            feature = _optional(face, "GetFeature") if face is not None else None
            if feature is not None and _optional(feature, "GetTypeName2") == "Chamfer":
                names.add(_optional(feature, "Name"))
    return names


def _redundant(item, segments, features):
    name = _optional(item.dimension, "FullName")
    if item.kind == 3 and features:
        owner = _model_feature(item.view, item.dimension, name)
        return (owner is not None and _optional(owner, "Name") in features
                and _optional(item.annotation, "GetAttachedEntityCount3") == 0)
    span = _linear_span(item)
    if span is None:
        return False
    _, _, parts = text_geometry(item.annotation)
    if not fullmatch(r"\s*\d+(?:[.,]\d+)?\s*", "".join(parts)):
        return False
    roots = _witness_roots(span, dimension_lines(item.annotation))
    if not roots:
        return False
    matrix = transform_of(item.view)
    order = lambda point: point[span.axis]
    roots.sort(key=order)
    for segment in segments:
        ends = sorted((project(point, matrix)[:2] for point in segment), key=order)
        if all(dist(root, end) <= 2*CHAIN_TOLERANCE for root, end in zip(roots, ends)):
            return True
    return False


def _quantity(count):
    noun = ("фасок" if 11 <= count % 100 <= 14 else
            "фаска" if count % 10 == 1 else "фаски" if 2 <= count % 10 <= 4 else "фасок")
    return f"{count} {noun}"


def add_chamfer_callouts(doc, frame, model, chamfer_views):
    if not chamfer_views:
        return 0, 0
    layout = DimensionTextLayout(doc, frame)
    outlines = {name: geometry_outline(edges, None) for name, edges in layout.edges.items()}
    overall_axes = set()
    for item in layout.items:
        span = _linear_span(item)
        name = get_value(item.view, "GetName2")
        if not envelope_span(span, outlines.get(name)):
            continue
        axis = axis_of(transform_of(item.view)[span.axis:9:3])
        value = _optional(item.dimension, "GetSystemValue2", "")
        if axis is not None and isinstance(value, (int, float)) and abs(
                value-model.spans[axis]) <= 2*POSITION_TOLERANCE:
            overall_axes.add(axis)
    made = hidden = 0
    for view, matrix, outline, groups in chamfer_views:
        for group in groups:
            segments = _covered_segments(group, overall_axes)
            features = _feature_names(group)
            removed = {}
            for item in layout.items:
                if (_optional(item.annotation, "Visible") == VISIBLE
                        and _redundant(item, segments, features) and _hide(item.annotation)):
                    key = layout._key(item.view, item.annotation)
                    removed[key] = item.annotation, layout.occupied.pop(key, None)
            placed = False
            try:
                for corner in sorted(group, key=lambda c: (-c.point[1], c.point[0])):
                    x, y = corner.point
                    left = abs(x-outline[0]) < abs(x-outline[2])
                    top = abs(y-outline[3]) < abs(y-outline[1])
                    position = (x + (-.010 if left else .010), y + (.014 if top else -.014))
                    task = Task(corner.edge.ends, LINEAR, corner.size, 0, projected=True)
                    annotation = _create(doc, view, task, position, matrix)
                    if annotation is None:
                        continue
                    display = get_value(annotation, "GetSpecificAnnotation")
                    try:
                        get_value(display, "SetText", 2, "×45°")
                        quantity = _quantity(len(group))
                        get_value(display, "SetText", 4, quantity)
                        get_value(doc, "GraphicsRedraw2")
                        text = "".join(text_geometry(annotation)[2])
                        placed = "×45°" in text and quantity in text and layout.place(view, annotation, LINEAR)
                    finally:
                        if not placed:
                            _discard(doc, view, display, annotation)
                    if placed:
                        made += 1
                        hidden += len(removed)
                        break
            finally:
                if not placed:
                    for key, (annotation, occupied) in removed.items():
                        annotation.Visible = VISIBLE
                        if occupied is not None:
                            layout.occupied[key] = occupied
    get_value(doc, "ClearSelection2", True)
    return made, hidden
