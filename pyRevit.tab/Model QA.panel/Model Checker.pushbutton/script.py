# -*- coding: utf-8 -*-
"""Model Checker - health check for one .rvt file or a folder of them.
Results show in the output window and can be exported to Excel."""
from __future__ import unicode_literals

import json
import math
import os
import re
import time
import zipfile

from pyrevit import DB, HOST_APP, forms, script
from System import Action
from System.Collections.Generic import HashSet
from System.Windows import GridLength, Thickness, VerticalAlignment, Visibility
from System.Windows.Controls import (Button, Grid, Orientation, RowDefinition,
                                     StackPanel, TextBlock)
from System.Windows.Input import Cursors
from System.Windows.Media import Brushes
from System.Windows.Threading import DispatcherPriority

# Keeps the script alive after it ends, so the Export results button on the
# results page still works. pyRevit reads this when it loads.
__persistentengine__ = True

# A model with this many modelled elements or fewer is flagged as blank
BLANK_THRESHOLD = 20
# Levels and grids must be on this workset (workshared models only)
DATUM_WORKSET = "Shared Levels and Grids"
# Differences from the URS file up to these sizes are ignored
LENGTH_TOLERANCE = 1.0 / 304.8  # 1 mm, in Revit's internal feet
ANGLE_TOLERANCE = 0.0000175     # about 0.001 degrees, in radians

EXCLUDED_NAMES = [
    "OST_ProjectInformation", "OST_Levels", "OST_Grids", "OST_Cameras",
    "OST_SectionBox", "OST_Views", "OST_Sheets", "OST_IOSModelGroups",
    "OST_ProjectBasePoint", "OST_SharedBasePoint", "OST_Site",
    "OST_Materials", "OST_Lines", "OST_SketchLines",
    "OST_RoomSeparationLines", "OST_AreaSchemeLines", "OST_CLines",
    "OST_ReferencePoints", "OST_VolumeOfInterest",
]
EXCLUDED_CATS = set(int(getattr(DB.BuiltInCategory, n)) for n in EXCLUDED_NAMES)

COLUMNS = [
    ("file", "File"),
    ("blank", "Blank / almost empty"),
    ("elements", "Model elements"),
    ("sheets", "Sheets"),
    ("purgeable", "Purgeable elements"),
    ("groups", "Model groups"),
    ("templates", "Unused view templates"),
    ("filters", "Unused filters"),
    ("views3d", "3D views"),
    ("links", "Links"),
    ("warnings", "Warnings"),
    ("model_errors", "Errors"),
]


def id_value(element_id):
    """ElementId number on both old (IntegerValue) and new (Value) Revit."""
    if hasattr(element_id, "Value"):
        return element_id.Value
    return element_id.IntegerValue


# ---------------------------------------------------------------- checks
def count_model_elements(doc):
    count = 0
    for el in DB.FilteredElementCollector(doc).WhereElementIsNotElementType():
        try:
            cat = el.Category
            if (cat is not None
                    and cat.CategoryType == DB.CategoryType.Model
                    and id_value(cat.Id) not in EXCLUDED_CATS
                    and el.get_BoundingBox(None) is not None):
                count += 1
        except Exception:
            pass
    return count


def get_sheet_names(doc):
    sheets = DB.FilteredElementCollector(doc).OfClass(DB.ViewSheet)
    return ["{} - {}".format(s.SheetNumber, s.Name)
            for s in sheets if not s.IsPlaceholder]


def count_purgeable(doc):
    # Revit 2024 and newer only
    return len(doc.GetUnusedElements(HashSet[DB.ElementId]()))


def count_model_groups(doc):
    return (DB.FilteredElementCollector(doc)
            .OfCategory(DB.BuiltInCategory.OST_IOSModelGroups)
            .WhereElementIsNotElementType()
            .GetElementCount())


def all_views(doc):
    return list(DB.FilteredElementCollector(doc).OfClass(DB.View))


def count_unused_templates(views):
    used = set(id_value(v.ViewTemplateId) for v in views if not v.IsTemplate)
    return len([v for v in views
                if v.IsTemplate and id_value(v.Id) not in used])


def count_unused_filters(doc, views):
    used = set()
    for view in views:
        try:
            for filter_id in view.GetFilters():
                used.add(id_value(filter_id))
        except Exception:
            pass  # this view type does not support filters
    filters = DB.FilteredElementCollector(doc).OfClass(DB.ParameterFilterElement)
    return len([f for f in filters if id_value(f.Id) not in used])


def get_3d_view_names(views):
    return [v.Name for v in views
            if isinstance(v, DB.View3D) and not v.IsTemplate]


def count_warnings(doc):
    """Returns (warnings, errors) as stored in the model's warning list."""
    warnings = 0
    errors = 0
    for message in doc.GetWarnings():
        if message.GetSeverity() == DB.FailureSeverity.Warning:
            warnings += 1
        else:
            errors += 1
    return warnings, errors


def link_status_text(doc, link_type):
    """Loaded or Unloaded, as the model records it (no search for the file)."""
    if isinstance(link_type, DB.RevitLinkType):
        try:
            return ("Loaded" if DB.RevitLinkType.IsLoaded(doc, link_type.Id)
                    else "Unloaded")
        except Exception:
            pass  # fall back to the status below
    try:
        status = link_type.GetLinkedFileStatus()
    except AttributeError:  # CAD links: ask the external file reference
        status = external_reference(doc, link_type).GetLinkedFileStatus()
    return "Loaded" if "{}".format(status) == "Loaded" else "Unloaded"


def external_reference(doc, link_type):
    try:
        return DB.ExternalFileUtils.GetExternalFileReference(doc, link_type.Id)
    except Exception:
        return link_type.GetExternalFileReference()


def link_details(doc, link_type, with_path):
    """Attachment or Overlay and, for loaded links, Absolute or Relative path."""
    parts = []
    if isinstance(link_type, DB.RevitLinkType):  # CAD links have no such setting
        try:
            kind = "{}".format(link_type.AttachmentType)
            parts.append("Overlay" if kind == "Overlay" else "Attachment")
        except Exception:
            parts.append("Attachment type unknown")
    if not with_path:
        return parts
    try:
        path_type = "{}".format(external_reference(doc, link_type).PathType)
        parts.append({"Absolute": "Absolute path",
                      "Relative": "Relative path"}.get(path_type, path_type + " path"))
    except Exception:
        parts.append("Path type unknown")
    return parts


def element_name(element):
    """Element name. Link types in IronPython can refuse .Name directly."""
    try:
        return element.Name
    except Exception:
        return DB.Element.Name.GetValue(element)


def imported_cad_ids(doc):
    """Ids of CAD types that were imported, not linked.

    CADLinkType covers both, so placed instances are asked first."""
    linked, imported = set(), set()
    for instance in DB.FilteredElementCollector(doc).OfClass(DB.ImportInstance):
        (linked if instance.IsLinked else imported).add(
            id_value(instance.GetTypeId()))
    for cad_type in DB.FilteredElementCollector(doc).OfClass(DB.CADLinkType):
        number = id_value(cad_type.Id)
        if number in linked or number in imported:
            continue
        try:  # not placed anywhere: a link always points to a file or resource
            if not (cad_type.IsExternalFileReference()
                    or cad_type.GetExternalResourceReferences().Count):
                imported.add(number)
        except Exception:
            pass  # unsure: keep it in the list
    return imported - linked


def get_links(doc):
    """Returns (revit_links, cad_links) as 'Name (Status ...)' lines."""
    groups = []
    imported = imported_cad_ids(doc)
    for link_class in (DB.RevitLinkType, DB.CADLinkType):
        entries = []
        for link_type in DB.FilteredElementCollector(doc).OfClass(link_class):
            if link_class is DB.CADLinkType and id_value(link_type.Id) in imported:
                continue
            try:
                name = element_name(link_type)
            except Exception:
                name = "Link {}".format(id_value(link_type.Id))
            try:
                status = link_status_text(doc, link_type)
                # e.g. Loaded | Attachment | Relative path, or Unloaded | Overlay
                status = " | ".join([status] + link_details(
                    doc, link_type, status == "Loaded"))
            except Exception:
                status = "Status unknown"
            entries.append("{} ({})".format(name, status))
        groups.append(sorted(entries, key=lambda text: text.lower()))
    return groups[0], groups[1]


# ---------------------------------------------------------------- optional checks
def length_suffix(doc):
    """Unit text for lengths in this model, or "" when Revit writes it itself."""
    try:
        unit = doc.GetUnits().GetFormatOptions(DB.SpecTypeId.Length).GetUnitTypeId()
    except Exception:
        return ""
    for attr, text in (("Millimeters", "mm"), ("Centimeters", "cm"),
                       ("Meters", "m"), ("Feet", "ft"), ("Inches", "in")):
        try:
            if unit == getattr(DB.UnitTypeId, attr):
                return text
        except Exception:
            pass
    return ""


def value_text(doc, param):
    """A parameter value as Revit shows it."""
    text = param.AsValueString()
    if text is None:
        kind = param.StorageType
        if kind == DB.StorageType.String:
            text = param.AsString()
        elif kind == DB.StorageType.Integer:
            text = "{}".format(param.AsInteger())
        elif kind == DB.StorageType.Double:
            text = "{}".format(param.AsDouble())
        elif kind == DB.StorageType.ElementId:
            target = doc.GetElement(param.AsElementId())
            text = element_name(target) if target is not None else ""
    return text or ""


def length_text(doc, param):
    """A length as Revit shows it, with its unit (mm, m, ft ...) added if missing."""
    text = value_text(doc, param)
    suffix = length_suffix(doc)
    if text and suffix and text[-1].isdigit():
        text = "{} {}".format(text, suffix)
    return text


def get_project_info(doc):
    pairs = []
    for param in doc.ProjectInformation.Parameters:
        try:
            pairs.append((param.Definition.Name, value_text(doc, param)))
        except Exception:
            pass
    return sorted(pairs, key=lambda pair: pair[0].lower())


def name_key(name):
    return (name or "").strip().lower()


def natural_key(text):
    """Sorts 2 before 10, and numbers before letters."""
    return [(0, int(part), "") if part[0] in "0123456789" else (1, 0, part.lower())
            for part in re.split("([0-9]+)", text) if part]


def datum_errors(doc, element):
    """Pinned and workset errors of one level or grid."""
    errors = []
    if not element.Pinned:
        errors.append("Not pinned")
    if doc.IsWorkshared:
        workset = doc.GetWorksetTable().GetWorkset(element.WorksetId).Name
        if name_key(workset) != name_key(DATUM_WORKSET):
            errors.append("Workset should be {}".format(DATUM_WORKSET))
    return errors


def format_length(doc, feet):
    """An internal length written in this model's units."""
    text = DB.UnitFormatUtils.Format(
        doc.GetUnits(), DB.SpecTypeId.Length, feet, False)
    suffix = length_suffix(doc)
    if text and suffix and text[-1].isdigit():
        text = "{} {}".format(text, suffix)
    return text


def distance_text(doc, feet):
    """A small distance: mm in metric models, inches in imperial ones."""
    if length_suffix(doc) in ("mm", "cm", "m"):
        return "{:,} mm".format(int(round(feet * 304.8)))
    return "{:.2f} in".format(feet * 12)


def length_difference(doc, value, text, urs_value):
    """Error text when a length differs from the URS file, else None."""
    if abs(value - urs_value) <= LENGTH_TOLERANCE:
        return None
    urs_text = format_length(doc, urs_value)
    if urs_text == text:  # too small to see in this model's rounding
        return "Differs from URS by {}".format(
            distance_text(doc, abs(value - urs_value)))
    return "URS: {}".format(urs_text)


def urs_remark(extra, skipped=0):
    """What the URS comparison could not cover, e.g. "2 not in URS"."""
    parts = []
    if extra:
        parts.append("{} not in URS".format(extra))
    if skipped:
        parts.append("{} not compared".format(skipped))
    return ", ".join(parts)


# How a model is lined up with the URS file, as when linking in Revit
BY_SHARED = "Shared Coordinates"
BY_BASE_POINT = "Project Base Point"
BY_INTERNAL = "Internal Origin"


def base_point_position(doc):
    """The Project Base Point, measured from the internal origin."""
    for base in DB.FilteredElementCollector(doc).OfClass(DB.BasePoint):
        if not base.IsShared:
            return base.Position
    raise ValueError("The Project Base Point was not found")


def plan_position(doc, by):
    """A function giving a point's (x, y), measured from the chosen origin."""
    if by == BY_INTERNAL:
        return lambda point: (point.X, point.Y)
    if by == BY_BASE_POINT:
        origin = base_point_position(doc)
        return lambda point: (point.X - origin.X, point.Y - origin.Y)
    location = doc.ActiveProjectLocation

    def shared(point):
        position = location.GetProjectPosition(point)
        return position.EastWest, position.NorthSouth
    return shared


def level_height(doc, by):
    """A function giving a level's height, measured from the chosen origin."""
    if by == BY_INTERNAL:
        return lambda level: level.ProjectElevation
    if by == BY_BASE_POINT:
        origin = base_point_position(doc)
        return lambda level: level.ProjectElevation - origin.Z
    location = doc.ActiveProjectLocation
    return lambda level: location.GetProjectPosition(
        DB.XYZ(0, 0, level.ProjectElevation)).Elevation


def read_levels(doc):
    """(name, elevation in feet, elevation as shown, element), lowest first."""
    rows = []
    for level in DB.FilteredElementCollector(doc).OfClass(DB.Level):
        param = level.get_Parameter(DB.BuiltInParameter.LEVEL_ELEV)
        if param is None:
            continue
        rows.append((element_name(level), param.AsDouble(),
                     length_text(doc, param), level))
    rows.sort(key=lambda row: row[1])
    return rows


def get_levels(doc, urs=None):
    levels = read_levels(doc)
    rows, matches, extra = [], urs is not None, 0
    height = level_height(doc, urs["by"]) if urs else None
    for name, value, text, level in levels:
        note = ""
        errors = datum_errors(doc, level)
        if urs and name_key(name) in urs["levels"]:
            # the elevation this level would show if it were at the URS height
            urs_value = value + urs["levels"][name_key(name)][2] - height(level)
            error = length_difference(doc, value, text, urs_value)
            if error:
                errors.append(error)
                matches = False
        elif urs:
            extra += 1
            note = "Not in URS"
        rows.append((name, text, errors, note))
    if urs:
        known = set(name_key(row[0]) for row in levels)
        for name, value, _ in sorted(urs["levels"].values(), key=lambda v: v[1]):
            if name_key(name) not in known:
                rows.append((name, "", ["In URS ({}), missing in this model".format(
                    format_length(doc, value))]))
                matches = False
    return {"rows": rows, "count": len(levels), "matches": matches and not extra,
            "remark": urs_remark(extra)}


def grid_shape(grid, place):
    """Grid position as plain numbers. place comes from plan_position."""
    curve = grid.Curve
    if isinstance(curve, DB.Line):
        return ("line", place(curve.GetEndPoint(0)), place(curve.GetEndPoint(1)))
    if isinstance(curve, DB.Arc):
        return ("arc", place(curve.Center), curve.Radius)
    return None


def grid_difference(doc, shape, urs_shape):
    """Error text when a grid is not where the URS file has it, else None.

    Lengths are ignored: a longer or shorter grid on the same line matches."""
    if shape is None or urs_shape is None:
        return None
    if shape[0] != urs_shape[0]:
        return "Shape differs from URS"
    if shape[0] == "arc":
        if abs(shape[2] - urs_shape[2]) > LENGTH_TOLERANCE:
            return "Radius differs from URS"
        moved = math.hypot(shape[1][0] - urs_shape[1][0],
                           shape[1][1] - urs_shape[1][1])
    else:
        (x1, y1), (x2, y2) = urs_shape[1], urs_shape[2]
        length = math.hypot(x2 - x1, y2 - y1)
        dx, dy = (x2 - x1) / length, (y2 - y1) / length
        offsets = [(x - x1) * dy - (y - y1) * dx for x, y in shape[1:]]
        moved = max(abs(offset) for offset in offsets)
        if (moved > LENGTH_TOLERANCE
                and abs(offsets[0] - offsets[1]) > LENGTH_TOLERANCE):
            return "Angle differs from URS (up to {} off)".format(
                distance_text(doc, moved))
    if moved > LENGTH_TOLERANCE:
        return "Moved {} from URS".format(distance_text(doc, moved))
    return None


def segment_names(doc):
    """{id of a grid segment: name of the multi-segment grid it belongs to}."""
    names = {}
    for whole in DB.FilteredElementCollector(doc).OfClass(DB.MultiSegmentGrid):
        try:
            for segment_id in whole.GetGridIds():
                names[id_value(segment_id)] = element_name(whole)
        except Exception:
            pass
    return names


def measured_text(doc, shape, grid_id, urs_shape, urs_id):
    """Where both grids are, so a difference can be checked in Revit."""
    def written(one):
        points = one[1:] if one[0] == "line" else one[1:2]
        return " to ".join("({}, {})".format(format_length(doc, x),
                                             format_length(doc, y))
                           for x, y in points)
    return "Measured: model ID {} {}; URS ID {} {}".format(
        grid_id, written(shape), urs_id, written(urs_shape))


def read_grids(doc):
    """{name key: (name, [grid elements])}. The segments of a multi-segment grid
    are listed together under its name."""
    grids = {}
    segments = segment_names(doc)
    for grid in DB.FilteredElementCollector(doc).OfClass(DB.Grid):
        name = segments.get(id_value(grid.Id)) or element_name(grid)
        grids.setdefault(name_key(name), (name, []))[1].append(grid)
    return grids


def grid_label(name):
    return name if name_key(name).startswith("grid") else "Grid {}".format(name)


def get_grids(doc, urs=None):
    grids = read_grids(doc)
    rows, matches, extra, skipped = [], urs is not None, 0, 0
    place = plan_position(doc, urs["by"]) if urs else None
    for name, elements in sorted(grids.values(), key=lambda g: natural_key(g[0])):
        errors, note = [], ""
        for element in elements:
            for error in datum_errors(doc, element):
                if error not in errors:
                    errors.append(error)
        if urs and name_key(name) in urs["grids"]:
            urs_shapes = urs["grids"][name_key(name)][1]
            # a grid split in segments has no single position to compare
            shape = grid_shape(elements[0], place) if len(elements) == 1 else None
            if shape is None or len(urs_shapes) != 1 or urs_shapes[0] is None:
                skipped += 1
                note = "Position not compared with URS (segmented or special shape)"
            else:
                error = grid_difference(doc, shape, urs_shapes[0])
                if error:
                    errors.append(error)
                    matches = False
                    note = measured_text(
                        doc, shape, id_value(elements[0].Id), urs_shapes[0],
                        urs["grids"][name_key(name)][2][0])
        elif urs:
            extra += 1
            note = "Not in URS"
        rows.append((grid_label(name), "", errors, note))
    if urs:
        for key, (name, _, _) in sorted(urs["grids"].items(),
                                        key=lambda g: natural_key(g[1][0])):
            if key not in grids:
                rows.append((grid_label(name), "",
                             ["In URS, missing in this model"]))
                matches = False
    return {"rows": rows, "count": len(grids),
            "matches": matches and not extra and not skipped,
            "remark": urs_remark(extra, skipped)}


def read_coordinates(doc):
    """(heading, [(label, number, text as shown, is angle)]) for both points."""
    points = list(DB.FilteredElementCollector(doc).OfClass(DB.BasePoint))
    groups = []
    for shared, title in ((False, "Project Base Point"), (True, "Survey Point")):
        for point in points:
            if bool(point.IsShared) != shared:
                continue
            values = []
            for label, name, angle in (
                    ("N/S", "BASEPOINT_NORTHSOUTH_PARAM", False),
                    ("E/W", "BASEPOINT_EASTWEST_PARAM", False),
                    ("Elevation", "BASEPOINT_ELEVATION_PARAM", False),
                    ("Angle to True North", "BASEPOINT_ANGLETON_PARAM", True)):
                if angle and shared:
                    continue  # only the project base point has an angle
                param = point.get_Parameter(getattr(DB.BuiltInParameter, name))
                if param is None:
                    continue
                values.append((label, param.AsDouble(),
                               value_text(doc, param) if angle
                               else length_text(doc, param), angle))
            groups.append((title, values))
            break
    return groups


def get_coordinates(doc, urs=None):
    """Project Base Point and Survey Point: a heading, then N/S, E/W, ..."""
    groups = read_coordinates(doc)
    rows, matches, remark = [], urs is not None, ""
    # N/S, E/W, True North and the Survey Point describe shared coordinates, so
    # they are only compared when the models are lined up by those
    by = urs["by"] if urs else None
    if by == BY_BASE_POINT:  # both base points are the origin: nothing to compare
        matches, remark = False, "Not compared"
    elif by == BY_INTERNAL:
        remark = "Survey Point not compared"
    for title, values in groups:
        rows.append((title,))
        for label, value, text, angle in values:
            errors = []
            if by == BY_SHARED and (title, label) in urs["coords"]:
                urs_value, urs_text = urs["coords"][(title, label)]
                error = None
                if angle:
                    turn = abs(value - urs_value) % (2 * math.pi)
                    if (min(turn, 2 * math.pi - turn) > ANGLE_TOLERANCE
                            and urs_text != text):
                        error = "URS: {}".format(urs_text)
                else:
                    error = length_difference(doc, value, text, urs_value)
                if error:
                    errors.append(error)
                    matches = False
            rows.append((label, text, errors))
        if by == BY_INTERNAL and title == "Project Base Point":
            base = base_point_position(doc)
            here = (base.X, base.Y, base.Z)

            def written(numbers):
                return ", ".join("{} {}".format(axis, format_length(doc, number))
                                 for axis, number in zip("XYZ", numbers))

            errors = []
            if max(abs(a - b) for a, b in zip(here, urs["base"])) > LENGTH_TOLERANCE:
                errors.append("URS: {}".format(written(urs["base"])))
                matches = False
            rows.append(("From Internal Origin", written(here), errors))
    return {"rows": rows, "count": len(groups), "matches": matches,
            "remark": remark}


def read_urs(path, by=BY_SHARED):
    """Levels, grids and coordinates of the URS file, as plain values.

    by: how the models are lined up (BY_SHARED, BY_BASE_POINT, BY_INTERNAL)."""
    doc, opened_here = open_model(path)
    try:
        place = plan_position(doc, by)
        height = level_height(doc, by)
        base = base_point_position(doc) if by == BY_INTERNAL else None
        return {
            "by": by,
            "base": (base.X, base.Y, base.Z) if base else None,
            "levels": dict((name_key(name), (name, value, height(level)))
                           for name, value, _, level in read_levels(doc)),
            "grids": dict((key, (name, [grid_shape(g, place) for g in elements],
                                 [id_value(g.Id) for g in elements]))
                          for key, (name, elements) in read_grids(doc).items()),
            "coords": dict(((title, label), (value, text))
                           for title, values in read_coordinates(doc)
                           for label, value, text, _ in values),
        }
    finally:
        if opened_here and doc.IsValidObject:
            doc.Close(False)  # never save


def room_label(room):
    name = room.get_Parameter(DB.BuiltInParameter.ROOM_NAME)
    return "{} {}".format(room.Number, name.AsString() if name else "").strip()


def get_rooms(doc):
    """Unplaced rooms and placed rooms with no area (not enclosed), each as a group."""
    unplaced, not_enclosed = [], []
    rooms = (DB.FilteredElementCollector(doc)
             .OfCategory(DB.BuiltInCategory.OST_Rooms).WhereElementIsNotElementType())
    for room in rooms:
        try:
            if room.Area > 0:
                continue
            (unplaced if room.Location is None else not_enclosed).append(room_label(room))
        except Exception:
            pass
    rows = []
    for title, names in (("Unplaced", unplaced), ("Not enclosed", not_enclosed)):
        if names:
            rows.append(("{} ({})".format(title, len(names)),))
            rows.extend(sorted(names))
    return rows


def get_phase_counts(doc):
    """Model elements per phase (the phase they were created in), counts only."""
    counts = {}
    for el in DB.FilteredElementCollector(doc).WhereElementIsNotElementType():
        try:
            cat = el.Category
            if (cat is None or cat.CategoryType != DB.CategoryType.Model
                    or id_value(cat.Id) in EXCLUDED_CATS):
                continue
            param = el.get_Parameter(DB.BuiltInParameter.PHASE_CREATED)
            if param is None:
                continue
            key = id_value(param.AsElementId())
            counts[key] = counts.get(key, 0) + 1
        except Exception:
            pass
    rows = []
    for phase in doc.Phases:
        number = counts.get(id_value(phase.Id))
        if number:
            rows.append("{} ({:,})".format(phase.Name, number))
    return rows


def get_design_options(doc):
    sets = {}
    for option in DB.FilteredElementCollector(doc).OfClass(DB.DesignOption):
        set_name = "Option set"
        try:
            owner = doc.GetElement(
                option.get_Parameter(DB.BuiltInParameter.OPTION_SET_ID).AsElementId())
            if owner is not None:
                set_name = element_name(owner)
        except Exception:
            pass
        label = element_name(option) + (" (primary)" if option.IsPrimary else "")
        sets.setdefault(set_name, []).append(label)
    return ["{}: {}".format(name, ", ".join(sorted(options)))
            for name, options in sorted(sets.items())]


def get_generic_families(doc):
    counts = {}
    instances = (DB.FilteredElementCollector(doc)
                 .OfCategory(DB.BuiltInCategory.OST_GenericModel)
                 .WhereElementIsNotElementType())
    for el in instances:
        try:
            name = el.Symbol.FamilyName
        except Exception:
            name = element_name(el)
        counts[name] = counts.get(name, 0) + 1
    return ["{} ({:,})".format(name, number)
            for name, number in sorted(counts.items(), key=lambda t: t[0].lower())]


def get_worksets(doc):
    """User worksets with their element count, e.g. AR-Walls (23)."""
    rows = []
    worksets = DB.FilteredWorksetCollector(doc).OfKind(DB.WorksetKind.UserWorkset)
    for workset in worksets:
        if not workset.IsOpen:
            rows.append("{} (closed)".format(workset.Name))
            continue
        number = (DB.FilteredElementCollector(doc)
                  .WherePasses(DB.ElementWorksetFilter(workset.Id))
                  .WhereElementIsNotElementType().GetElementCount())
        rows.append("{} ({:,})".format(workset.Name, number))
    return sorted(rows, key=lambda text: text.lower())


def run_checks(doc, result, urs=None):
    """Fill in result. One failed check does not stop the others."""
    errors = []

    def attempt(label, func):
        try:
            return func()
        except Exception as ex:
            errors.append("{}: {}".format(label, ex))
            return None

    elements = attempt("Blank check", lambda: count_model_elements(doc))
    if elements is not None:
        result["elements"] = elements
        result["blank"] = "YES" if elements <= BLANK_THRESHOLD else "No"

    sheets = attempt("Sheets", lambda: get_sheet_names(doc))
    if sheets is not None:
        result["sheets"] = len(sheets)
        result["sheet_names"] = sheets

    result["purgeable"] = attempt("Purgeable", lambda: count_purgeable(doc))
    result["groups"] = attempt("Model groups", lambda: count_model_groups(doc))

    views = attempt("Views", lambda: all_views(doc))
    if views is not None:
        result["templates"] = attempt(
            "View templates", lambda: count_unused_templates(views))
        result["filters"] = attempt(
            "Filters", lambda: count_unused_filters(doc, views))
        names = attempt("3D views", lambda: get_3d_view_names(views))
        if names is not None:
            result["views3d"] = len(names)
            result["view_names"] = names

    links = attempt("Links", lambda: get_links(doc))
    if links is not None:
        result["links"] = len(links[0]) + len(links[1])
        result["link_names"], result["cad_link_names"] = links

    counts = attempt("Warnings", lambda: count_warnings(doc))
    if counts is not None:
        result["warnings"], result["model_errors"] = counts

    # The extra checks ticked in the dialog (results are stored as x_<name>)
    chosen = result.get("chosen", {})
    for key, label, func in (("levels", "Levels", get_levels),
                             ("grids", "Grids", get_grids),
                             ("coords", "Coordinates", get_coordinates)):
        if chosen.get(key):
            result["x_" + key] = attempt(label, lambda f=func: f(doc, urs))
    for key, label, func in (("info", "Project Information", get_project_info),
                             ("rooms", "Rooms", get_rooms),
                             ("phases", "Phases", get_phase_counts),
                             ("options", "Design options", get_design_options),
                             ("generic", "Generic model families", get_generic_families)):
        if chosen.get(key):
            result["x_" + key] = attempt(label, lambda f=func: f(doc))
    if chosen.get("worksets"):
        if doc.IsWorkshared:
            result["x_worksets"] = attempt("Worksets", lambda: get_worksets(doc))
        else:
            result["x_worksets"] = []
            result["not_workshared"] = True

    result["error"] = "; ".join(errors)


# ---------------------------------------------------------------- files
def normal_path(path):
    return os.path.normcase(os.path.normpath(path))


def find_open_document(path):
    for doc in HOST_APP.app.Documents:
        if doc.PathName and normal_path(doc.PathName) == normal_path(path):
            return doc
    return None


def open_model(path):
    """(document, opened here). A file that is already open is left open."""
    doc = find_open_document(path)
    if doc is not None:
        return doc, False
    options = DB.OpenOptions()
    options.DetachFromCentralOption = \
        DB.DetachFromCentralOption.DetachAndPreserveWorksets
    options.Audit = False
    model_path = DB.ModelPathUtils.ConvertUserVisiblePathToModelPath(path)
    return HOST_APP.app.OpenDocumentFile(model_path, options), True


def check_file(path, chosen=None, urs=None):
    result = {"file": os.path.basename(path),
              "chosen": chosen or {},
              "folder": os.path.dirname(path),
              "sheet_names": [], "view_names": [], "link_names": [], "cad_link_names": []}
    doc = None
    opened_here = False
    try:
        doc, opened_here = open_model(path)
        run_checks(doc, result, urs)
    except Exception as ex:
        result["error"] = "Open error: {}".format(ex)
    finally:
        if opened_here and doc is not None and doc.IsValidObject:
            doc.Close(False)  # never save
    return result


APP_VERSION = "v1.0"

DIALOG_XAML = """
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Model Checker" Width="640" SizeToContent="Height"
        WindowStartupLocation="CenterScreen" ResizeMode="NoResize"
        WindowStyle="None" AllowsTransparency="True" Background="Transparent"
        ShowInTaskbar="False" FontFamily="Segoe UI" FontSize="14"
        Closing="window_closing">
  <Window.Resources>
    <Style x:Key="SecondaryButton" TargetType="Button">
      <Setter Property="Background" Value="#F3F4F6"/>
      <Setter Property="Foreground" Value="#111827"/>
      <Setter Property="BorderBrush" Value="#D1D5DB"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="18,8"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" CornerRadius="8" Background="{TemplateBinding Background}"
                    BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="#E5E7EB"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="bd" Property="Opacity" Value="0.5"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="PrimaryButton" TargetType="Button">
      <Setter Property="Background" Value="#2563EB"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="20,8"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" CornerRadius="8" Background="{TemplateBinding Background}"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="#1D4ED8"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="bd" Property="Opacity" Value="0.45"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="IconButton" TargetType="Button">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Foreground" Value="#6B7280"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border Background="Transparent" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter Property="Foreground" Value="#DC2626"/>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="ToggleSwitch" TargetType="CheckBox">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <Grid Width="42" Height="24">
                <Border x:Name="track" CornerRadius="12" Background="#CBD5E1"/>
                <Ellipse x:Name="thumb" Width="18" Height="18" Fill="White"
                         HorizontalAlignment="Left" Margin="3,0,0,0"/>
              </Grid>
              <ContentPresenter Margin="12,0,0,0" VerticalAlignment="Center"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="track" Property="Background" Value="#2563EB"/>
                <Setter TargetName="thumb" Property="HorizontalAlignment" Value="Right"/>
                <Setter TargetName="thumb" Property="Margin" Value="0,0,3,0"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="RoundProgress" TargetType="ProgressBar">
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ProgressBar">
            <Grid>
              <Border x:Name="PART_Track" CornerRadius="4" Background="#E5E7EB"/>
              <Border x:Name="PART_Indicator" CornerRadius="4"
                      HorizontalAlignment="Left" Background="#2563EB"/>
            </Grid>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Border Margin="18" CornerRadius="14" Background="White"
          BorderBrush="#D9DDE3" BorderThickness="1">
    <Border.Effect>
      <DropShadowEffect BlurRadius="18" ShadowDepth="2" Opacity="0.25"/>
    </Border.Effect>
    <Grid>
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <!-- Title bar -->
      <Border Grid.Row="0" CornerRadius="14,14,0,0" Background="#F5F6F8"
              BorderBrush="#E5E7EB" BorderThickness="0,0,0,1"
              MouseLeftButtonDown="header_drag">
        <Grid Margin="20,14,12,14">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <Path Data="M12,2 L21,7 L21,17 L12,22 L3,17 L3,7 Z M3,7 L12,12 L21,7 M12,12 L12,22"
                Stroke="#1F2937" StrokeThickness="1.6" StrokeLineJoin="Round"
                Width="24" Height="24" Stretch="Uniform"/>
          <StackPanel Grid.Column="1" Orientation="Horizontal" Margin="12,0,0,0"
                      VerticalAlignment="Center">
            <TextBlock Text="Model Checker" FontSize="18"
                       FontWeight="SemiBold" Foreground="#111827"/>
            <TextBlock x:Name="txtVersion" FontSize="13" Foreground="#6B7280"
                       Margin="10,3,0,0" VerticalAlignment="Center"/>
          </StackPanel>
          <Button Grid.Column="2" Content="&#x2715;" FontSize="14"
                  Style="{StaticResource IconButton}" Padding="12,6"
                  ToolTip="Close" Click="close_click"/>
        </Grid>
      </Border>

      <!-- Body -->
      <Grid Grid.Row="1" Margin="26,22,26,24">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Grid.Row="0" Text="Select Models to Check" FontSize="16"
                   FontWeight="SemiBold" Foreground="#111827"/>

        <Grid x:Name="gridSource" Grid.Row="1" Margin="0,12,0,0">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <Border CornerRadius="8" BorderBrush="#D1D5DB" BorderThickness="1"
                  Background="White">
            <Grid>
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="Auto"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <Path Data="M6,2 H14 L19,7 V21 H6 Z M14,2 V7 H19" Stroke="#6B7280"
                    StrokeThickness="1.4" StrokeLineJoin="Round" Width="18"
                    Height="18" Stretch="Uniform" Margin="12,0,0,0"/>
              <TextBox x:Name="txtPath" Grid.Column="1" IsReadOnly="True"
                       BorderThickness="0" Background="Transparent"
                       Padding="8,9" VerticalContentAlignment="Center"
                       Foreground="#111827"/>
              <TextBlock x:Name="hintPath" Grid.Column="1" Text="Select models..."
                         Foreground="#9CA3AF" Margin="13,0,0,0"
                         VerticalAlignment="Center" IsHitTestVisible="False"/>
            </Grid>
          </Border>
          <Button Grid.Column="1" Content="Browse..." Margin="10,0,0,0"
                  Style="{StaticResource SecondaryButton}" Click="browse_click"/>
        </Grid>

        <Border x:Name="pnlSelected" Grid.Row="2" Margin="0,8,0,0"
                Visibility="Collapsed">
          <ScrollViewer MaxHeight="96" VerticalScrollBarVisibility="Auto">
            <StackPanel x:Name="lstSelected"/>
          </ScrollViewer>
        </Border>

        <Border x:Name="pnlChecks" Grid.Row="3" Margin="0,18,0,0" CornerRadius="8"
                BorderBrush="#D1D5DB" BorderThickness="1" Padding="14,10,14,2">
          <StackPanel>
            <Grid Margin="0,0,0,8">
              <TextBlock Text="Check" FontSize="13" FontWeight="SemiBold"
                         Foreground="#111827"/>
              <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <TextBlock Text="Select all" FontSize="11" Foreground="#2563EB"
                           Cursor="Hand" MouseLeftButtonUp="select_all"/>
                <TextBlock Text="Clear" FontSize="11" Foreground="#2563EB"
                           Cursor="Hand" Margin="12,0,0,0"
                           MouseLeftButtonUp="select_none"/>
              </StackPanel>
            </Grid>
            <UniformGrid Columns="2">
              <CheckBox x:Name="chkInfo" Content="Project Information" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkLevels" Content="Levels" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkGrids" Content="Grids" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkCoords" Content="Coordinates" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkRooms" Content="Rooms" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkPhases" Content="Phases" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkOptions" Content="Design options" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkGeneric" Content="Generic model families" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
              <CheckBox x:Name="chkWorksets" Content="Worksets" IsChecked="True" FontSize="12" Margin="0,0,0,8"/>
            </UniformGrid>
            <CheckBox x:Name="chkUrs" FontSize="12" Margin="0,6,0,10"
                      Content="Compare levels, grids and coordinates with URS file"
                      IsChecked="False" Style="{StaticResource ToggleSwitch}"
                      Checked="urs_toggled" Unchecked="urs_toggled"/>
            <Grid x:Name="gridUrs" Margin="0,0,0,10" Visibility="Collapsed">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
              </Grid.ColumnDefinitions>
              <Border CornerRadius="8" BorderBrush="#D1D5DB" BorderThickness="1"
                      Background="White">
                <Grid>
                  <TextBox x:Name="txtUrs" IsReadOnly="True" BorderThickness="0"
                           Background="Transparent" Padding="8,7" FontSize="12"
                           VerticalContentAlignment="Center" Foreground="#111827"/>
                  <TextBlock x:Name="hintUrs" Text="Select URS file..."
                             Foreground="#9CA3AF" FontSize="12" Margin="13,0,0,0"
                             VerticalAlignment="Center" IsHitTestVisible="False"/>
                </Grid>
              </Border>
              <Button Grid.Column="1" Content="Browse..." FontSize="12"
                      Margin="10,0,0,0" Style="{StaticResource SecondaryButton}"
                      Click="urs_click"/>
            </Grid>
            <StackPanel x:Name="pnlUrsBy" Margin="0,0,0,10" Visibility="Collapsed">
              <TextBlock Text="Compare with URS by" FontSize="12"
                         Foreground="#4B5563" Margin="0,0,0,6"/>
              <StackPanel Orientation="Horizontal">
                <RadioButton x:Name="rbShared" GroupName="UrsBy" IsChecked="True"
                             Content="Shared Coordinates" FontSize="12" Margin="0,0,14,0"/>
                <RadioButton x:Name="rbBasePoint" GroupName="UrsBy"
                             Content="Project Base Point" FontSize="12" Margin="0,0,14,0"/>
                <RadioButton x:Name="rbInternal" GroupName="UrsBy"
                             Content="Internal Origin" FontSize="12"/>
              </StackPanel>
            </StackPanel>
          </StackPanel>
        </Border>

        <CheckBox x:Name="chkExcel" Grid.Row="4" Content="Export results to Excel"
                  IsChecked="True" Margin="0,22,0,0"
                  Style="{StaticResource ToggleSwitch}"
                  Checked="excel_toggled" Unchecked="excel_toggled"/>

        <Grid x:Name="gridExcel" Grid.Row="5" Margin="0,12,0,0">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <Border CornerRadius="8" BorderBrush="#D1D5DB" BorderThickness="1"
                  Background="White">
            <Grid>
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="Auto"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <Path Data="M3,6 H10 L12,8 H21 V19 H3 Z" Stroke="#6B7280"
                    StrokeThickness="1.4" StrokeLineJoin="Round" Width="18"
                    Height="18" Stretch="Uniform" Margin="12,0,0,0"/>
              <TextBox x:Name="txtExcel" Grid.Column="1" IsReadOnly="True"
                       BorderThickness="0" Background="Transparent"
                       Padding="8,9" VerticalContentAlignment="Center"
                       Foreground="#111827"/>
              <TextBlock x:Name="hintExcel" Grid.Column="1"
                         Text="Select destination path..." Foreground="#9CA3AF"
                         Margin="13,0,0,0" VerticalAlignment="Center"
                         IsHitTestVisible="False"/>
            </Grid>
          </Border>
          <Button x:Name="btnExcel" Grid.Column="1" Content="Save as..."
                  Margin="10,0,0,0" Style="{StaticResource SecondaryButton}"
                  Click="excel_click"/>
        </Grid>

        <StackPanel x:Name="pnlProgress" Grid.Row="6" Margin="0,22,0,0"
                    Visibility="Hidden">
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBlock x:Name="txtStatus" Foreground="#111827"
                       TextTrimming="CharacterEllipsis"/>
            <TextBlock x:Name="txtPercent" Grid.Column="1" Foreground="#6B7280"
                       Margin="12,0,0,0"/>
          </Grid>
          <ProgressBar x:Name="pbar" Height="8" Minimum="0" Maximum="1"
                       Value="0" Style="{StaticResource RoundProgress}"/>
        </StackPanel>

        <StackPanel Grid.Row="7" Orientation="Horizontal"
                    HorizontalAlignment="Right" Margin="0,22,0,0">
          <Button x:Name="btnCancel" Content="Cancel" IsCancel="True"
                  Margin="0,0,10,0" Style="{StaticResource SecondaryButton}"
                  Click="cancel_click"/>
          <Button x:Name="btnRun" Content="Run check" IsDefault="True"
                  IsEnabled="False" Style="{StaticResource PrimaryButton}"
                  Click="run_click"/>
        </StackPanel>
      </Grid>
    </Grid>
  </Border>
</Window>
"""


def refresh_ui(window):
    """Let the window repaint while Revit is busy between files."""
    window.Dispatcher.Invoke(Action(lambda: None), DispatcherPriority.Background)


CHECK_BOXES = (("info", "chkInfo"), ("levels", "chkLevels"),
               ("grids", "chkGrids"),
               ("coords", "chkCoords"), ("rooms", "chkRooms"),
               ("phases", "chkPhases"), ("options", "chkOptions"),
               ("generic", "chkGeneric"), ("worksets", "chkWorksets"))


class CheckerDialog(forms.WPFWindow):
    """Pick one or more models, choose the Excel file, run with a progress bar."""

    def __init__(self):
        forms.WPFWindow.__init__(self, DIALOG_XAML, literal_string=True)
        self.files = []
        self.excel_path = None
        self.urs_path = None
        self.running = False
        self.cancelled = False
        self.results = []
        self.excel_wanted = False
        self.txtVersion.Text = APP_VERSION

    def update_hints(self):
        """Grey placeholder text while a box is empty."""
        for box, hint in ((self.txtPath, self.hintPath),
                          (self.txtExcel, self.hintExcel),
                          (self.txtUrs, self.hintUrs)):
            hint.Visibility = (Visibility.Collapsed if box.Text
                               else Visibility.Visible)

    def update_run_button(self):
        self.btnRun.IsEnabled = bool(self.files)

    def header_drag(self, sender, args):
        try:
            self.DragMove()
        except Exception:
            pass

    def close_click(self, sender, args):
        self.Close()

    def set_all_checks(self, on):
        for _, name in CHECK_BOXES:
            getattr(self, name).IsChecked = on

    def select_all(self, sender, args):
        self.set_all_checks(True)

    def select_none(self, sender, args):
        self.set_all_checks(False)

    def chosen_checks(self):
        return dict((key, bool(getattr(self, name).IsChecked))
                    for key, name in CHECK_BOXES)

    def urs_toggled(self, sender, args):
        self.gridUrs.Visibility = (Visibility.Visible if self.chkUrs.IsChecked
                                   else Visibility.Collapsed)
        self.pnlUrsBy.Visibility = self.gridUrs.Visibility

    def chosen_urs_by(self):
        if self.rbInternal.IsChecked:
            return BY_INTERNAL
        if self.rbBasePoint.IsChecked:
            return BY_BASE_POINT
        return BY_SHARED

    def choose_urs_path(self):
        picked = forms.pick_file(file_ext="rvt")
        if picked:
            self.urs_path = picked
            self.txtUrs.Text = picked
            self.update_hints()
        return bool(picked)

    def urs_click(self, sender, args):
        self.choose_urs_path()

    def excel_toggled(self, sender, args):
        if self.IsLoaded:
            self.gridExcel.IsEnabled = bool(self.chkExcel.IsChecked)
            self.gridExcel.Opacity = 1.0 if self.chkExcel.IsChecked else 0.5
            self.update_run_button()

    def browse_click(self, sender, args):
        picked = forms.pick_file(file_ext="rvt", multi_file=True)
        if picked:
            known = set(os.path.normcase(path) for path in self.files)
            for path in picked:  # add to the selection, never replace it
                if os.path.normcase(path) not in known:
                    self.files.append(path)
                    known.add(os.path.normcase(path))
        self.refresh_selected()

    def remove_click(self, sender, args):
        if sender.Tag in self.files:
            self.files.remove(sender.Tag)
        self.refresh_selected()

    def make_row(self, path):
        """One selected model: small grey name with a small red x."""
        row = StackPanel()
        row.Orientation = Orientation.Horizontal

        label = TextBlock()
        label.Text = os.path.basename(path)
        label.ToolTip = path
        label.FontSize = 11
        label.Foreground = Brushes.DimGray
        label.VerticalAlignment = VerticalAlignment.Center

        remove = Button()
        remove.Content = "\u00d7"
        remove.ToolTip = "Remove from selection"
        remove.FontSize = 12
        remove.Padding = Thickness(5, 0, 5, 0)
        remove.Margin = Thickness(4, 0, 0, 0)
        remove.BorderThickness = Thickness(0)
        remove.Background = Brushes.Transparent
        remove.Foreground = Brushes.Firebrick
        remove.Cursor = Cursors.Hand
        remove.Tag = path
        remove.Click += self.remove_click

        row.Children.Add(label)
        row.Children.Add(remove)
        return row

    def refresh_selected(self):
        """Rebuild the list of selected models, each with a small x."""
        self.lstSelected.Children.Clear()
        for path in self.files:
            self.lstSelected.Children.Add(self.make_row(path))

        if not self.files:
            self.txtPath.Text = ""
        elif len(self.files) == 1:
            self.txtPath.Text = self.files[0]
        else:
            self.txtPath.Text = "{} models selected".format(len(self.files))
        self.pnlSelected.Visibility = (
            Visibility.Visible if self.files else Visibility.Collapsed)
        self.update_hints()
        self.update_run_button()

    def choose_excel_path(self):
        picked = forms.save_file(file_ext="xlsx", default_name="Model Checker results")
        if picked:
            if not picked.lower().endswith(".xlsx"):
                picked += ".xlsx"
            self.excel_path = picked
            self.txtExcel.Text = picked
            self.update_hints()
        return bool(picked)

    def excel_click(self, sender, args):
        self.choose_excel_path()

    def cancel_click(self, sender, args):
        if self.running:
            self.cancelled = True
            self.btnCancel.IsEnabled = False
            self.txtStatus.Text = "Cancelling after the current model..."
        else:
            self.Close()

    def window_closing(self, sender, args):
        if self.running:  # X pressed mid-run: stop after the current model
            args.Cancel = True
            self.cancelled = True
            self.btnCancel.IsEnabled = False
            self.txtStatus.Text = "Cancelling after the current model..."

    def set_progress(self, done, total, text):
        self.txtStatus.Text = text
        self.txtPercent.Text = "{}%".format(int(100.0 * done / total))
        self.pbar.Value = done
        refresh_ui(self)

    def run_click(self, sender, args):
        files = self.files
        # Comparing with a URS file but none chosen yet: ask now
        if self.chkUrs.IsChecked and not self.urs_path:
            if not self.choose_urs_path():
                return
        # Exporting but no file chosen yet: ask now, before the check starts
        if self.chkExcel.IsChecked and not self.excel_path:
            if not self.choose_excel_path():
                return

        self.excel_wanted = bool(self.chkExcel.IsChecked)
        chosen = self.chosen_checks()
        for control in (self.gridSource, self.pnlSelected, self.pnlChecks,
                        self.chkExcel, self.gridExcel, self.btnRun):
            control.IsEnabled = False
        self.pnlProgress.Visibility = Visibility.Visible
        self.pbar.Maximum = len(files)
        self.running = True

        # The URS file is read once, then every model is compared with it
        urs, urs_info = None, {}
        if self.chkUrs.IsChecked and (chosen["levels"] or chosen["grids"]
                                      or chosen["coords"]):
            urs_info["urs_name"] = os.path.basename(self.urs_path)
            urs_info["urs_by"] = self.chosen_urs_by()
            self.set_progress(0, len(files), "Reading URS file: {}".format(
                urs_info["urs_name"]))
            try:
                urs = read_urs(self.urs_path, urs_info["urs_by"])
            except Exception as ex:
                urs_info["urs_error"] = "{}".format(ex)

        for index, path in enumerate(files):
            if self.cancelled:
                break
            self.set_progress(index, len(files), "Checking {} of {}: {}".format(
                index + 1, len(files), os.path.basename(path)))
            result = check_file(path, chosen, urs)
            result.update(urs_info)
            self.results.append(result)
            self.set_progress(index + 1, len(files), "Checking {} of {}: {}".format(
                index + 1, len(files), os.path.basename(path)))

        self.running = False
        self.Close()


def ask_user():
    """Runs the dialog. Returns (results, excel_path or None)."""
    dialog = CheckerDialog()
    dialog.show_dialog()
    excel_path = dialog.excel_path if dialog.excel_wanted else None
    return dialog.results, excel_path


# ---------------------------------------------------------------- report
def cell_text(value):
    return "-" if value is None or value == "" else "{}".format(value)


def escape(value):
    return (cell_text(value).replace("&", "&amp;")
            .replace("<", "&lt;").replace(">", "&gt;"))


FONT = "font-family:Segoe UI,Arial,sans-serif; "
CELL = FONT + "border:1px solid #cfcfcf; padding:5px 8px; font-size:12px; "
NAVY = "#2d3e50"
# These columns turn red when their number is above zero
RED_KEYS = ("purgeable", "templates", "filters", "warnings")


def esc(value):
    """HTML-escaped text; empty stays empty."""
    text = "" if value is None else "{}".format(value)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


GROUP = ("border:1px solid #cfcfcf; border-radius:8px; "
         "padding:9px 14px; margin-top:12px; ")
SECTION_TOGGLE = ("var l=this.nextElementSibling;"
                  "var open=l.style.display=='none';"
                  "l.style.display=open?'block':'none';"
                  "this.getElementsByTagName('span')[0].innerHTML="
                  "open?'&#9660;':'&#9654;';")
MODEL_TOGGLE = ("var b=this.nextElementSibling;"
                "var open=b.style.display=='none';"
                "b.style.display=open?'block':'none';"
                "this.getElementsByTagName('span')[0].innerHTML="
                "open?'&#9660;':'&#9654;';")
ALL_JS = ("var b=document.getElementsByClassName('mcbody');"
          "var a=document.getElementsByClassName('mcarrow');"
          "for(var i=0;i<b.length;i++){{b[i].style.display='{}';"
          "a[i].innerHTML='{}';}}")
# Collapse all also closes every dropdown inside the models
CLOSE_SECTIONS_JS = ("var s=document.getElementsByClassName('mcsec');"
                     "var t=document.getElementsByClassName('mcsecarrow');"
                     "for(var j=0;j<s.length;j++){s[j].style.display='none';"
                     "t[j].innerHTML='&#9654;';}")


def item_note(item):
    """The grey note of a level or grid row, e.g. Not in URS."""
    return item[3] if len(item) > 3 else ""


def li_html(item, bullets=False):
    """A plain line, a heading (one-item tuple) or a name: value line (two items).

    bullets: headings get a bullet and the lines under them are indented."""
    if bullets:
        if isinstance(item, tuple):
            return ("<li style='margin-top:8px; font-weight:600; color:{}; "
                    "list-style:disc'>{}</li>".format(NAVY, esc(item[0])))
        return ("<li style='font-weight:400; list-style:none; margin-left:14px'>"
                "{}</li>".format(esc(item)))
    if isinstance(item, tuple):
        if len(item) >= 3:  # name, value, errors (red), note (grey, optional)
            remarks = ["<span style='color:#c0392b'>{}</span>".format(esc(e))
                       for e in item[2]]
            if item_note(item):
                remarks.append("<span style='color:#6b7280'>{}</span>".format(
                    esc(item_note(item))))
            return ("<li style='font-weight:400'><b style='color:{}'>{}{}</b>{}{}</li>"
                    .format(NAVY, esc(item[0]), ": " if item[1] else "",
                            esc(item[1]),
                            " - " + " | ".join(remarks) if remarks else ""))
        if len(item) == 1:
            return ("<li style='margin-top:8px; font-weight:600; color:{}'>{}</li>"
                    .format(NAVY, esc(item[0])))
        return ("<li style='font-weight:400'><b style='color:{}'>{}: </b>{}</li>"
                .format(NAVY, esc(item[0]), esc(item[1])))
    return "<li style='font-weight:400'>{}</li>".format(esc(item))


def section_html(title, items, count=None, note="", bullets=False,
                 matches=False, remark=""):
    """A collapsed section: title (count) that opens a list when clicked."""
    if not items:
        extra = (" <span style='font-weight:400; font-size:12px; color:#6b7280'>"
                 "{}</span>".format(esc(note)) if note else "")
        return ("<div style='{}{}font-weight:600'>{} (0){}</div>"
                .format(GROUP, FONT, title, extra))
    if count is None:
        count = len([i for i in items
                     if not (isinstance(i, tuple) and len(i) == 1)])
    lined = any(isinstance(i, tuple) for i in items)
    bad = len([i for i in items
               if isinstance(i, tuple) and len(i) >= 3 and i[2]])
    badge = ""
    if bad:
        badge = (" <span style='font-size:12px; color:#c0392b'>{} {}</span>"
                 .format(bad, "error" if bad == 1 else "errors"))
    if matches:
        badge += (" <span style='font-weight:400; font-size:12px; "
                  "color:#15803d'>Matches URS</span>")
    if remark:
        badge += (" <span style='font-weight:400; font-size:12px; "
                  "color:#6b7280'>{}</span>".format(esc(remark)))
    list_style = "display:none; margin:6px 0 0 0" + (
        "; padding-left:34px" if bullets
        else "; list-style:none; padding-left:22px" if lined else "")
    return ("<div style='{}{}'>"
            "<div onclick=\"{}\" style='cursor:pointer; font-weight:600'>"
            "<span class='mcsecarrow'>&#9654;</span> {} ({}){}</div>"
            "<ul class='mcsec' style='{}'>{}</ul></div>".format(
                GROUP, FONT, SECTION_TOGGLE, title, count, badge, list_style,
                "".join(li_html(i, bullets) for i in items)))


def section_list(r):
    """The sections of one model, in the order shown: (title, items, options)."""
    chosen = r.get("chosen", {})

    def picked(key):
        return chosen.get(key) and r.get("x_" + key) is not None

    out = []
    if picked("info"):
        out.append(("Project Information", r["x_info"], {}))
    out.append(("Sheets", r["sheet_names"], {}))
    out.append(("3D views", r["view_names"], {}))
    out.append(("Revit links", r["link_names"], {}))
    out.append(("CAD links", r["cad_link_names"], {}))
    for key, title in (("levels", "Levels"), ("grids", "Grids"),
                       ("coords", "Coordinates")):
        if picked(key):
            found = r["x_" + key]
            out.append((title, found["rows"], {"count": found["count"],
                                               "matches": found["matches"],
                                               "remark": found.get("remark", "")}))
    if picked("rooms"):
        out.append(("Rooms", r["x_rooms"], {"bullets": True}))
    if picked("phases"):
        out.append(("Model Elements in phase", r["x_phases"], {}))
    if picked("options"):
        out.append(("Design options", r["x_options"], {}))
    if picked("generic"):
        out.append(("Generic model families", r["x_generic"], {}))
    if picked("worksets"):
        out.append(("Worksets & count of elements", r["x_worksets"], {
            "note": "Model is not workshared" if r.get("not_workshared") else ""}))
    return out


def model_sections(r):
    """All the sections of one model as HTML."""
    return "".join(section_html(esc(title), items, **options)
                   for title, items, options in section_list(r))


def print_blocks(output, results):
    """One folded box per model; click the name to open it."""
    first = results[0]
    if first.get("urs_error"):
        output.print_html(
            "<div style='{}margin:14px 0 0 0; font-size:12px; color:#c0392b'>"
            "<b>Could not read the URS file, nothing was compared with it:</b> "
            "{} ({})</div>".format(FONT, esc(first["urs_error"]),
                                   esc(first["urs_name"])))
    elif first.get("urs_name"):
        output.print_html(
            "<div style='{}margin:14px 0 0 0; font-size:12px; color:#6b7280'>"
            "{}</div>".format(FONT, esc(urs_line(results))))
    output.print_html(
        "<div style='{}margin:14px 0 0 0; font-size:12px; color:#2563eb'>"
        "<span onclick=\"{}\" style='cursor:pointer; margin-right:14px'>"
        "Expand all</span><span onclick=\"{}\" style='cursor:pointer'>"
        "Collapse all</span></div>".format(
            FONT, ALL_JS.format("block", "&#9660;"),
            ALL_JS.format("none", "&#9654;") + CLOSE_SECTIONS_JS))
    for r in results:
        note = ""
        if r.get("error"):
            note = ("<p style='color:#c0392b'><b>Could not check "
                    "everything:</b> {}</p>".format(esc(r["error"])))
        output.print_html(
            "<div style='{}border:2px solid {}; padding:14px 20px 18px; "
            "margin:18px 0 0 0'>"
            "<div onclick=\"{}\" style='display:table; width:100%; "
            "cursor:pointer'>"
            "<div style='display:table-cell; width:1%; white-space:nowrap; "
            "vertical-align:top'><div style='display:inline-block; "
            "padding:4px 10px; background:#e5e7eb; font-size:13px; "
            "font-weight:600; color:{}'><span class='mcarrow' "
            "style='display:inline-block; width:14px; font-size:11px'>&#9654;"
            "</span>{}</div></div>"
            "<div style='display:table-cell; vertical-align:top; "
            "padding:6px 0 0 12px; font-size:12px; color:#6b7280'>{}</div>"
            "</div>{}<div class='mcbody' style='display:none'>{}</div></div>"
            .format(FONT, NAVY, MODEL_TOGGLE, NAVY, esc(r["file"]),
                    # long paths wrap after a backslash, lined up under the path
                    esc(r.get("folder")).replace("\\", "\\<wbr>")
                    if r.get("folder") else "",
                    note, model_sections(r)))


def show_report(output, results, button_id=None):
    output.print_html(
        "<h1 style=\"{}font-size:24px; font-weight:600; color:{}; "
        "margin:0 0 16px 0\">Model Checker</h1>".format(FONT, NAVY))

    head = "".join(
        "<th style='{}background:{}; color:#fff; font-weight:600; "
        "text-align:center; vertical-align:middle'>{}</th>".format(CELL, NAVY, title)
        for _, title in COLUMNS)
    rows = ""
    for index, r in enumerate(results):
        fill = "background:#f2f2f2; " if index % 2 else ""
        cells = ""
        for key, _ in COLUMNS:
            value = r.get(key)
            align = "left" if key == "file" else "center"
            one_line = "white-space:nowrap; " if key == "file" else ""
            red = ""
            if (key in RED_KEYS and isinstance(value, int)
                    and not isinstance(value, bool) and value > 0):
                red = "color:#c0392b; font-weight:600; "
            cells += ("<td style='{}{}{}{}text-align:{}; vertical-align:middle'>{}</td>"
                      .format(CELL, fill, red, one_line, align, escape(value)))
        rows += "<tr>{}</tr>".format(cells)
    output.print_html(
        "<table style='border-collapse:collapse; border:1px solid #cfcfcf'>"
        "<tr>{}</tr>{}</table>".format(head, rows))

    if button_id:
        output.print_html(export_button_html(button_id))
    print_blocks(output, results)


XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")


def xml_text(value):
    text = XML_BAD.sub("", "{}".format(value))
    return (text.replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def column_letter(index):
    letters = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def sheet_xml(rows):
    """One worksheet: bold header row, frozen, filtered, auto column width."""
    widths = [8] * len(rows[0])
    body = []
    for r_index, row in enumerate(rows):
        cells = []
        for c_index, value in enumerate(row):
            ref = "{}{}".format(column_letter(c_index), r_index + 1)
            if value is None or value == "":
                continue
            text = "{}".format(value)
            widths[c_index] = max(widths[c_index], min(len(text) + 2, 60))
            if r_index == 0:
                style = ' s="1"'
            elif text == "YES":
                style = ' s="2"'
            else:
                style = ""
            if isinstance(value, int) and not isinstance(value, bool):
                cells.append('<c r="{}"{}><v>{}</v></c>'.format(ref, style, value))
            else:
                cells.append('<c r="{}"{} t="inlineStr"><is><t>{}</t></is></c>'
                             .format(ref, style, xml_text(text)))
        body.append('<row r="{}">{}</row>'.format(r_index + 1, "".join(cells)))
    cols = "".join('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>'
                   .format(i + 1, w) for i, w in enumerate(widths))
    last = "{}{}".format(column_letter(len(widths) - 1), len(rows))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" '
        'topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView>'
        '</sheetViews><cols>{}</cols><sheetData>{}</sheetData>'
        '<autoFilter ref="A1:{}"/></worksheet>'.format(cols, "".join(body), last))


STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="9"><font><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
    # 2 title, 3 bold red, 4 small grey, 5 model name, 6 bold navy, 7 red, 8 folder
    '<font><b/><sz val="16"/><color rgb="FF2D3E50"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><color rgb="FFC0392B"/><name val="Calibri"/></font>'
    '<font><sz val="10"/><color rgb="FF6B7280"/><name val="Calibri"/></font>'
    '<font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><color rgb="FF2D3E50"/><name val="Calibri"/></font>'
    '<font><sz val="11"/><color rgb="FFC0392B"/><name val="Calibri"/></font>'
    '<font><sz val="10"/><color rgb="FFD1D5DB"/><name val="Calibri"/></font></fonts>'
    '<fills count="7"><fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF2D3E50"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF8CBAD"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFE5E7EB"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill></fills>'
    '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>'
    '<border><left style="thin"><color rgb="FFCFCFCF"/></left><right style="thin"><color rgb="FFCFCFCF"/></right>'
    '<top style="thin"><color rgb="FFCFCFCF"/></top><bottom style="thin"><color rgb="FFCFCFCF"/></bottom><diagonal/></border>'
    '<border><left/><right/><top/><bottom style="thin"><color rgb="FFCFCFCF"/></bottom><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="26">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>'
    # styles of the Results sheet, see X_TITLE and below
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>'
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>'
    '<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>'
    '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="5" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="8" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="6" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" indent="1"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" indent="3"/></xf>'
    '<xf numFmtId="0" fontId="6" fillId="0" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" indent="3"/></xf>'
    '<xf numFmtId="0" fontId="7" fillId="0" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" indent="1"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" indent="5"/></xf>'
    '<xf numFmtId="0" fontId="7" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>'
    '<xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>'
    '<xf numFmtId="0" fontId="7" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="6" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>'
    '</cellXfs></styleSheet>')


def write_xlsx(path, sheets):
    """Write a plain .xlsx (no Excel needed). sheets = [(name, rows), ...]
    where rows can also be ready-made worksheet XML."""
    n = len(sheets)
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + "".join('<Override PartName="/xl/worksheets/sheet{}.xml" ContentType='
                  '"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                  .format(i + 1) for i in range(n))
        + '</Types>')
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        + "".join('<sheet name="{}" sheetId="{}" r:id="rId{}"/>'
                  .format(xml_text(name), i + 1, i + 1)
                  for i, (name, _) in enumerate(sheets))
        + '</sheets></workbook>')
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join('<Relationship Id="rId{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{}.xml"/>'
                  .format(i + 1, i + 1) for i in range(n))
        + '<Relationship Id="rId{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
          .format(n + 1)
        + '</Relationships>')

    archive = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    try:
        parts = [("[Content_Types].xml", content_types),
                 ("_rels/.rels", root_rels),
                 ("xl/workbook.xml", workbook),
                 ("xl/_rels/workbook.xml.rels", workbook_rels),
                 ("xl/styles.xml", STYLES_XML)]
        for i, (_, rows) in enumerate(sheets):
            parts.append(("xl/worksheets/sheet{}.xml".format(i + 1), rows if not isinstance(rows, list) else sheet_xml(rows)))
        for name, data in parts:
            archive.writestr(name, data.encode("utf-8"))
    finally:
        archive.close()


def export_excel(results, path):
    summary = [[title for _, title in COLUMNS]]
    for r in results:
        summary.append([r.get(key) for key, _ in COLUMNS])

    details = [["File", "Type", "Name"]]
    for r in results:
        for name in r["sheet_names"]:
            details.append([r["file"], "Sheet", name])
        for name in r["view_names"]:
            details.append([r["file"], "3D view", name])
        for name in r["link_names"]:
            details.append([r["file"], "Revit link", name])
        for name in r["cad_link_names"]:
            details.append([r["file"], "CAD link", name])

    try:
        write_xlsx(path, [("Summary", summary), ("Sheets, views and links", details)])
    except IOError as ex:
        forms.alert("Could not save the file (is it open in Excel?)\n{}".format(ex))
        return
    if forms.alert("Saved to:\n{}\n\nOpen it now?".format(path),
                   yes=True, no=True):
        os.startfile(path)


# ---------------------------------------------------------------- export button
EXPORT_FORMATS = (("xlsx", "Excel workbook (.xlsx)"), ("csv", "CSV (.csv)"),
                  ("html", "Web page (.html)"), ("txt", "Text file (.txt)"),
                  ("json", "JSON data (.json)"))
EXPORT_CHANNEL = "modelchecker-export"
KEEP_ALIVE = []  # event handlers must outlive the script

# Opens or closes the format list; the next click anywhere closes it
MENU_TOGGLE = ("var m=this.nextElementSibling;"
               "if(m.style.display=='none'){{m.style.display='block';"
               "setTimeout(function(){{document.onclick=function(){{"
               "m.style.display='none';document.onclick=null;}};}},0);}}"
               "else{{m.style.display='none';}}")
# Newer pyRevit (Edge window): the page sends the choice to the script.
# In the older window this does nothing and the script listens for the click.
MENU_PICK = ("if(window.chrome&amp;&amp;window.chrome.webview){{"
             "window.chrome.webview.postMessage("
             "{{channel:'{}',id:'{}',format:'{}'}});}}")


def export_button_html(button_id):
    """Export results button with its list of formats (no links: a link would
    make the results window try to open a page)."""
    items = "".join(
        "<div id='{0}-{1}' onclick=\"{2}\" style='padding:8px 10px; "
        "cursor:pointer; color:#1f2937'>{3}</div>".format(
            button_id, ext, MENU_PICK.format(EXPORT_CHANNEL, button_id, ext), label)
        for ext, label in EXPORT_FORMATS)
    return ("<div style='{}position:relative; margin:14px 0 0 0; font-size:12px'>"
            "<span onclick=\"{}\" style='display:inline-block; padding:8px 16px; "
            "background:{}; color:#fff; font-weight:600; border-radius:6px; "
            "cursor:pointer'>Export results &#9662;</span>"
            "<div style='display:none; position:absolute; left:0; top:36px; "
            "z-index:50; width:230px; background:#fff; border:1px solid #bbb; "
            "border-radius:6px; padding:4px'>{}</div></div>".format(
                FONT, MENU_TOGGLE.format(), NAVY, items))


def flat_rows(r):
    """Everything in one model's box: [section, group, name, value, error, note]."""
    rows = []
    for title, items, options in section_list(r):
        group = ""
        if not items and options.get("note"):
            rows.append([title, "", options["note"], "", "", ""])
        for item in items:
            if not isinstance(item, tuple):
                rows.append([title, group, item, "", "", ""])
            elif len(item) == 1:  # a heading: "Unplaced (2)" -> "Unplaced"
                group = re.sub(r" \([0-9,]+\)$", "", item[0])
            elif len(item) == 2:
                rows.append([title, group, item[0], item[1], "", ""])
            else:
                rows.append([title, group, item[0], item[1],
                             " | ".join(item[2]), item_note(item)])
    return rows


def urs_line(results):
    first = results[0]
    if first.get("urs_error"):
        return "Could not read the URS file, nothing was compared with it: {} ({})".format(
            first["urs_error"], first["urs_name"])
    if first.get("urs_name"):
        return "Compared with URS file: {} (by {})".format(
            first["urs_name"], first.get("urs_by", BY_SHARED))
    return ""


def save_text(path, text, bom=False):
    data = text.encode("utf-8")
    handle = open(path, "wb")
    try:
        if bom:  # so Excel reads accents and symbols correctly
            handle.write(b"\xef\xbb\xbf")
        handle.write(data)
    finally:
        handle.close()


# Cell styles in STYLES_XML used by the Results sheet
(X_TITLE, X_HEAD, X_LEFT, X_MID, X_RED, X_LEFT2, X_MID2, X_RED2, X_GREY, X_MODEL,
 X_FOLDER, X_SECTION, X_ITEM, X_GROUP, X_PROBLEM, X_SUBITEM, X_ERROR, X_NOTE,
 X_DIFF, X_ERROR_MID, X_NOTE_MID, X_DIFF_MID, X_STRIP) = range(3, 26)


def rich_cell(ref, style, runs):
    """A cell with several text colours. runs = [(text, colour, bold), ...]"""
    body = "".join(
        '<r><rPr>{}<sz val="11"/><color rgb="FF{}"/><rFont val="Calibri"/></rPr>'
        '<t xml:space="preserve">{}</t></r>'.format(
            "<b/>" if bold else "", colour, xml_text(text))
        for text, colour, bold in runs if text)
    return '<c r="{}" s="{}" t="inlineStr"><is>{}</is></c>'.format(ref, style, body)


def plain_cell(ref, style, value):
    if value is None or value == "":
        return '<c r="{}" s="{}"/>'.format(ref, style)
    if isinstance(value, int) and not isinstance(value, bool):
        return '<c r="{}" s="{}"><v>{}</v></c>'.format(ref, style, value)
    return ('<c r="{}" s="{}" t="inlineStr"><is><t xml:space="preserve">{}</t></is></c>'
            .format(ref, style, xml_text(value)))


def item_runs(item):
    """One line of a section, coloured as on the results page."""
    black, navy, red, grey = "1F2937", "2D3E50", "C0392B", "6B7280"
    if not isinstance(item, tuple):
        return [(item, black, False)]
    runs = [(item[0] + (": " if item[1] else ""), navy, True), (item[1], black, False)]
    remarks = [(e, red, False) for e in item[2]] if len(item) >= 3 else []
    if item_note(item):
        remarks.append((item_note(item), grey, False))
    for index, remark in enumerate(remarks):
        runs += [(" | " if index else " - ", black, False), remark]
    return runs


class SheetRows(object):
    """Builds worksheet XML row by row."""

    def __init__(self):
        self.rows = []

    def add(self, cells=(), level=0, hidden=False, height=None, collapsed=False):
        """cells = [(column, style, value or list of coloured runs), ...]"""
        number = len(self.rows) + 1
        parts = []
        for column, style, value in cells:
            ref = "{}{}".format(column_letter(column), number)
            build = rich_cell if isinstance(value, list) else plain_cell
            parts.append(build(ref, style, value))
        self.rows.append('<row r="{}"{}{}{}{}>{}</row>'.format(
            number,
            ' outlineLevel="{}"'.format(level) if level else "",
            ' hidden="1"' if hidden else "",
            ' collapsed="1"' if collapsed else "",
            ' ht="{}" customHeight="1"'.format(height) if height else "",
            "".join(parts)))
        return number

    def xml(self, widths, freeze=None, filter_ref=None, fold=False):
        """freeze = (columns, rows) that stay in view while scrolling."""
        cols = "".join('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>'
                       .format(i + 1, w) for i, w in enumerate(widths))
        pane = ""
        if freeze:
            pane = ('<pane {}ySplit="{}" topLeftCell="{}{}" activePane="{}" '
                    'state="frozen"/>'.format(
                        'xSplit="{}" '.format(freeze[0]) if freeze[0] else "",
                        freeze[1], column_letter(freeze[0]), freeze[1] + 1,
                        "bottomRight" if freeze[0] else "bottomLeft"))
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetPr><outlinePr summaryBelow="0"/><pageSetUpPr fitToPage="1"/></sheetPr>'
            '<sheetViews><sheetView showGridLines="0" workbookViewId="0">{}</sheetView>'
            '</sheetViews><sheetFormatPr defaultRowHeight="15"{}/>'
            '<cols>{}</cols><sheetData>{}</sheetData>{}'
            '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>'
            '</worksheet>'.format(
                pane, ' outlineLevelRow="2"' if fold else "", cols,
                "".join(self.rows),
                '<autoFilter ref="{}"/>'.format(filter_ref) if filter_ref else ""))


def text_width(values, low, high):
    return min(max([len("{}".format(v or "")) for v in values] + [low]) + 2, high)


def model_issues(r):
    """What needs attention in one model: [type, section, item, value, problem].

    Error = breaks a rule; Check = someone should look at it."""
    errors, checks = [], []
    if r.get("error"):
        errors.append(["Error", "Model", r["file"], "", "Could not check: {}".format(
            r["error"])])
    if r.get("blank") == "YES":
        checks.append(["Check", "Model", r["file"], "", "Blank or almost empty"])
    for section, group, name, value, problem, note in flat_rows(r):
        item = "{} {}".format(group, name) if section == "Coordinates" else name
        for text in problem.split(" | ") if problem else []:
            errors.append(["Error", section, item, value, text])
        if note and not note.startswith("Measured:"):  # that one explains an error
            checks.append(["Check", section, item, value, note])
    if r.get("chosen", {}).get("rooms"):
        for heading in r.get("x_rooms") or []:
            if isinstance(heading, tuple):
                checks.append(["Check", "Rooms", heading[0], "",
                               "Rooms to place, enclose or delete"])
    for key, title in COLUMNS:
        value = r.get(key)
        if (key in RED_KEYS + ("model_errors",) and isinstance(value, int)
                and not isinstance(value, bool) and value > 0):
            checks.append(["Check", "Summary", title, value, "Review in Revit"])
    return errors + checks


def summary_sheet(results):
    """The table from the results page, with the number of errors in front."""
    sheet = SheetRows()
    titles = [title for _, title in COLUMNS]
    heads = [titles[0], "To fix"] + titles[1:] + ["Folder"]
    sheet.add([(0, X_TITLE, "Model Checker")], height=26)
    sheet.add([(0, X_GREY, urs_line(results) or "Not compared with a URS file")])
    sheet.add()
    sheet.add([(c, X_HEAD, title) for c, title in enumerate(heads)], height=34)
    for index, r in enumerate(results):
        left, mid, red = ((X_LEFT2, X_MID2, X_RED2) if index % 2
                          else (X_LEFT, X_MID, X_RED))
        fix = len([i for i in model_issues(r) if i[0] == "Error"])
        cells = [(0, left, r["file"]), (1, red if fix else mid, fix)]
        for c, (key, _) in enumerate(COLUMNS[1:]):
            value = r.get(key)
            flagged = (key in RED_KEYS and isinstance(value, int)
                       and not isinstance(value, bool) and value > 0)
            cells.append((c + 2, red if flagged else mid,
                          "-" if value is None or value == "" else value))
        cells.append((len(heads) - 1, left, r.get("folder")))
        sheet.add(cells)
    return sheet.xml([text_width([r["file"] for r in results], 28, 60), 9]
                     + [12] * (len(COLUMNS) - 1)
                     + [text_width([r.get("folder") for r in results], 20, 90)],
                     freeze=(1, 4))


def issues_sheet(results):
    """One row per problem, all models together, ready to filter."""
    sheet = SheetRows()
    heads = ["File", "Type", "Section", "Item", "Value", "Problem"]
    sheet.add([(c, X_HEAD, title) for c, title in enumerate(heads)], height=22)
    rows = [[r["file"]] + issue for r in results for issue in model_issues(r)]
    for row in rows:
        red = row[1] == "Error"
        sheet.add([(0, X_LEFT, row[0]), (1, X_ERROR if red else X_NOTE, row[1]),
                   (2, X_LEFT, row[2]), (3, X_LEFT, row[3]), (4, X_LEFT, row[4]),
                   (5, X_ERROR if red else X_LEFT, row[5])])
    if not rows:
        sheet.add([(0, X_LEFT, "Nothing to fix")])
    return sheet.xml([text_width([row[0] for row in rows], 28, 60), 9,
                      text_width([row[2] for row in rows], 14, 30),
                      text_width([row[3] for row in rows], 20, 60),
                      text_width([row[4] for row in rows], 10, 30),
                      text_width([row[5] for row in rows], 30, 100)],
                     freeze=(0, 1), filter_ref="A1:F{}".format(len(sheet.rows)))


# Sections that make sense side by side; True: a different value is highlighted
COMPARED = {"Project Information": True, "Levels": True, "Grids": False,
            "Coordinates": True, "Revit links": False, "CAD links": False,
            "Model Elements in phase": False, "Design options": False,
            "Generic model families": False, "Worksets & count of elements": False}


def compare_rows(results):
    """[(section, [(name, [cell or None per model]), ...]), ...]
    where a cell is (value, problem, note)."""
    order, table = [], {}
    for index, r in enumerate(results):
        seen = {}
        for section, group, name, value, problem, note in flat_rows(r):
            if section not in COMPARED or note.startswith("Model is not"):
                continue
            label = "{} {}".format(group, name) if group else name
            if not value and not problem:  # "Bench (12)" -> Bench, 12
                match = re.match(r"^(.*) \(([^()]*)\)$", name)
                if match and section != "Project Information":
                    label, value = match.group(1), match.group(2)
            missing = "missing in this model" in problem
            if section in ("Levels", "Grids", "Design options") and not value:
                value = "Missing" if missing else "Yes"
            seen[(section, label)] = seen.get((section, label), 0) + 1
            key = (section, label.lower(), seen[(section, label)])
            if key not in table:
                table[key] = (label, [None] * len(results))
                order.append(key)
            table[key][1][index] = (value, problem, note)
    sections = []
    for section in ("Project Information", "Levels", "Grids", "Coordinates",
                    "Revit links", "CAD links", "Model Elements in phase",
                    "Design options", "Generic model families",
                    "Worksets & count of elements"):
        rows = [table[key] for key in order if key[0] == section]
        # a parameter that is empty in every model only adds clutter
        rows = [row for row in rows if any(cell and (cell[0] or cell[1])
                                           for cell in row[1])]
        if rows:
            sections.append((section, rows))
    return sections


def compare_sheet(results):
    """Models side by side: one column per model."""
    sheet = SheetRows()
    last = len(results)
    sheet.add([(0, X_GREY, [("Red", "C0392B", True), (" = error    ", "6B7280", False),
                            ("Yellow", "9A7B00", True),
                            (" = models have different values    - = not in that model",
                             "6B7280", False)])])
    sheet.add([(0, X_HEAD, "Item")] + [(c + 1, X_HEAD, r["file"])
                                       for c, r in enumerate(results)], height=34)
    for section, rows in compare_rows(results):
        sheet.add([(0, X_STRIP, section)]
                  + [(c, X_STRIP, "") for c in range(1, last + 1)])
        for label, cells in rows:
            values = set(cell[0] for cell in cells if cell)
            differs = COMPARED[section] and len(values) > 1
            line = [(0, X_LEFT, label)]
            for c, cell in enumerate(cells):
                if cell is None:
                    line.append((c + 1, X_NOTE_MID, "-"))
                elif cell[1]:
                    line.append((c + 1, X_ERROR_MID, "{} ({})".format(
                        cell[0], cell[1]) if cell[0] != "Missing" else "Missing"))
                else:
                    line.append((c + 1, X_DIFF_MID if differs else X_MID,
                                 cell[0] or "(empty)"))
            sheet.add(line)
    return sheet.xml([42] + [34] * last, freeze=(1, 2))


def full_sheet(results):
    """Everything per model, with sections that fold with + and - at the left."""
    sheet = SheetRows()
    last = 11
    sheet.add([(0, X_GREY, "Click + in the left margin to open a section, or 1 2 3 "
                           "at the top left to open or close them all.")])
    for r in results:
        sheet.add()
        sheet.add([(0, X_MODEL, r["file"]), (1, X_FOLDER, r.get("folder"))]
                  + [(c, X_MODEL, "") for c in range(2, last + 1)], height=22)
        if r.get("error"):
            sheet.add([(0, X_PROBLEM, "Could not check everything: {}".format(
                r["error"]))], level=1)
        for title, items, options in section_list(r):
            count = options.get("count")
            if count is None:
                count = len([i for i in items
                             if not (isinstance(i, tuple) and len(i) == 1)])
            runs = [("{} ({})".format(title, count), "2D3E50", True)]
            bad = len([i for i in items
                       if isinstance(i, tuple) and len(i) >= 3 and i[2]])
            if bad:
                runs.append(("   {} {}".format(bad, "error" if bad == 1 else "errors"),
                             "C0392B", True))
            if options.get("matches"):
                runs.append(("   Matches URS", "15803D", False))
            for extra in (options.get("remark"), None if items else options.get("note")):
                if extra:
                    runs.append(("   " + extra, "6B7280", False))
            sheet.add([(0, X_SECTION, runs)]
                      + [(c, X_SECTION, "") for c in range(1, last + 1)],
                      level=1, collapsed=bool(items))
            grouped = False
            for item in items:
                if isinstance(item, tuple) and len(item) == 1:
                    grouped = True
                    sheet.add([(0, X_GROUP, item[0])], level=2, hidden=True)
                else:
                    sheet.add([(0, X_SUBITEM if grouped else X_ITEM, item_runs(item))],
                              level=2, hidden=True)
    return sheet.xml([text_width([r["file"] for r in results], 34, 60)] + [13] * last,
                     freeze=(0, 1), fold=True)


def save_xlsx(path, results):
    """Summary, what to fix, models side by side, then everything."""
    sheets = [("Summary", summary_sheet(results)), ("To fix", issues_sheet(results))]
    if len(results) > 1:
        sheets.append(("Compare models", compare_sheet(results)))
    sheets.append(("Full results", full_sheet(results)))
    write_xlsx(path, sheets)


def csv_cell(value):
    text = "" if value is None else "{}".format(value)
    if any(mark in text for mark in ',"\r\n'):
        text = '"{}"'.format(text.replace('"', '""'))
    return text


def save_csv(path, results):
    rows = [["File", "Folder", "Section", "Group", "Name", "Value", "Error", "Note"]]
    for r in results:
        start = [r["file"], r.get("folder")]
        rows.extend(start + ["Summary", "", title, r.get(key), "", ""]
                    for key, title in COLUMNS if key != "file")
        if r.get("error"):
            rows.append(start + ["Could not check", "", "", "", r["error"], ""])
        rows.extend(start + row for row in flat_rows(r))
    save_text(path, "".join(",".join(csv_cell(cell) for cell in row) + "\r\n"
                            for row in rows), bom=True)


class HtmlPage(object):
    """Collects the report instead of showing it, to save it as a web page."""

    def __init__(self):
        self.parts = []

    def print_html(self, html):
        self.parts.append(html)


def save_html(path, results):
    page = HtmlPage()
    show_report(page, results)
    save_text(path, "<!DOCTYPE html><html><head><meta charset='utf-8'>"
                    "<title>Model Checker</title></head>"
                    "<body style='margin:24px'>{}</body></html>".format(
                        "\n".join(page.parts)))


def save_txt(path, results):
    lines = ["Model Checker"]
    if urs_line(results):
        lines.append(urs_line(results))
    for r in results:
        lines += ["", "=" * 60, r["file"]]
        if r.get("folder"):
            lines.append(r["folder"])
        if r.get("error"):
            lines.append("Could not check everything: {}".format(r["error"]))
        lines.append("")
        lines.extend("{}: {}".format(title, cell_text(r.get(key)))
                     for key, title in COLUMNS if key != "file")
        for title, items, options in section_list(r):
            count = options.get("count")
            if count is None:
                count = len([i for i in items
                             if not (isinstance(i, tuple) and len(i) == 1)])
            lines += ["", "{} ({}){}".format(
                title, count,
                " - {}".format(options["note"]) if options.get("note") else "")]
            for item in items:
                if not isinstance(item, tuple):
                    lines.append("    {}".format(item))
                elif len(item) == 1:
                    lines.append("  {}".format(item[0]))
                else:
                    text = item[0] + (": {}".format(item[1]) if item[1] else "")
                    if len(item) >= 3:
                        remarks = list(item[2])
                        if item_note(item):
                            remarks.append(item_note(item))
                        if remarks:
                            text += " - " + " | ".join(remarks)
                    lines.append("    {}".format(text))
    save_text(path, "\r\n".join(lines) + "\r\n", bom=True)


def save_json(path, results):
    data = []
    for r in results:
        data.append({
            "file": r["file"], "folder": r.get("folder"),
            "could_not_check": r.get("error") or "",
            "summary": dict((title, r.get(key)) for key, title in COLUMNS
                            if key != "file"),
            "details": [dict(zip(("section", "group", "name", "value", "error",
                                  "note"),
                                 row)) for row in flat_rows(r)]})
    save_text(path, json.dumps({"urs": urs_line(results), "models": data},
                               indent=2, sort_keys=True))


SAVERS = {"xlsx": save_xlsx, "csv": save_csv, "html": save_html,
          "txt": save_txt, "json": save_json}


def export_results(ext, results):
    """Ask where to save, then save everything on the results page."""
    try:
        path = forms.save_file(file_ext=ext, default_name="Model Checker results")
        if not path:
            return
        if not path.lower().endswith("." + ext):
            path += "." + ext
        try:
            SAVERS[ext](path, results)
        except (IOError, OSError) as ex:
            forms.alert("Could not save the file (is it open in another "
                        "program?)\n{}".format(ex))
            return
        if forms.alert("Saved to:\n{}\n\nOpen it now?".format(path),
                       yes=True, no=True):
            os.startfile(path)
    except Exception as ex:  # an error here must never reach Revit
        forms.alert("The export did not finish.\n{}".format(ex))


def export_mode(output):
    """How this pyRevit's results window can pass a click to the script."""
    try:
        if output.supports_messages:
            return "messages"
    except Exception:
        pass
    try:
        if output.renderer.Document is not None:
            return "browser"
    except Exception:
        pass
    return "bar"


def connect_messages(output, button_id, results):
    def picked(message):
        ext = message.get("format")
        if message.get("id") == button_id and ext in SAVERS:
            export_results(ext, results)
    KEEP_ALIVE.append(picked)
    return output.on_message(picked, channel=EXPORT_CHANNEL)


def connect_browser(output, button_id, results):
    document = output.renderer.Document
    dispatcher = output.window.Dispatcher
    for ext, _ in EXPORT_FORMATS:
        element = document.GetElementById("{}-{}".format(button_id, ext))
        if element is None:
            return False

        def clicked(sender, args, ext=ext):
            # let the page finish its click before a window opens on top
            action = Action(lambda: export_results(ext, results))
            dispatcher.BeginInvoke(DispatcherPriority.Background, action)

        element.Click += clicked
        KEEP_ALIVE.append((element, clicked))
    return True


def add_export_bar(output, results):
    """Fallback: ordinary buttons in a bar at the bottom of the window."""
    grid = output.window.Content
    row = RowDefinition()
    row.Height = GridLength.Auto
    grid.RowDefinitions.Add(row)
    bar = StackPanel()
    bar.Orientation = Orientation.Horizontal
    bar.Margin = Thickness(12, 8, 12, 8)
    label = TextBlock()
    label.Text = "Export results:"
    label.VerticalAlignment = VerticalAlignment.Center
    bar.Children.Add(label)
    for ext, title in EXPORT_FORMATS:
        def clicked(sender, args, ext=ext):
            export_results(ext, results)

        button = Button()
        button.Content = title
        button.Margin = Thickness(8, 0, 0, 0)
        button.Padding = Thickness(8, 3, 8, 3)
        button.Click += clicked
        bar.Children.Add(button)
        KEEP_ALIVE.append(clicked)
    Grid.SetRow(bar, grid.RowDefinitions.Count - 1)
    grid.Children.Add(bar)


def connect_export(output, mode, button_id, results):
    connected = False
    try:
        if mode == "messages":
            connected = connect_messages(output, button_id, results)
        elif mode == "browser":
            connected = connect_browser(output, button_id, results)
    except Exception:
        pass
    if not connected:
        try:
            add_export_bar(output, results)
        except Exception:
            pass  # the report itself matters more than the button


# ---------------------------------------------------------------- main
def bring_to_front(output):
    """Raise the output window above Revit (it can open behind it)."""
    try:
        output.show()
        window = output.window
        window.WindowState = type(window.WindowState).Normal  # un-minimise
        window.TopMost = True    # toggling TopMost gets past Windows'
        window.Activate()        # rule against windows stealing focus
        window.TopMost = False
    except Exception:
        pass  # purely cosmetic, never stop the report for it


def main():
    results, excel_path = ask_user()
    if not results:
        return
    output = script.get_output()
    mode = export_mode(output)
    button_id = "mcexport{}".format(int(time.time()))
    show_report(output, results, button_id if mode != "bar" else None)
    bring_to_front(output)
    connect_export(output, mode, button_id, results)
    if excel_path:
        export_excel(results, excel_path)


main()
