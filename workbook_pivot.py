"""Add a real Excel PivotTable to a sheet. Used by build_workbook.py.

openpyxl can store a PivotTable but has no command to make one. A PivotTable is
three pieces of XML: the cache (a copy of the source rows), the layout, and the
cells it shows. This file writes all three. In Excel, right-click it and choose
Refresh after the source changes.
"""

from collections import defaultdict
from xml.sax.saxutils import quoteattr

from openpyxl.pivot.cache import CacheDefinition
from openpyxl.pivot.record import RecordList
from openpyxl.pivot.table import TableDefinition
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.xml.functions import fromstring

NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'


def order(values):
    """Numbers first, then text, each in order."""
    return sorted(set(values), key=lambda v: (isinstance(v, str), v))


def add_pivot(ws, corner, source_sheet, source_area, names, rows, page, outer_field,
              inner_field, measures):
    """Write a pivot with its header at corner, such as M9.

    page is the filter field, outer_field and inner_field are the row fields. measures holds
    (source column, name shown, "sum" or "count"). rows are the source values.
    """
    left, top = coordinate_from_string(corner)
    left = column_index_from_string(left)
    position = {name: i for i, name in enumerate(names)}

    # The three grouping fields list their distinct values; rows point to them.
    lists = {page: list(dict.fromkeys(r[position[page]] for r in rows)),
             outer_field: order(r[position[outer_field]] for r in rows),
             inner_field: order(r[position[inner_field]] for r in rows)}

    def tag(value):
        if hasattr(value, "isoformat"):
            return f'<d v="{value.isoformat()[:10]}T00:00:00"/>'
        if isinstance(value, str):
            return f"<s v={quoteattr(value)}/>"
        return f'<n v="{value!r}"/>'

    def describe(name):
        values = [r[position[name]] for r in rows]
        numbers = [v for v in values if isinstance(v, (int, float))]
        items = "".join(tag(v) for v in lists.get(name, ()))
        count = f' count="{len(lists[name])}"' if name in lists else ""
        if hasattr(values[0], "isoformat"):
            kind = (' containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" '
                    f'containsString="0" minDate="{min(values).isoformat()[:10]}T00:00:00" '
                    f'maxDate="{max(values).isoformat()[:10]}T00:00:00"')
        elif numbers:
            whole = ' containsInteger="1"' if all(float(v).is_integer() for v in numbers) else ""
            text = (' containsMixedTypes="1"' if len(numbers) < len(values)
                    else ' containsSemiMixedTypes="0" containsString="0"')
            kind = (f'{text} containsNumber="1"{whole} '
                    f'minValue="{min(numbers)!r}" maxValue="{max(numbers)!r}"')
        else:
            kind = ""
        return (f'<cacheField name={quoteattr(name)} numFmtId="0">'
                f"<sharedItems{kind}{count}>{items}</sharedItems></cacheField>")

    index = {name: {v: i for i, v in enumerate(values)} for name, values in lists.items()}
    records = "".join(
        "<r>" + "".join(f'<x v="{index[n][v]}"/>' if n in lists else tag(v)
                        for n, v in zip(names, row)) + "</r>" for row in rows)
    cache = CacheDefinition.from_tree(fromstring(
        f'<pivotCacheDefinition {NS} refreshedBy="build_workbook.py" '
        f'createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" '
        f'recordCount="{len(rows)}"><cacheSource type="worksheet"><worksheetSource '
        f'ref="{source_area}" sheet={quoteattr(source_sheet)}/></cacheSource>'
        f'<cacheFields count="{len(names)}">{"".join(describe(n) for n in names)}</cacheFields>'
        "</pivotCacheDefinition>"))
    cache.records = RecordList.from_tree(fromstring(
        f'<pivotCacheRecords {NS} count="{len(rows)}">{records}</pivotCacheRecords>'))

    # Group the rows the way the pivot will, to fill the visible cells.
    groups = defaultdict(list)
    for row in rows:
        outer, inner = row[position[outer_field]], row[position[inner_field]]
        for key in ((outer, inner), (outer, None), (None, None)):
            groups[key].append(row)
    shown, row_items = [], []
    for i, outer in enumerate(lists[outer_field]):
        shown.append((outer, groups[outer, None], 0))
        row_items.append(f'<i><x v="{i}"/></i>')
        for j, inner in enumerate(lists[inner_field]):
            if (outer, inner) in groups:
                shown.append((inner, groups[outer, inner], 1))
                row_items.append(f'<i r="1"><x v="{j}"/></i>')
    shown.append(("Grand Total", groups[None, None], 0))
    row_items.append('<i t="grand"><x/></i>')

    bold, plain = Font(name="Arial", size=10, bold=True), Font(name="Arial", size=10)
    band = PatternFill("solid", fgColor="D9E2F3")
    for c, text in ((left, page), (left + 1, "(All)")):
        ws.cell(top - 2, c, text).font = plain
    for c, text in enumerate(["Row Labels"] + [v[1] for v in measures], left):
        cell = ws.cell(top, c, text)
        cell.font, cell.fill = bold, band
    for r, (label, members, level) in enumerate(shown, top + 1):
        cell = ws.cell(r, left, label)
        cell.font = plain if level else bold
        cell.alignment = cell.alignment.copy(horizontal="left", indent=level)
        for c, (field, _, how) in enumerate(measures, left + 1):
            values = [m[position[field]] for m in members if m[position[field]] is not None]
            cell = ws.cell(r, c, len(values) if how == "count" else sum(values))
            cell.font, cell.number_format = (plain if level else bold), "#,##0"
    fields = ""
    for name in names:
        axis = {page: "axisPage", outer_field: "axisRow", inner_field: "axisRow"}.get(name)
        if axis:
            items = "".join(f'<item x="{i}"/>' for i in range(len(lists[name])))
            fields += (f'<pivotField axis="{axis}" showAll="0"><items count="{len(lists[name]) + 1}">'
                       f'{items}<item t="default"/></items></pivotField>')
        elif name in [v[0] for v in measures]:
            fields += '<pivotField dataField="1" showAll="0"/>'
        else:
            fields += '<pivotField showAll="0"/>'
    col_items = "<i><x/></i>" + "".join(
        f'<i i="{i}"><x v="{i}"/></i>' for i in range(1, len(measures)))
    data_fields = "".join(
        f'<dataField name={quoteattr(label)} fld="{position[field]}"'
        f'{" subtotal=" + quoteattr(how) if how != "sum" else ""} baseField="0" baseItem="0" '
        'numFmtId="3"/>' for field, label, how in measures)
    table = TableDefinition.from_tree(fromstring(
        f'<pivotTableDefinition {NS} name="RecPivot" cacheId="1" applyNumberFormats="0" '
        'applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" '
        'applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" '
        'updatedVersion="6" minRefreshableVersion="3" createdVersion="6" '
        'useAutoFormatting="1" itemPrintTitles="1" indent="0" outline="1" outlineData="1" '
        'multipleFieldFilters="0">'
        f'<location ref="{corner}:{get_column_letter(left + len(measures))}{top + len(shown)}" '
        'firstHeaderRow="0" firstDataRow="1" firstDataCol="1" rowPageCount="1" colPageCount="1"/>'
        f'<pivotFields count="{len(names)}">{fields}</pivotFields>'
        f'<rowFields count="2"><field x="{position[outer_field]}"/><field x="{position[inner_field]}"/></rowFields>'
        f'<rowItems count="{len(row_items)}">{"".join(row_items)}</rowItems>'
        f'<colFields count="1"><field x="-2"/></colFields>'
        f'<colItems count="{len(measures)}">{col_items}</colItems>'
        f'<pageFields count="1"><pageField fld="{position[page]}" hier="-1"/></pageFields>'
        f'<dataFields count="{len(measures)}">{data_fields}</dataFields>'
        '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" '
        'showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>'))
    table.cache = cache
    ws.add_pivot(table)
