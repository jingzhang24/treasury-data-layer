"""Add a real Excel PivotTable to a sheet. Used by build_workbook.py.

openpyxl can store a PivotTable but has no command to make one. A PivotTable is
three pieces of XML: the cache (a copy of the source rows), the layout, and the
cells it shows. This file writes all three. Excel rebuilds it when it opens.
"""

from collections import defaultdict
from xml.sax.saxutils import quoteattr

from openpyxl.pivot.cache import CacheDefinition
from openpyxl.pivot.record import RecordList
from openpyxl.pivot.table import TableDefinition
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.xml.functions import fromstring

NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
TOP = 6                                 # row of the pivot's header
FILTER, OUTER, INNER = "Issue year", "Statement", "Term (years)"
# source column, name shown, how it is combined
VALUES = [("CUSIP", "Lines", "count"), ("Break", "Breaks", "sum"),
          ("Gap size ($)", "Total gap size ($)", "sum"),
          ("Difference ($)", "Net difference ($)", "sum")]


def add_pivot(ws, source, header_row, last_row):
    rows = list(source.iter_rows(min_row=header_row, max_row=last_row, max_col=12,
                                 values_only=True))
    names, rows = rows[0], rows[1:]
    position = {name: i for i, name in enumerate(names)}

    # The three grouping fields list their distinct values; rows point to them.
    lists = {FILTER: sorted({r[position[FILTER]] for r in rows}),
             OUTER: list(dict.fromkeys(r[position[OUTER]] for r in rows)),
             INNER: sorted({r[position[INNER]] for r in rows})}

    def tag(value):
        if value is None:
            return "<m/>"
        if hasattr(value, "isoformat"):
            return f'<d v="{value.isoformat()[:10]}T00:00:00"/>'
        if isinstance(value, str):
            return f"<s v={quoteattr(value)}/>"
        return f'<n v="{value!r}"/>'

    def describe(name):
        values = [r[position[name]] for r in rows]
        real = [v for v in values if v is not None]
        blank = ' containsBlank="1"' if len(real) < len(values) else ""
        items = "".join(tag(v) for v in lists.get(name, ()))
        count = f' count="{len(lists[name])}"' if name in lists else ""
        if isinstance(real[0], str):
            kind = blank
        elif hasattr(real[0], "isoformat"):
            kind = (' containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" '
                    f'containsString="0" minDate="{min(real).isoformat()[:10]}T00:00:00" '
                    f'maxDate="{max(real).isoformat()[:10]}T00:00:00"')
        else:
            whole = ' containsInteger="1"' if all(float(v).is_integer() for v in real) else ""
            mixed = blank if blank else ' containsSemiMixedTypes="0"'
            kind = (f'{mixed} containsString="0" containsNumber="1"{whole} '
                    f'minValue="{min(real)!r}" maxValue="{max(real)!r}"')
        return (f'<cacheField name={quoteattr(name)} numFmtId="0">'
                f"<sharedItems{kind}{count}>{items}</sharedItems></cacheField>")

    index = {name: {v: i for i, v in enumerate(values)} for name, values in lists.items()}
    records = "".join(
        "<r>" + "".join(f'<x v="{index[n][v]}"/>' if n in lists else tag(v)
                        for n, v in zip(names, row)) + "</r>" for row in rows)
    last_col = get_column_letter(len(names))
    cache = CacheDefinition.from_tree(fromstring(
        f'<pivotCacheDefinition {NS} refreshOnLoad="1" refreshedBy="build_workbook.py" '
        f'createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" '
        f'recordCount="{len(rows)}"><cacheSource type="worksheet"><worksheetSource '
        f'ref="A{header_row}:{last_col}{last_row}" sheet={quoteattr(source.title)}/></cacheSource>'
        f'<cacheFields count="{len(names)}">{"".join(describe(n) for n in names)}</cacheFields>'
        "</pivotCacheDefinition>"))
    cache.records = RecordList.from_tree(fromstring(
        f'<pivotCacheRecords {NS} count="{len(rows)}">{records}</pivotCacheRecords>'))

    # Group the rows the way the pivot will, to fill the visible cells.
    groups = defaultdict(list)
    for row in rows:
        outer, inner = row[position[OUTER]], row[position[INNER]]
        for key in ((outer, inner), (outer, None), (None, None)):
            groups[key].append(row)
    shown, row_items = [], []
    for i, outer in enumerate(lists[OUTER]):
        shown.append((outer, groups[outer, None], 0))
        row_items.append(f'<i><x v="{i}"/></i>')
        for j, inner in enumerate(lists[INNER]):
            if (outer, inner) in groups:
                shown.append((inner, groups[outer, inner], 1))
                row_items.append(f'<i r="1"><x v="{j}"/></i>')
    shown.append(("Grand Total", groups[None, None], 0))
    row_items.append('<i t="grand"><x/></i>')

    bold, plain = Font(name="Arial", size=10, bold=True), Font(name="Arial", size=10)
    band = PatternFill("solid", fgColor="D9E2F3")
    for ref, text in ((f"A{TOP - 2}", FILTER), (f"B{TOP - 2}", "(All)")):
        ws[ref].value, ws[ref].font = text, plain
    for c, text in enumerate(["Row Labels"] + [v[1] for v in VALUES], 1):
        cell = ws.cell(TOP, c, text)
        cell.font, cell.fill = bold, band
    for r, (label, members, level) in enumerate(shown, TOP + 1):
        cell = ws.cell(r, 1, label)
        cell.font = plain if level else bold
        cell.alignment = cell.alignment.copy(horizontal="left", indent=level)
        for c, (field, _, how) in enumerate(VALUES, 2):
            values = [m[position[field]] for m in members if m[position[field]] is not None]
            cell = ws.cell(r, c, len(values) if how == "count" else sum(values))
            cell.font, cell.number_format = (plain if level else bold), "#,##0"
    for letter, width in zip("ABCDE", (18, 12, 12, 22, 22)):
        ws.column_dimensions[letter].width = width

    fields = ""
    for name in names:
        axis = {FILTER: "axisPage", OUTER: "axisRow", INNER: "axisRow"}.get(name)
        if axis:
            items = "".join(f'<item x="{i}"/>' for i in range(len(lists[name])))
            fields += (f'<pivotField axis="{axis}" showAll="0"><items count="{len(lists[name]) + 1}">'
                       f'{items}<item t="default"/></items></pivotField>')
        elif name in [v[0] for v in VALUES]:
            fields += '<pivotField dataField="1" showAll="0"/>'
        else:
            fields += '<pivotField showAll="0"/>'
    col_items = "<i><x/></i>" + "".join(
        f'<i i="{i}"><x v="{i}"/></i>' for i in range(1, len(VALUES)))
    data_fields = "".join(
        f'<dataField name={quoteattr(label)} fld="{position[field]}"'
        f'{" subtotal=" + quoteattr(how) if how != "sum" else ""} baseField="0" baseItem="0" '
        'numFmtId="3"/>' for field, label, how in VALUES)
    table = TableDefinition.from_tree(fromstring(
        f'<pivotTableDefinition {NS} name="RecPivot" cacheId="1" applyNumberFormats="0" '
        'applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" '
        'applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" '
        'updatedVersion="6" minRefreshableVersion="3" createdVersion="6" '
        'useAutoFormatting="1" itemPrintTitles="1" indent="0" outline="1" outlineData="1" '
        'multipleFieldFilters="0">'
        f'<location ref="A{TOP}:{get_column_letter(len(VALUES) + 1)}{TOP + len(shown)}" '
        'firstHeaderRow="0" firstDataRow="1" firstDataCol="1" rowPageCount="1" colPageCount="1"/>'
        f'<pivotFields count="{len(names)}">{fields}</pivotFields>'
        f'<rowFields count="2"><field x="{position[OUTER]}"/><field x="{position[INNER]}"/></rowFields>'
        f'<rowItems count="{len(row_items)}">{"".join(row_items)}</rowItems>'
        f'<colFields count="1"><field x="-2"/></colFields>'
        f'<colItems count="{len(VALUES)}">{col_items}</colItems>'
        f'<pageFields count="1"><pageField fld="{position[FILTER]}" hier="-1"/></pageFields>'
        f'<dataFields count="{len(VALUES)}">{data_fields}</dataFields>'
        '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" '
        'showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>'))
    table.cache = cache
    ws.add_pivot(table)
