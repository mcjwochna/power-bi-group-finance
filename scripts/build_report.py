"""Write the report (PBIR), its theme and its background. Run it only while Power BI Desktop is closed."""
import hashlib
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
NAME = "Group finance"
REPORT = ROOT / "model" / f"{NAME}.Report"
SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/"
BASE_THEME, THEME, BACKGROUND, BACKGROUND_CHECKS = "CY26SU02", "Tarnfell_theme.json", "Background.svg", "Background_checks.svg"

NAVY, SKY, PAPER, INK, SOFT, LINE = "#042E5E", "#A9CCF2", "#F3F5F8", "#34465A", "#5F6F82", "#E0E6ED"
HEAD, ACTUAL = "#1F4A78", "#3F6C9B"  # titles and key figures; bars of the actual amounts
WHITE, GOOD, BAD = "#FFFFFF", "#27834A", "#CF3F3A"  # IBCS: green and red only for variances
PRIOR = "#C3CEDA"  # prior year
AMBER = "#F2B544"  # only for the data checks: an extra function, not a part of the statement
FONT, SEMI = "Segoe UI", "Segoe UI Semibold"  # semibold instead of bold keeps the pages light
WIDTH, HEIGHT, LEFT, GAP = 1920, 1080, 48, 20
FULL = WIDTH - 2 * LEFT
HALF = (FULL - GAP) // 2
TOP, BOTTOM = 180, 1048


# ------------------------------------------------------------------ PBIR helpers
def uid(text):
    return hashlib.md5(text.encode()).hexdigest()[:20]


def lit(value):
    if isinstance(value, bool):
        value = str(value).lower()
    elif isinstance(value, int):
        value = f"{value}L"
    elif isinstance(value, float):
        value = f"{value:.10g}D"
    else:
        value = "'" + value.replace("'", "''") + "'"
    return {"expr": {"Literal": {"Value": value}}}


def solid(color):
    return {"solid": {"color": lit(color)}}


def props(selector=None, **properties):
    return {"properties": properties} | ({"selector": selector} if selector else {})


def col(table, name):
    return {"Column": {"Expression": {"SourceRef": {"Entity": table}}, "Property": name}}


def mea(name):
    return {"Measure": {"Expression": {"SourceRef": {"Entity": "_Measures"}}, "Property": name}}


def column(table, name, label=None, active=True):
    item = {"field": col(table, name), "queryRef": f"{table}.{name}", "nativeQueryRef": label or name, "active": active}
    return item | ({"displayName": label} if label else {})


def measure(name, label=None):
    item = {"field": mea(name), "queryRef": f"_Measures.{name}", "nativeQueryRef": label or name}
    return item | ({"displayName": label} if label else {})


def query(sort=None, descending=False, **roles):
    result = {"queryState": {role: {"projections": items} for role, items in roles.items()}}
    if sort:
        direction = "Descending" if descending else "Ascending"
        result["sortDefinition"] = {"sort": [{"field": sort, "direction": direction}], "isDefaultSort": False}
    return result


def in_filter(table, name, values):
    return {"Version": 2, "From": [{"Name": "t", "Entity": table, "Type": 0}],
            "Where": [{"Condition": {"In": {
                "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": name}}],
                "Values": [[lit(v)["expr"]] for v in values]}}}]}


def sections(key, numbers):
    """Visual filter: only these sections of the statement."""
    return {"filters": [{"name": uid("filter " + key), "field": col("Income Statement", "Section Order"), "type": "Categorical",
                         "filter": in_filter("Income Statement", "Section Order", numbers), "howCreated": "User"}]}


def cells(ref, **colors):
    """Colors of the values and totals of one column, taken from measures."""
    return props({"data": [{"dataViewWildcard": {"matchingOption": 0}}], "metadata": ref},
                 **{name: {"solid": {"color": {"expr": mea(source)}}} for name, source in colors.items()})


BARE = {"background": [props(show=lit(False))], "border": [props(show=lit(False))], "title": [props(show=lit(False))],
        "visualHeader": [props(show=lit(False))],
        "padding": [props(top=lit(0.0), bottom=lit(0.0), left=lit(0.0), right=lit(0.0))]}


class Page:
    def __init__(self, name):
        self.name, self.id, self.visuals = name, uid("page " + name), []

    def add(self, key, kind, box, alt, title=None, subtitle=None, data=None, objects=None, container=None, **extra):
        x, y, w, h = box
        order = (len(self.visuals) + 1) * 100
        visual = {"visualType": kind, "drillFilterOtherVisuals": True}
        if data:
            visual["query"] = data
        if objects:
            visual["objects"] = objects
        container = dict(container or {})
        if title:
            container["title"] = [props(show=lit(True), text=lit(title))]
        if subtitle:
            container["subTitle"] = [props(show=lit(True), text=subtitle if isinstance(subtitle, dict) else lit(subtitle))]
        container["general"] = [props(altText=lit(alt))]
        visual["visualContainerObjects"] = container
        for name in ("syncGroup", "expansionStates"):
            if name in extra:
                visual[name] = extra.pop(name)
        self.visuals.append({
            "$schema": SCHEMA + "definition/visualContainer/2.14.0/schema.json", "name": uid(f"{self.name} {key}"),
            "position": {"x": x, "y": y, "z": order, "width": w, "height": h, "tabOrder": order},
            "visual": visual, **extra})


def text_card(page, key, name, box, color, align, size=11.0):
    page.add(key, "cardVisual", box, name, data=query(Data=[measure(name)]), container=BARE, objects={
        "label": [props({"id": "default"}, show=lit(False))],
        "outline": [props(show=lit(False)), props({"id": "default"}, show=lit(False))],
        "fillCustom": [props(show=lit(False)), props({"id": "default"}, show=lit(False))],
        "layout": [props({"id": "default"}, backgroundShow=lit(False))],
        "padding": [props({"id": "default"}, paddingSelection=lit("Custom"), paddingUniform=lit(0), topMargin=lit(0),
                          bottomMargin=lit(0), leftMargin=lit(0), rightMargin=lit(0))],
        "value": [props({"id": "default"}, fontSize=lit(size), fontFamily=lit(FONT), bold=lit(False),
                        fontColor=solid(color), horizontalAlignment=lit(align))]})


SLICERS = [("Year", "Calendar", "Year", 2026, 130), ("Month", "Calendar", "Month Name", None, 150),
           ("Company", "Company", "Company", None, 200), ("Currency", "Reporting Currency", "Currency", "EUR", 130)]


def button(page, key, box, text, target, alt, fill=AMBER, hover="#FFCB69", color=NAVY, bold=True, bookmark=None):
    """Button that opens another page or applies a bookmark. text: a measure name or plain text."""
    link = dict(type=lit("Bookmark"), bookmark=lit(bookmark)) if bookmark else dict(type=lit("PageNavigation"), navigationSection=lit(uid("page " + target)))
    value = {"expr": mea(text)} if text == "Data Checks Button" else lit(text)
    page.add(key, "actionButton", box, alt, howCreated="InsertVisualButton",
             container={**BARE, "visualLink": [props(show=lit(True), **link)]},
             objects={"icon": [props({"id": "default"}, shapeType=lit("blank"))],
                      "shape": [props(tileShape=lit("rectangleRounded"), rectangleRoundedCurve=lit(8))],
                      "outline": [props(show=lit(False))],
                      "fill": [props(show=lit(True)), props({"id": "default"}, fillColor=solid(fill), transparency=lit(0.0)),
                               props({"id": "hover"}, fillColor=solid(hover))],
                      "text": [props(show=lit(True)), props({"id": "default"}, text=value, fontFamily=lit(SEMI if bold else FONT), bold=lit(False), fontSize=lit(12.0),
                                                           fontColor=solid(color), horizontalAlignment=lit("center"))]})


# Own buttons, not the page navigator: it cuts long page names.
TABS = [("Overview", 130), ("Income statement", 190), ("Budget", 120)]


def navigation(page):
    x = 520
    for name, width in TABS:
        here = page.name == name
        button(page, "tab " + name, (x, 13, width, 38), name, name, f"Open the page {name}", fill=SKY if here else NAVY,
               hover=SKY if here else "#1B4577", color=NAVY if here else WHITE, bold=here)
        x += width + 12
    if page.name == "Data checks":
        button(page, "back", (1300, 13, 190, 38), "Back to the report", "Overview", "Back to the report")
    else:
        button(page, "checks", (1330, 13, 160, 38), "Data Checks Button", "Data checks", "Open the data checks")


def header(page, slicers=("Year", "Month", "Company", "Currency"), subtitle="Page Subtitle"):
    navigation(page)
    text_card(page, "data as of", "Data As Of", (1510, 12, 362, 40), SKY, "right")
    page.add("title", "textbox", (LEFT - 4, 80, 640, 52), "Page title", container=BARE,
             objects={"general": [props(paragraphs=[{"textRuns": [{"value": page.name, "textStyle": {
                 "fontFamily": SEMI, "fontSize": "24pt", "color": HEAD}}]}])]})
    if subtitle:
        text_card(page, "subtitle", subtitle, (LEFT, 128, 760, 36), SOFT, "left", 12.0)
    x = LEFT + FULL
    for label, table, name, default, width in reversed([s for s in SLICERS if s[0] in slicers]):
        x -= width
        general = {"filter": {"filter": in_filter(table, name, [default])}} if default else {}
        order = {"Year": True}.get(label, False)
        page.add("slicer " + label, "slicer", (x, 88, width, 64), f"Filter: {label}",
                 data=query(sort=col(table, name), descending=order, Values=[column(table, name)]),
                 objects={"data": [props(mode=lit("Dropdown"))],
                          "selection": [props(strictSingleSelect=lit(bool(default)), singleSelect=lit(bool(default)),
                                              selectAllCheckboxEnabled=lit(not default))],
                          "header": [props(show=lit(True), text=lit(label))],
                          **({"general": [props(**general)]} if general else {})},
                 syncGroup={"groupName": label, "fieldChanges": True, "filterChanges": True})
        x -= 16


def add_reset(page):
    """Button left of the slicers that applies the bookmark with the default filters of the page."""
    left = min(v["position"]["x"] for v in page.visuals if v["visual"]["visualType"] == "slicer")
    button(page, "reset", (left - 16 - 130, 114, 130, 32), "Reset filters", None, "Reset the filters to the default values",
           fill="#E3EDF8", hover=SKY, color=HEAD, bookmark=uid("bookmark " + page.name))


def reset_bookmark(page):
    """Default slicer values and no selected bars. Each page has its own bookmark, because a bookmark belongs to one page."""
    state = {}
    for item in page.visuals:
        visual = item["visual"]
        kind = visual["visualType"]
        if kind not in ("slicer", "clusteredBarChart", "clusteredColumnChart"):
            continue  # a matrix would lose its open rows
        single = {"visualType": kind, "objects": {}}
        # A bookmark replaces the sort order and the filters of a visual, so it has to repeat them.
        if "sortDefinition" in visual["query"]:
            single["orderBy"] = [{"Direction": 2 if s["direction"] == "Descending" else 1, "Expression": s["field"]}
                                 for s in visual["query"]["sortDefinition"]["sort"]]
        if kind == "slicer":
            default = visual["objects"].get("general")
            single["objects"] = {"merge": {"general": default}} if default else {"remove": [{"object": "general", "property": "filter"}]}
        filters = [{"name": f["name"], "type": f["type"], "filter": f["filter"], "expression": f["field"], "howCreated": 1}
                   for f in item.get("filterConfig", {}).get("filters", [])]
        state[item["name"]] = ({"filters": {"byExpr": filters}} if filters else {}) | {"singleVisual": single}
    return {"$schema": SCHEMA + "definition/bookmark/2.1.0/schema.json", "displayName": f"Reset {page.name}", "name": uid("bookmark " + page.name),
            "options": {"applyOnlyToTargetVisuals": True, "targetVisualNames": list(state)},
            "explorationState": {"version": "1.3", "activeSection": page.id, "sections": {page.id: {"visualContainers": state}}}}


KEYS = [("Net Sales", "Net sales"), ("Gross Margin", "Gross margin"), ("EBITDA", "EBITDA"), ("Net Profit", "Net profit")]


def key_cards(page, kind, label):
    """kind: Change (prior year) or Variance (budget)."""
    width = (FULL - 3 * GAP) // 4
    for i, (name, title) in enumerate(KEYS):
        ref = f"_Measures.{name}"
        field = "field-" + uid(ref)
        cell = {"data": [{"dataViewWildcard": {"matchingOption": 0}}], "metadata": ref, "id": field}
        page.add("card " + name, "cardVisual", (LEFT + i * (width + GAP), TOP, width, 126), f"{title} {label}",
                 data=query(Data=[measure(name, title)]),
                 objects={"referenceLabel": [props(cell | {"order": 0}, value={"expr": mea(f"{name} {kind} %")})],
                          "referenceLabelTitle": [props({"metadata": ref, "id": field}, show=lit(True),
                                                        titleContentType=lit("custom"), titleText=lit(label))],
                          "referenceLabelValue": [props(cell, valueFontColor={"solid": {"color": {
                              "expr": mea(f"_{name} {kind} Color")}}})],
                          "value": [props({"id": "default"}, labelDisplayUnits=lit(1.0), labelPrecision=lit(0))]},
                 container={"title": [props(show=lit(False))],
                            "padding": [props(top=lit(12.0), bottom=lit(10.0), left=lit(20.0), right=lit(16.0))]})


def matrix(page, key, box, title, subtitle, rows, values, columns=(), objects=None, name_width=290, count=None, **extra):
    """The column with the names has its own width; the columns with numbers share the rest equally."""
    each = (box[2] - 36 - 16 - name_width) // (count or len(values))
    page.add(key, "pivotTable", box, f"{title}. {subtitle}", title, subtitle,
             query(Rows=rows, Values=values, **({"Columns": list(columns)} if columns else {})),
             {"columnHeaders": [props(autoSizeColumnWidth=lit(False), alignment=lit("Right"), titleAlignment=lit("Center"))],
              "columnWidth": [props({"metadata": rows[0]["queryRef"]}, value=lit(float(name_width)))]
                             + [props({"metadata": v["queryRef"]}, value=lit(float(each))) for v in values], **(objects or {})}, **extra)


def deltas(page, key, box, title, note, name, color):
    """Variance by section as horizontal bars: green is better, red is worse. The last bar is EBITDA."""
    page.add(key, "clusteredBarChart", box, f"{title}. Green is better, red is worse", title, {"expr": mea(note)},
             query(sort=col("Income Statement", "Section"), Category=[column("Income Statement", "Section")], Y=[measure(name)]),
             {"legend": [props(show=lit(False))], "categoryAxis": [props(innerPadding=lit(25))],
              "labels": [props(show=lit(True), labelDisplayUnits=lit(1.0), labelPrecision=lit(0))],
              "dataPoint": [props({"data": [{"dataViewWildcard": {"matchingOption": 1}}]}, fill={"solid": {"color": {"expr": mea(color)}}})],
              "valueAxis": [props(show=lit(False), gridlineShow=lit(False))]}, filterConfig=sections(key, [1, 2, 4, 5, 6, 7, 8]))


def series(actual, other, outline=False):
    """IBCS look of the scenarios: AC is solid and dark, PY is solid and light, BU is only an outline."""
    look = dict(fill=solid(WHITE), borderShow=lit(True), borderColorMatchFill=lit(False), borderColor=solid(ACTUAL), borderSize=lit(1)) if outline else dict(fill=solid(PRIOR))
    return [props({"metadata": f"_Measures.{actual}"}, fill=solid(ACTUAL)), props({"metadata": f"_Measures.{other}"}, **look)]


def value_labels(silent=None):
    """Labels on the bars replace the value axis. silent: series without labels."""
    return {"labels": [props(show=lit(True), labelDisplayUnits=lit(1.0), labelPrecision=lit(0), fontSize=lit(10.0),
                              enableBackground=lit(True), backgroundColor=solid(WHITE), backgroundTransparency=lit(0.0))]
            + ([props({"metadata": f"_Measures.{silent}"}, showSeries=lit(False))] if silent else []),
            "valueAxis": [props(show=lit(False), gridlineShow=lit(False))]}


# ------------------------------------------------------------------ pages
ROW_COLOR = "_Row Background"


def overview():
    page = Page("Overview")
    header(page)
    key_cards(page, "Change", "ΔPY")
    y, middle = TOP + 126 + GAP, 440
    values = [measure("Actual", "AC"), measure("Prior Year", "PY"), measure("Change", "ΔPY"), measure("Change %", "ΔPY %")]
    matrix(page, "summary", (LEFT, y, HALF, middle), "Income statement in short", "AC = actual, PY = prior year. Green is better, red is worse.",
           [column("Income Statement", "Section", "Section")], values, objects={
               "subTotals": [props(rowSubtotals=lit(False), columnSubtotals=lit(False))], "grid": [props(rowPadding=lit(2))],
               "values": [cells(v["queryRef"], backColor=ROW_COLOR, **({"fontColor": "_Change Color"} if "Change" in v["queryRef"] else {}))
                          for v in values]})
    page.add("ebitda", "clusteredColumnChart", (LEFT + HALF + GAP, y, HALF, middle), "EBITDA by month", "EBITDA by month",
             "Labels show AC",
             query(sort=col("Calendar", "Month Name"), Category=[column("Calendar", "Month Name")],
                   Y=[measure("EBITDA Prior Year", "PY"), measure("EBITDA", "AC")]),
             {"dataPoint": series("EBITDA", "EBITDA Prior Year"), "layout": [props(clusteredGapOverlaps=lit(True), clusteredGapSize=lit(45))], **value_labels("EBITDA Prior Year")})
    y += middle + GAP
    deltas(page, "bridge", (LEFT, y, HALF, BOTTOM - y), "What changed EBITDA", "Change Note", "Change", "_Change Color")
    side = 330  # the change stands next to the bars of the same category
    big = mea("Product Net Sales")
    page.add("categories", "clusteredBarChart", (LEFT + HALF + GAP, y, HALF, BOTTOM - y), "Net sales by product category",
             "Net sales by product category", "AC",
             query(sort=big, descending=True, Category=[column("Product", "Category")], Y=[measure("Product Net Sales", "AC")]),
             {"legend": [props(show=lit(False))], "categoryAxis": [props(innerPadding=lit(25))],
              "dataPoint": [props(fill=solid(ACTUAL))], **value_labels()},
             {"padding": [props(top=lit(14.0), bottom=lit(12.0), left=lit(20.0), right=lit(float(side + 20)))]})
    page.add("category change", "clusteredBarChart", (LEFT + FULL - side - 16, y, side, BOTTOM - y), "Change of net sales by product category against the prior year",
             "Change", "ΔPY",
             query(sort=big, descending=True, Category=[column("Product", "Category")], Y=[measure("Product Net Sales Change", "ΔPY")],
                   Tooltips=[measure("Product Net Sales", "AC"), measure("Product Net Sales Prior Year", "PY")]),
             {"legend": [props(show=lit(False))], "categoryAxis": [props(show=lit(True), innerPadding=lit(25), labelColor=solid(WHITE), maxMarginFactor=lit(5))],
              "dataPoint": [props({"data": [{"dataViewWildcard": {"matchingOption": 1}}]}, fill={"solid": {"color": {"expr": mea("_Product Change Color")}}})],
              **value_labels()},
             {"background": [props(show=lit(False))], "border": [props(show=lit(False))]})
    return page


def statement():
    page = Page("Income statement")
    header(page)
    section, line = "Income Statement.Statement Rows.Section", "Income Statement.Statement Rows.Line"

    def level(name, ref):
        return {"field": {"HierarchyLevel": {"Expression": {"Hierarchy": {"Expression": {"SourceRef": {"Entity": "Income Statement"}},
                                                                          "Hierarchy": "Statement Rows"}}, "Level": name}},
                "queryRef": ref, "nativeQueryRef": f"Statement Rows {name}", "displayName": "Statement row", "active": True}
    light = dict(bold=lit(False), fontFamily=lit(SEMI), fontColor=solid(HEAD), applyToHeaders=lit(True))
    # Sections with one line stay closed: the line would repeat the section.
    closed = ["Gross margin", "EBITDA", "Depreciation", "Operating profit", "Net profit", "EBITDA margin"]
    matrix(page, "statement", (LEFT, TOP, FULL, BOTTOM - TOP), "Monthly income statement", "Months show AC (actual). PY = prior year. Green is better, red is worse. Costs are negative.",
           [level("Section", section), level("Line", line)], [measure("Statement Cell")], [column("Statement Columns", "Column")],
           objects={"subTotals": [props(rowSubtotals=lit(True), columnSubtotals=lit(False), perRowLevel=lit(True),
                                        rowSubtotalsPosition=lit("Top")),
                                  props({"metadata": line}, levelSubtotalEnabled=lit(True)),
                                  props({"metadata": section}, levelSubtotalEnabled=lit(False)),
                                  props({"id": "Row"}, **light)],
                    "rowHeaders": [props(steppedLayoutIndentation=lit(20.0), showExpandCollapseButtons=lit(False))],
                    "grid": [props(rowPadding=lit(1))],
                    "values": [cells("_Measures.Statement Cell", backColor="_Statement Cell Background", fontColor="_Statement Cell Color")]}, name_width=240, count=16,
           expansionStates=[{"roles": ["Rows"], "levels": [
               {"queryRefs": [section], "identityKeys": [col("Income Statement", "Section")], "isPinned": True},
               {"queryRefs": [line], "isCollapsed": True, "isPinned": True}],
               "root": {"children": [{"identityValues": [lit(name)["expr"]], "isToggled": True} for name in closed]}}])
    page.visuals[-1]["visual"]["query"]["queryState"]["Columns"]["showAll"] = True  # open months stay visible as empty columns
    return page


def budget():
    page = Page("Budget")
    header(page)
    key_cards(page, "Variance", "ΔBU")
    y = TOP + 126 + GAP
    values = [measure("Actual", "AC"), measure("Budget to Date", "BU"), measure("Variance", "ΔBU"), measure("Variance %", "ΔBU %")]
    matrix(page, "comparison", (LEFT, y, HALF, BOTTOM - y), "Actual and budget", "AC = actual, BU = budget of the closed months. Green is better, red is worse.",
           [column("Income Statement", "Section", "Section")], values, objects={
               "subTotals": [props(rowSubtotals=lit(False), columnSubtotals=lit(False))],
               "grid": [props(rowPadding=lit(11))],
               "values": [cells(v["queryRef"], backColor=ROW_COLOR, **({"fontColor": "_Variance Color"} if "Variance" in v["queryRef"] else {}))
                          for v in values]})
    height = (BOTTOM - y - GAP) // 2
    page.add("months", "clusteredColumnChart", (LEFT + HALF + GAP, y, HALF, height), "EBITDA and budget by month",
             "EBITDA and budget by month", "Labels show AC. BU covers the full year.",
             query(sort=col("Calendar", "Month Name"), Category=[column("Calendar", "Month Name")],
                   Y=[measure("EBITDA Budget", "BU"), measure("EBITDA", "AC")]),
             {"dataPoint": series("EBITDA", "EBITDA Budget", outline=True), "layout": [props(clusteredGapOverlaps=lit(True), clusteredGapSize=lit(45))], **value_labels("EBITDA Budget")})
    deltas(page, "variance", (LEFT + HALF + GAP, y + height + GAP, HALF, BOTTOM - y - height - GAP),
              "What moved EBITDA away from the budget", "Variance Note", "Variance", "_Variance Color")
    return page


def checks():
    page = Page("Data checks")
    header(page, slicers=("Company",), subtitle=None)
    page.add("purpose", "textbox", (LEFT - 4, 128, 1100, 36), "Purpose of the page", container=BARE,
             objects={"general": [props(paragraphs=[{"textRuns": [{"value": "Extra page for the people who keep the source data. It lists what to correct and where.",
                                                                   "textStyle": {"fontFamily": FONT, "fontSize": "12pt", "color": SOFT}}]}])]})
    width = 420
    for i, (name, title) in enumerate([("Records to Correct", "Records to correct"), ("Records Left Out", "Not in the statement yet"),
                                       ("Checked Invoices", "Invoices checked")]):
        page.add("card " + name, "cardVisual", (LEFT, TOP + i * 146, width, 126), title, data=query(Data=[measure(name, title)]),
                 objects={"value": [props({"id": "default"}, labelDisplayUnits=lit(1.0), labelPrecision=lit(0))]},
                 container={"title": [props(show=lit(False))],
                            "padding": [props(top=lit(20.0), bottom=lit(16.0), left=lit(20.0), right=lit(16.0))]})
    y = TOP + 3 * 146
    page.add("by check", "clusteredBarChart", (LEFT, y, width, BOTTOM - y), "Records by check", "Records by check", "Select a bar to filter the list",
             query(sort=mea("Records to Correct"), descending=True, Category=[column("Data Checks", "Check")], Y=[measure("Records to Correct")]),
             {"dataPoint": [props(fill=solid(AMBER))], "labels": [props(show=lit(True))], "legend": [props(show=lit(False))],
              "categoryAxis": [props(maxMarginFactor=lit(60))],
              "valueAxis": [props(show=lit(False), gridlineShow=lit(False))]})
    x = LEFT + width + GAP
    fields = [("Check", None), ("Record", None), ("Source", None), ("Record Date", "Date"), ("Amount", None), ("Currency Code", "Currency"),
              ("In the Statement", "In the statement"), ("What to Do", "What to do")]
    items = [column("Data Checks", name, label) for name, label in fields]
    items.insert(3, column("Company", "Company"))
    for item in items:
        item.pop("active")
    page.add("list", "tableEx", (x, TOP, LEFT + FULL - x, BOTTOM - TOP), "Records to correct", "Records to correct",
             "Each record shows its source, its effect on the statement and the next step",
             query(sort=col("Data Checks", "Check"), Values=items),
             {"total": [props(totals=lit(False))],
              "columnHeaders": [props(columnAdjustment=lit("growToFit"), autoSizeColumnWidth=lit(True), alignment=lit("Center"))]})
    return page


# ------------------------------------------------------------------ theme and background
def theme():
    def c(color):
        return {"solid": {"color": color}}

    def card(name, **entry):
        return {name: [{"$id": "default", **entry}]}
    off = {"background": [{"show": False}], "border": [{"show": False}], "title": [{"show": False}],
           "visualHeader": [{"show": False}], "padding": [{"top": 0, "bottom": 0, "left": 0, "right": 0}]}
    bold = {"fontFamily": SEMI, "bold": False, "fontColor": c(HEAD)}
    table = {
        "grid": [{"gridVertical": False, "gridHorizontal": True, "gridHorizontalColor": c("#E6EBF1"), "gridHorizontalWeight": 1,
                  "outlineColor": c(LINE), "outlineWeight": 1, "rowPadding": 4, "textSize": 11}],
        "columnHeaders": [{"fontColor": c(SOFT), "backColor": c(WHITE), "fontFamily": SEMI, "bold": False, "fontSize": 10.5, "outline": "BottomOnly"}],
        "rowHeaders": [{"fontColor": c(INK), "backColor": c(WHITE), "fontFamily": FONT, "fontSize": 11, "outline": "None"}],
        "values": [{"fontColorPrimary": c(INK), "backColorPrimary": c(WHITE), "fontColorSecondary": c(INK), "backColorSecondary": c(WHITE),
                    "fontFamily": FONT, "fontSize": 11, "outline": "None"}],
        "subTotals": [bold | {"backColor": c(WHITE)}], "rowTotal": [bold | {"backColor": c(PAPER)}],
        "columnTotal": [bold | {"backColor": c(PAPER)}], "total": [bold | {"backColor": c(PAPER)}]}
    key_card = {
        **card("label", show=True, position="aboveValue", fontColor=c(SOFT), fontFamily=SEMI, bold=False, fontSize=11),
        **card("value", fontColor=c(HEAD), fontFamily=SEMI, bold=False, fontSize=24),
        **card("referenceLabelTitle", titleFontColor=c(SOFT), titleFontFamily=FONT, titleFontSize=11),
        **card("referenceLabelValue", valueFontFamily=SEMI, valueBold=False, valueFontSize=11),
        "layout": [{"maxTiles": 3, "calloutSize": 68}, {"$id": "default", "paddingUniform": 0, "backgroundShow": False}],
        **card("padding", paddingSelection="Custom", paddingUniform=0, topMargin=0, bottomMargin=0, leftMargin=0, rightMargin=0),
        **card("referenceLabel", backgroundShow=False, paddingIndividual=True, paddingTop=6, paddingBottom=0, paddingLeft=0, paddingRight=0),
        **card("spacing", verticalSpacing=2), **card("outline", show=False), **card("divider", show=False)}
    axis = {"labelColor": c(SOFT), "fontSize": 11, "fontFamily": FONT, "showAxisTitle": False}
    text = {"fontFace": FONT, "color": INK}
    fixed = {"general": [{"responsive": False}]}
    return {
        "name": "Tarnfell", "dataColors": [ACTUAL, PRIOR, "#4F86C6", "#7A8CA3", "#1F6FB2", "#B9C6D6", NAVY, SOFT],
        "foreground": INK, "foregroundNeutralSecondary": SOFT, "background": WHITE, "backgroundLight": PAPER, "tableAccent": NAVY,
        "good": GOOD, "bad": BAD, "neutral": SOFT,
        "textClasses": {"title": text | {"fontSize": 13}, "label": text | {"fontSize": 11}, "callout": text | {"fontSize": 24},
                        "header": text | {"fontSize": 11}},
        "visualStyles": {
            "*": {"*": {
                "background": [{"show": True, "color": c(WHITE), "transparency": 0}],
                "border": [{"show": True, "color": c(LINE), "radius": 12, "width": 1}],
                "padding": [{"top": 14, "bottom": 12, "left": 20, "right": 16}],
                "title": [{"show": True, "fontColor": c(HEAD), "fontSize": 13, "fontFamily": SEMI, "bold": False}],
                "subTitle": [{"show": True, "fontColor": c(SOFT), "fontSize": 11, "fontFamily": FONT}],
                "categoryAxis": [axis | {"gridlineShow": False}],
                "valueAxis": [axis | {"gridlineShow": True, "gridlineColor": c("#E6EBF1"), "gridlineStyle": "solid"}],
                "legend": [{"show": True, "position": "TopRight", "showTitle": False, "labelColor": c(SOFT), "fontSize": 11, "fontFamily": FONT}],
                "labels": [{"color": c(INK), "fontSize": 11, "fontFamily": FONT}]}},
            "textbox": {"*": off}, "actionButton": {"*": off}, "cardVisual": {"*": key_card},
            "slicer": {"*": off | {
                "header": [{"show": True, "fontColor": c(SOFT), "fontFamily": SEMI, "bold": False, "textSize": 10.5, "outline": "None"}],
                "items": [{"fontColor": c(INK), "background": c(WHITE), "fontFamily": FONT, "textSize": 11, "outline": "Frame", "outlineColor": c(LINE)}]}},
            "pivotTable": {"*": table}, "tableEx": {"*": table},
            "clusteredColumnChart": {"*": fixed}, "clusteredBarChart": {"*": fixed},
        }}


SVG = f'''<svg xmlns="http://www.w3.org/2000/svg" width="{WIDTH}" height="{HEIGHT}" viewBox="0 0 {WIDTH} {HEIGHT}">
<rect width="{WIDTH}" height="{HEIGHT}" fill="{PAPER}"/><rect width="{WIDTH}" height="64" fill="{NAVY}"/>
<path d="M48 46 L64 18 L73 33 L78 25 L90 46 Z" fill="{SKY}"/>
<text x="104" y="40" font-family="Segoe UI, sans-serif" font-size="20" font-weight="700" fill="{WHITE}">Tarnfell Group</text>
<text x="262" y="40" font-family="Segoe UI, sans-serif" font-size="20" fill="{SKY}">Group finance</text></svg>'''
SVG_CHECKS = SVG.replace("</svg>", f'<rect y="64" width="{WIDTH}" height="6" fill="{AMBER}"/></svg>')


def write(path, content):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content if isinstance(content, str) else json.dumps(content, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")


if __name__ == "__main__":
    pages = [overview(), statement(), budget(), checks()]
    for page in pages:
        add_reset(page)
    definition = REPORT / "definition"
    for old in definition.rglob("*.json"):  # files only: OneDrive can lock a folder that is being deleted
        old.unlink()
    resources = REPORT / "StaticResources" / "RegisteredResources"
    write(resources / THEME, theme())
    write(resources / BACKGROUND, SVG)
    write(resources / BACKGROUND_CHECKS, SVG_CHECKS)
    write(REPORT / "definition.pbir", {"$schema": SCHEMA + "definitionProperties/2.0.0/schema.json", "version": "4.0",
                                       "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
    write(definition / "version.json", {"$schema": SCHEMA + "definition/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
    versions = {"visual": "2.6.0", "report": "3.1.0", "page": "2.3.0"}
    write(definition / "report.json", {
        "$schema": SCHEMA + "definition/report/3.3.0/schema.json",
        "themeCollection": {"baseTheme": {"name": BASE_THEME, "reportVersionAtImport": versions, "type": "SharedResources"},
                            "customTheme": {"name": THEME, "reportVersionAtImport": versions, "type": "RegisteredResources"}},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources", "items": [
                {"name": BASE_THEME, "path": f"BaseThemes/{BASE_THEME}.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources", "items": [
                {"name": THEME, "path": THEME, "type": "CustomTheme"}, {"name": BACKGROUND, "path": BACKGROUND, "type": "Image"},
                {"name": BACKGROUND_CHECKS, "path": BACKGROUND_CHECKS, "type": "Image"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "defaultFilterActionIsDataFilter": True,
                     "defaultDrillFilterOtherVisuals": True, "useEnhancedTooltips": True}})
    write(definition / "pages" / "pages.json", {"$schema": SCHEMA + "definition/pagesMetadata/1.0.0/schema.json",
                                                "pageOrder": [p.id for p in pages], "activePageName": pages[0].id})
    bookmarks = [reset_bookmark(page) for page in pages]
    write(definition / "bookmarks" / "bookmarks.json", {"$schema": SCHEMA + "definition/bookmarksMetadata/1.0.0/schema.json",
                                                        "items": [{"name": b["name"]} for b in bookmarks]})
    for bookmark in bookmarks:
        write(definition / "bookmarks" / f"{bookmark['name']}.bookmark.json", bookmark)
    for page in pages:
        extra_page = page.name == "Data checks"  # hidden: readers open it with the amber button
        picture = BACKGROUND_CHECKS if extra_page else BACKGROUND
        image = {"image": {"name": lit(picture), "scaling": lit("Normal"), "url": {"expr": {"ResourcePackageItem": {
            "PackageName": "RegisteredResources", "PackageType": 1, "ItemName": picture}}}}}
        write(definition / "pages" / page.id / "page.json", {
            "$schema": SCHEMA + "definition/page/2.0.0/schema.json", "name": page.id, "displayName": page.name,
            "displayOption": "FitToPage", "width": WIDTH, "height": HEIGHT,
            **({"visibility": "HiddenInViewMode"} if extra_page else {}),
            "objects": {"background": [props(image=image, transparency=lit(0.0))], "outspace": [props(color=solid(PAPER))]}})
        for visual in page.visuals:
            write(definition / "pages" / page.id / "visuals" / visual["name"] / "visual.json", visual)
    print(f"{len(pages)} pages, {sum(len(p.visuals) for p in pages)} visuals")
