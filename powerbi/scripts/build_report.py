"""CarSales report generator (PBIR) - exam TZ (2).docx. Run with this report closed in Power BI Desktop.

Pages: 1 Umumiy ko'rinish | 2 Brend va model (Brand View / Model View bookmarks) | 3 Narx va MMR
       + Model tafsiloti (drill-through) + Brend tooltip (report page tooltip)
Style: car-auction theme - asphalt rail with lane markings, road-sign typeface (Bahnschrift = DIN 1451).
"""
import json
import os
import shutil

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HERE = os.path.dirname(os.path.abspath(__file__))
NAME = "CarSales_Dashboard"
REP = os.path.join(ROOT, f"{NAME}.Report")
RP = os.path.join(REP, "definition")
BASE = "Fluent2-CY26SU12"
SCH = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/"

INK, MUTED, DIM, LINE = "#15181D", "#5B6470", "#8A93A0", "#E2E5E9"
BG, CARD, ASPHALT = "#F1F2F4", "#FFFFFF", "#15181D"
BLUE, RED, GREEN, AMBER, PURPLE = "#1C6E9E", "#D9480F", "#0F8F72", "#C08A00", "#7B55B5"
FONT, HEAD = "Segoe UI", "Bahnschrift"
THEME, BGIMG = "CarAuction", "rail.png"
USMAP = "usa.states.topo"
W, H, X0, CW, G = 1920, 1080, 156, 1740, 12
MT, S, CAL = "_Measures", "Sales", "Calendar"
SUB = "AQSh va Kanada ulgurji avtoauksionlari · 548 400 savdo · 2014-yil yanvar – 2015-yil iyul"


# ------------------------------------------------------------------ expressions
def raw(v):
    return {"expr": {"Literal": {"Value": v}}}


def lit(v):
    if isinstance(v, bool):
        return raw("true" if v else "false")
    if isinstance(v, (int, float)):
        return raw(f"{v}D")
    return raw("'" + v.replace("'", "''") + "'")


def color(c):
    return {"solid": {"color": lit(c)}}


def P(sel=None, **kw):
    out = {"properties": {k: v if isinstance(v, dict) else lit(v) for k, v in kw.items()}}
    if sel:
        out["selector"] = sel
    return [out]


DEF_ = {"id": "default"}


def src(entity=None, source=None):
    return {"SourceRef": {"Entity": entity} if entity else {"Source": source}}


def col(t, c, source=None):
    return {"Column": {"Expression": src(None if source else t, source), "Property": c}}


def mea(m, source=None):
    return {"Measure": {"Expression": src(None if source else MT, source), "Property": m}}


def pc(t, c, name=None, active=True):
    p = {"field": col(t, c), "queryRef": f"{t}.{c}", "nativeQueryRef": c}
    if active:
        p["active"] = True
    if name:
        p["displayName"] = name
    return p


def pm(m, name=None):
    p = {"field": mea(m), "queryRef": f"{MT}.{m}", "nativeQueryRef": m}
    if name:
        p["displayName"] = name
    return p


def sort(field, d="Descending"):
    return {"sort": [{"field": field, "direction": d}]}


def topn(key, t, c, m, n):
    inner = col(t, c, "t")
    return {"name": "top_" + key, "field": col(t, c), "type": "TopN", "filter": {
        "Version": 2, "From": [{"Name": "subquery", "Type": 2, "Expression": {"Subquery": {"Query": {
            "Version": 2, "From": [{"Name": "t", "Entity": t, "Type": 0}, {"Name": "m", "Entity": MT, "Type": 0}],
            "Select": [{**inner, "Name": "field"}],
            "OrderBy": [{"Direction": 2, "Expression": mea(m, "m")}], "Top": n}}}},
            {"Name": "t", "Entity": t, "Type": 0}],
        "Where": [{"Condition": {"In": {"Expressions": [inner], "Table": {"SourceRef": {"Source": "subquery"}}}}}]}}


def saved(t, c, value):
    return {"filter": {"Version": 2, "From": [{"Name": "p", "Entity": t, "Type": 0}],
                       "Where": [{"Condition": {"In": {"Expressions": [col(t, c, "p")],
                                                       "Values": [[raw(value)["expr"]]]}}}]}}


def val_color(t, c, value, hex_):
    return {"properties": {"fill": color(hex_)}, "selector": {"data": [{"scopeId": {"Comparison": {
        "ComparisonKind": 0, "Left": col(t, c), "Right": lit(value)["expr"]}}}]}}


# ------------------------------------------------------------------ page
class Page:
    def __init__(self, name, title, **extra):
        self.name, self.title, self.extra, self.vis, self.z = name, title, extra, [], 0
        self.w, self.h = extra.pop("size", (W, H))

    def add(self, key, vtype, box, query=None, objects=None, vco=None, filters=None, sort_=None, group=None, **kw):
        self.z += 100
        how = kw.pop("howCreated", None)
        v = {"visualType": vtype, **kw}
        if query:
            v["query"] = {"queryState": {r: (x if isinstance(x, dict) else {"projections": x})
                                         for r, x in query.items()}}
            if sort_:
                v["query"]["sortDefinition"] = sort_
        if objects:
            v["objects"] = objects
        if vco:
            v["visualContainerObjects"] = vco
        v["drillFilterOtherVisuals"] = True
        x, y, w, h = box
        doc = {"$schema": SCH + "visualContainer/2.4.0/schema.json", "name": key,
               "position": {"x": x, "y": y, "z": self.z, "width": w, "height": h, "tabOrder": self.z}, "visual": v}
        if how:
            doc["howCreated"] = how
        if filters:
            doc["filterConfig"] = {"filters": filters}
        if group:
            doc["parentGroupName"] = group
        self.vis.append(doc)

    def group(self, key, title, box, hidden):
        self.z += 100
        x, y, w, h = box
        doc = {"$schema": SCH + "visualContainer/2.4.0/schema.json", "name": key,
               "position": {"x": x, "y": y, "z": self.z, "width": w, "height": h, "tabOrder": self.z},
               "visualGroup": {"displayName": title, "groupMode": "ScaleMode"}}
        if hidden:
            doc["isHidden"] = True
        self.vis.append(doc)


# ------------------------------------------------------------------ visual helpers
NOBOX = {"background": P(show=False), "border": P(show=False), "title": P(show=False), "visualHeader": P(show=False)}


def ttl(text, sub=None, tip=None):
    d = {"title": P(show=True, text=text, fontSize=13, bold=True, fontColor=color(INK), fontFamily=HEAD),
         "subTitle": P(show=True, text=sub, fontSize=10, fontColor=color(MUTED)) if sub else P(show=False)}
    if tip:
        d["visualTooltip"] = P(show=True, type="Canvas", section=tip)
    return d


def text(p, key, box, runs, group=None):
    paras = [{"textRuns": [{"value": t, "textStyle": {"fontSize": f"{sz}pt", "color": c, "fontFamily": f,
                                                      **({"fontWeight": "bold"} if bold else {})}}]}
             for t, sz, c, f, bold in runs]
    p.add(key, "textbox", box, objects={"general": [{"properties": {"paragraphs": paras}}]}, vco=NOBOX, group=group)


def button(p, key, box, label, link, active=False, dark=True, group=None):
    fg = "#FFFFFF" if (dark or active) else INK
    p.add(key, "actionButton", box, objects={
        "icon": P(DEF_, shapeType="blank"),
        "text": P(show=True) + P(DEF_, text=label, fontSize=11, bold=active, fontColor=color(fg), fontFamily=HEAD),
        "outline": P(show=False) if (dark or active) else P(show=True) + P(DEF_, lineColor=color("#C9CED6"), weight=1),
        "fill": (P(show=True) + P(DEF_, fillColor=color(RED if active else (ASPHALT if dark else CARD)), transparency=0))},
        vco={"visualLink": link, "background": P(show=False), "border": P(show=False), "title": P(show=False)},
        group=group, howCreated="InsertVisualButton")


def kpi(p, key, box, m, label, accent=BLUE, size=26, units=None, prec=None):
    value = P(DEF_, bold=True, fontSize=size, horizontalAlignment="left", fontColor=color(INK), fontFamily=HEAD)
    if units is not None:
        value += P({"metadata": f"{MT}.{m}"}, labelDisplayUnits=units,
                   **({"labelPrecision": raw(f"{prec}L")} if prec is not None else {}))
    p.add(key, "cardVisual", box, {"Data": [pm(m)]}, {
        "outline": P(DEF_, show=False), "divider": P(DEF_, show=False), "fillCustom": P(show=False),
        "layout": P(DEF_, backgroundShow=False), "label": P(DEF_, show=False), "value": value,
        "accentBar": P(DEF_, show=True, color=color(accent), width=raw("4L"))},
        {"title": P(show=True, text=label, fontSize=11, fontColor=color(MUTED), titleWrap=True), "subTitle": P(show=False),
         "padding": P(top=8, bottom=4, left=14, right=8), "background": P(show=True, color=color(CARD), transparency=0), "border": P(show=True, color=color(LINE), radius=8, width=1)})


def slicer(p, key, box, t, c, header, mode="Dropdown", sync=True, extra=None, save=None, group=None, single=False):
    ob = {"data": P(mode=mode), "header": P(show=bool(header), text=header or "", fontColor=color(MUTED), textSize=10),
          "items": P(textSize=10, fontColor=color(INK)),
          "selection": P(selectAllCheckboxEnabled=not single, singleSelect=single, strictSingleSelect=single),
          "general": P(orientation=raw("1D" if mode == "Basic" else "0D"), **({"filter": save} if save else {}),
                       **({"selfFilterEnabled": True} if c in ("model", "seller") else {}))}  # qidiruv maydoni
    ob.update(extra or {})
    kw = {"syncGroup": {"groupName": f"sync_{c}", "fieldChanges": True, "filterChanges": True}} if sync else {}
    p.add(key, "slicer", box, {"Values": [pc(t, c)]}, ob,
          {"title": P(show=False), "padding": P(top=4, bottom=4, left=8, right=8), "background": P(show=True, color=color(CARD), transparency=0), "border": P(show=True, color=color(LINE), radius=8, width=1)}, group=group, **kw)


def axes(cat=False, val=False, vshow=True):
    return {"categoryAxis": P(showAxisTitle=cat, labelColor=color(MUTED), fontSize=10),
            "valueAxis": P(show=vshow, showAxisTitle=val, labelColor=color(MUTED), fontSize=9)}


def bars(fill=BLUE, labels=True, vshow=False, units=None, prec=None, **more):
    lab = {} if units is None else {"labelDisplayUnits": units, "labelPrecision": raw(f"{prec}L")}
    return {**axes(vshow=vshow), "labels": P(show=labels, fontSize=10, color=color(INK), **lab),
            "dataPoint": P(fill=color(fill)), "legend": P(show=False), **more}


FX = [{"properties": {"fill": {"solid": {"color": {"expr": mea("Deviation Color")}}}},
       "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}]
TABLE = {"values": P(fontSize=11, fontColorPrimary=color(INK), backColorPrimary=color(CARD),
                     fontColorSecondary=color(INK), backColorSecondary=color("#F7F8F9")),
         "columnHeaders": P(fontSize=10, bold=True, fontColor=color(MUTED), backColor=color(CARD), wordWrap=True),
         "grid": P(gridHorizontal=True, gridHorizontalColor=color(LINE), gridVertical=False, rowPadding=3)}

NAV = [("umumiy", "Umumiy\nko'rinish"), ("brend", "Brend\nva model"), ("narx", "Narx\nva MMR")]


def widths(pairs):
    return {"columnWidth": [x for ref, w in pairs for x in P({"metadata": ref}, value=w)]}


def frame(p, title, slicers=True):
    text(p, "sarlavha", (X0 - 8, 8, 1100, 66), [(title, 24, INK, HEAD, True), (SUB, 10, MUTED, FONT, False)])
    for i, (nm, lab) in enumerate(NAV):
        button(p, f"nav_{nm}", (10, 120 + i * 72, 112, 60), lab.replace("\n", " "),
               P(show=True, type="PageNavigation", navigationSection=nm), active=nm == p.name)
    if slicers:
        slicer(p, "sl_sana", (X0, 78, 300, 68), CAL, "Date", "Savdo sanasi", "Between", extra={"slider": P(show=False)})
        w = (CW - 300 - 8 * 8) / 8
        for i, (t, c, h) in enumerate([(S, "make", "Make"), (S, "model", "Model"), (S, "year", "Yil (mashina)"),
                                       (S, "body", "Body (kuzov)"), (S, "transmission", "Transmission"),
                                       (S, "color", "Rang"), ("State", "State Name", "Shtat"),
                                       (S, "seller", "Sotuvchi")]):
            slicer(p, "sl_" + c.replace(" ", "_").lower(), (X0 + 308 + i * (w + 8), 78, w, 68), t, c, h)


TIP = "tt_brend"


# ------------------------------------------------------------------ 1. overview
def page_overview():
    p = Page("umumiy", "Umumiy ko'rinish")
    frame(p, "Avtomobil savdosi · Umumiy ko'rinish")
    kw = (CW - 5 * G) / 6
    for i, (m, l, a, u, pr) in enumerate([
        ("Total Sales Revenue", "Umumiy savdo daromadi", RED, 0, 2),
        ("Total Cars Sold", "Sotilgan avtomobillar", BLUE, 1, None),
        ("Average Selling Price", "O'rtacha sotish narxi", BLUE, 1, None),
        ("Average Car Condition", "O'rtacha holat (1–49)", BLUE, None, None),
        ("Average Odometer Reading", "O'rtacha odometr, milya", BLUE, 1, None),
        ("% Difference vs MMR", "Narx va MMR farqi", RED, None, None)]):
        kpi(p, f"kpi{i + 1}", (X0 + i * (kw + G), 156, kw, 106), m, l, a, units=u, prec=pr)
    p.add("trend", "lineChart", (X0, 274, 1000, 386),
          {"Category": {"projections": [pc(CAL, "Year Month")],
                        "fieldParameters": [{"parameterExpr": col("Trend davri", "Trend davri"), "index": 0, "length": 1}],
                        "showAll": True},
           "Y": [pm("Total Sales Revenue", "Daromad")],
           "Tooltips": [pm("Total Cars Sold", "Sotilgan"), pm("Revenue MoM %", "Oldingi oyga nisbatan")]},
          {**axes(), "lineStyles": P(strokeWidth=3, showMarker=True, markerSize=7, lineChartType="linear"), "dataPoint": P(fill=color(RED)),
           "labels": P(show=True, fontSize=10, color=color(INK), labelDisplayUnits=1000000, labelPrecision=raw("0L")), "legend": P(show=False)},
          ttl("Savdo trendi", "2014-yil mart–noyabrda datada savdo yo'q"))
    slicer(p, "sl_davr", (X0 + 740, 280, 250, 46), "Trend davri", "Trend davri", None, "Basic", sync=False, single=True,
           save=saved("Trend davri", "Trend davri Fields", "'''Calendar''[Year Month]'"),
           extra={"general": P(orientation=raw("1D"), filter=saved("Trend davri", "Trend davri Fields",
                                                                   "'''Calendar''[Year Month]'"))})
    # Shape map: built-in US state shapes, needs no sign-in (Azure Maps does). Canada and Puerto Rico have no shape in it.
    p.add("xarita", "shapeMap", (X0 + 1000 + G, 274, CW - 1000 - G, 386),
          {"Category": [pc("State", "State Name", "Shtat")], "Value": [pm("Total Cars Sold", "Sotilgan")],
           "Tooltips": [pm("Total Sales Revenue", "Daromad"), pm("% Difference vs MMR", "MMR dan farqi")]},
          {"shape": [{"properties": {"map": {"geoJson": {
              "type": lit("shared"), "name": lit(USMAP),
              "content": {"expr": {"ResourcePackageItem": {"PackageName": "SharedResources", "PackageType": 2,
                                                           "ItemName": USMAP}}}}},
              "projectionEnum": lit("albersUsa")}}],
           "defaultColors": P(defaultShow=True, defaultColor=color("#E9EBEE"), borderColor=color("#FFFFFF"), borderThickness=1),
           "legend": P(show=False),
           "dataPoint": [{"properties": {"fill": {"solid": {"color": {"expr": {"FillRule": {
               "Input": mea("Total Cars Sold"), "FillRule": {"linearGradient2": {
                   "min": {"color": lit("#C3DAE8")["expr"]}, "max": {"color": lit("#0D4468")["expr"]},
                   "nullColoringStrategy": {"strategy": lit("asZero")["expr"]}}}}}}}}},
               "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}]},
          ttl("Shtatlar bo'yicha savdo", "to'q rang — ko'p sotilgan; Kanada va Puerto-Riko (savdoning 1,4%) xaritada yo'q"))
    y, h = 672, 392
    p.add("top5", "clusteredBarChart", (X0, y, 540, h),
          {"Category": [pc(S, "make", "Brend")], "Y": [pm("Total Cars Sold", "Sotilgan")]},
          bars(BLUE), ttl("Top 5 brend: savdo hajmi", "sotilgan avtomobillar soni", TIP),
          [topn("top5", S, "make", "Total Cars Sold", 5)], sort(mea("Total Cars Sold")))
    body = [("Sedan", BLUE), ("SUV", RED), ("Pickup", GREEN), ("Hatchback", AMBER), ("Minivan", PURPLE),
            ("Coupe", "#7F8B99"), ("Wagon", "#97A1AD"), ("Convertible", "#AEB6C0"), ("Van", "#C4CAD1"),
            ("Noma'lum", "#DADEE3")]
    p.add("donut", "donutChart", (X0 + 540 + G, y, 560, h),
          {"Category": [pc(S, "Body Group", "Kuzov")], "Y": [pm("Total Cars Sold", "Sotilgan")]},
          {"dataPoint": [val_color(S, "Body Group", b, c) for b, c in body],
           "labels": P(show=True, labelStyle="Category, percent of total", fontSize=10, color=color(INK)),
           "legend": P(show=False), "slices": P(innerRadiusRatio=62)},
          ttl("Kuzov turi bo'yicha taqsimot", "45 xil nom 10 guruhga yig'ilgan"), sort_=sort(mea("Total Cars Sold")))
    p.add("treemap", "treemap", (X0 + 1100 + 2 * G, y, CW - 1100 - 2 * G, h),
          {"Group": [pc(S, "seller", "Sotuvchi")], "Values": [pm("Total Sales Revenue", "Daromad")]},
          {"dataPoint": [{"properties": {"fill": {"solid": {"color": {"expr": mea("Bitta rang")}}}},
                          "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}],
           "labels": P(show=True, fontSize=10, color=color("#FFFFFF")),
           "legend": P(show=False)},
          ttl("Sotuvchilar daromad ulushi", "daromadi eng katta 15 sotuvchi"),
          [topn("treemap", S, "seller", "Total Sales Revenue", 15)])
    return p


# ------------------------------------------------------------------ 2. brand / model
BV, MV = "grp_brend", "grp_model"


def page_brand():
    p = Page("brend", "Brend va model")
    frame(p, "Avtomobil savdosi · Brend va model")
    box, hgt = (X0, 14, CW, 1050), 1050

    def toggle(g, brand):
        for j, (lab, bm, act) in enumerate([("Brend ko'rinishi", "bm_brend", brand), ("Model ko'rinishi", "bm_model", not brand)]):
            button(p, f"{g}_b{j + 1}", (CW - 372 + j * 190, 4, 182, 44), lab,
                   P(show=True, type="Bookmark", bookmark=bm), active=act, dark=False, group=g)

    p.group(BV, "Brand View", box, False)
    toggle(BV, True)
    y1, h1, y2 = 142, 446, 600
    h2 = hgt - y2
    p.add("br_narx", "clusteredColumnChart", (0, y1, 1160, h1),
          {"Category": [pc(S, "make", "Brend")], "Y": [pm("Avg Selling Price by Make", "O'rtacha narx")]},
          bars(BLUE, units=1000, prec=1), ttl("Brendlar bo'yicha o'rtacha sotish narxi", "eng ko'p sotilgan 15 brend", TIP),
          [topn("br_narx", S, "make", "Total Cars Sold", 15)], sort(mea("Avg Selling Price by Make")), BV)
    p.add("br_trans", "clusteredColumnChart", (1160 + G, y1, CW - 1160 - G, h1),
          {"Category": [pc(S, "transmission", "Transmissiya")], "Y": [pm("Sales by Transmission Type", "Daromad")],
           "Tooltips": [pm("Total Cars Sold", "Sotilgan"), pm("Average Selling Price", "O'rtacha narx")]},
          bars(BLUE), ttl("Transmissiya turi bo'yicha savdo", "daromad, $"), None,
          sort(mea("Sales by Transmission Type")), BV)
    p.add("br_holat", "clusteredBarChart", (0, y2, 864, h2),
          {"Category": [pc(S, "Body Group", "Kuzov")], "Y": [pm("Avg Condition by Body Type", "O'rtacha holat")]},
          bars(BLUE), ttl("Kuzov turi bo'yicha o'rtacha holat", "condition ustuni, 1–49 shkala"), None,
          sort(mea("Avg Condition by Body Type")), BV)
    p.add("br_daromad", "clusteredBarChart", (864 + G, y2, CW - 864 - G, h2),
          {"Category": [pc(S, "make", "Brend")], "Y": [pm("Total Sales Revenue", "Daromad")]},
          bars(BLUE), ttl("Brendlar bo'yicha daromad", "eng katta 10 brend", TIP),
          [topn("br_daromad", S, "make", "Total Sales Revenue", 10)], sort(mea("Total Sales Revenue")), BV)

    p.group(MV, "Model View", box, True)
    toggle(MV, False)
    p.add("md_matrix", "pivotTable", (0, y1, 850, hgt - y1),
          {"Rows": [pc(S, "make", "Brend"), pc(S, "model", "Model", active=False)],
           "Values": [pm("Total Cars Sold", "Sotilgan"), pm("Total Sales Revenue", "Daromad"),
                      pm("Average Selling Price", "O'rtacha narx"), pm("% Difference vs MMR", "MMR farqi"),
                      pm("Model Rank", "Reyting")]},
          {**TABLE, "rowHeaders": P(fontSize=11, fontColor=color(INK), backColor=color(CARD), showExpandCollapseButtons=True),
           "subTotals": P(rowSubtotals=True), **widths([
               (f"{S}.make", 200), (f"{MT}.Total Cars Sold", 110), (f"{MT}.Total Sales Revenue", 160),
               (f"{MT}.Average Selling Price", 120), (f"{MT}.% Difference vs MMR", 100), (f"{MT}.Model Rank", 90)])},
          ttl("Make va Model bo'yicha savdo xulosasi", "+ belgisi modelni ochadi; o'ng tugma → drill-through"), None,
          sort(mea("Total Cars Sold")), MV)
    p.add("md_tree", "decompositionTreeVisual", (850 + G, y1, CW - 850 - G, h1),
          {"Analyze": [pm("Total Cars Sold", "Sotilgan")],
           "ExplainBy": [pc(S, "make", "Make"), pc(S, "model", "Model"), pc(S, "year", "Yil")]},
          {"dataBars": P(positiveBarColor=color(BLUE)), "tree": P(density="Default")},
          ttl("Decomposition tree: Make → Model → Yil", "brend yoki modelni bosing — keyingi daraja ochiladi"), None,
          sort(mea("Total Cars Sold")), MV, expansionStates=[{
              "roles": ["ExplainBy"],
              "levels": [{"queryRefs": [f"{S}.{c}"], "isCollapsed": True, "isPinned": True,
                          **({"identityKeys": [col(S, c)]} if c != "year" else {})} for c in ("make", "model", "year")],
              "root": {"children": [{"identityValues": [lit("Ford")["expr"]], "isToggled": True, "children": [
                  {"identityValues": [lit("F-150")["expr"]], "isToggled": True}]}]}}])
    p.add("md_top", "clusteredBarChart", (850 + G, y2, CW - 850 - G, h2),
          {"Category": [pc(S, "model", "Model")], "Y": [pm("Total Cars Sold", "Sotilgan")],
           "Tooltips": [pm("Model Rank", "Reyting (RANKX)"), pm("Average Selling Price", "O'rtacha narx")]},
          bars(BLUE), ttl("Eng ko'p sotilgan 10 model", "RANKX reytingi tooltipda"),
          [topn("md_top", S, "model", "Total Cars Sold", 10)], sort(mea("Total Cars Sold")), MV)
    return p


# ------------------------------------------------------------------ 3. price vs MMR
def page_mmr():
    p = Page("narx", "Narx va MMR")
    frame(p, "Avtomobil savdosi · Narx va MMR")
    kw = (CW - 3 * G) / 4
    for i, (m, l, a, u, pr) in enumerate([
        ("% Above MMR Price", "MMR dan yuqori sotilganlar ulushi", GREEN, None, None),
        ("Cars Sold Above MMR", "MMR dan yuqori sotilgan avtomobillar", GREEN, 1, None),
        ("Price Deviation from MMR", "MMR dan jami og'ish (variance)", RED, 0, 1),
        ("Price Deviation per Car", "Bitta avtomobilga og'ish", RED, 1, None)]):
        kpi(p, f"mkpi{i + 1}", (X0 + i * (kw + G), 156, kw, 106), m, l, a, units=u, prec=pr)
    slicer(p, "sl_marja", (X0, 274, kw, 112), "MMR Margin", "MMR Margin", "What-if: MMR marjasi, ±", "Single", sync=False,
           extra={"data": P(mode="Single", numericStart=0.05)},
           save={"filter": {"Version": 2, "From": [{"Name": "p", "Entity": "MMR Margin", "Type": 0}], "Where": [{"Condition": {
               "Comparison": {"ComparisonKind": 0, "Left": col("MMR Margin", "MMR Margin", "p"), "Right": raw("0.05D")["expr"]}}}]}})
    cls = [("Underpriced", RED), ("Fair", "#97A1AD"), ("Overpriced", GREEN)]
    p.add("sinf", "donutChart", (X0, 274 + 112 + G, kw, 386 - 112 - G),
          {"Category": [pc("Price Class", "Price Class", "Sinf")], "Y": [pm("Cars by Price Class", "Avtomobil")]},
          {"dataPoint": [val_color("Price Class", "Price Class", a, c) for a, c in cls],
           "labels": P(show=True, labelStyle="Category, percent of total", fontSize=10, color=color(INK)),
           "legend": P(show=False), "slices": P(innerRadiusRatio=62)},
          ttl("Narx tasnifi", "Fair — tanlangan marja ichida"))
    p.add("og_brend", "clusteredColumnChart", (X0 + kw + G, 274, CW - kw - G, 386),
          {"Category": [pc(S, "make", "Brend")], "Y": [pm("% Difference vs MMR", "MMR dan farqi")]},
          {**bars(), "dataPoint": FX}, ttl("Brendlar bo'yicha narxning MMR dan og'ishi",
                                           "eng ko'p sotilgan 20 brend; yashil — MMR dan yuqori, qizil — past", TIP),
          [topn("og_brend", S, "make", "Total Cars Sold", 20)], sort(mea("% Difference vs MMR")))
    p.add("tb_model", "tableEx", (X0, 672, 1100, 392),
          {"Values": [pc(S, "make", "Brend", False), pc(S, "model", "Model", False), pm("Total Cars Sold", "Sotilgan"),
                      pm("Average Selling Price", "O'rtacha narx"), pm("Price Deviation per Car", "Og'ish, $"),
                      pm("% Difference vs MMR", "MMR farqi"), pm("% Above MMR Price", "MMR dan yuqori"),
                      pm("Price Status", "Tasnif")]},
          {**TABLE, "total": P(totals=False), **widths([
              (f"{S}.make", 150), (f"{S}.model", 190), (f"{MT}.Total Cars Sold", 110), (f"{MT}.Average Selling Price", 130),
              (f"{MT}.Price Deviation per Car", 110), (f"{MT}.% Difference vs MMR", 110), (f"{MT}.% Above MMR Price", 130),
              (f"{MT}.Price Status", 105)])},
          ttl("Modellar: narx va MMR", "tasnif what-if marjasiga qarab o'zgaradi"), None, sort(mea("Total Cars Sold")))
    p.add("narx_kat", "clusteredColumnChart", (X0 + 1100 + G, 672, CW - 1100 - G, 392),
          {"Category": [pc(S, "Price Category", "Narx toifasi")], "Y": [pm("Total Cars Sold", "Sotilgan")],
           "Tooltips": [pm("% Difference vs MMR", "MMR dan farqi"), pm("% Above MMR Price", "MMR dan yuqori")]},
          bars(BLUE, units=1, prec=0), ttl("Narx toifalari", "Low < $10 000 · Medium $10 000–20 000 · High > $20 000"), None,
          sort(col(S, "Price Category"), "Ascending"))
    return p


# ------------------------------------------------------------------ drill-through + tooltip
def title_card(p, key, box, size):
    p.add(key, "card", box, {"Values": [pm("Selected Car Title")]},
          {"labels": P(fontSize=size, color=color(INK), fontFamily=HEAD), "categoryLabels": P(show=False)}, NOBOX)


def page_drill():
    fl = [{"name": f"dt_{c}", "field": col(S, c), "type": "Categorical", "howCreated": "Drillthrough"}
          for c in ("make", "model")]
    p = Page("tafsilot", "Model tafsiloti", filterConfig={"filters": fl}, visibility="HiddenInViewMode",
             pageBinding={"name": "tafsilot_binding", "type": "Drillthrough", "parameters": [
                 {"name": f"prm_{c}", "boundFilter": f"dt_{c}", "fieldExpr": col(S, c)} for c in ("make", "model")]})
    frame(p, "Model tafsiloti", slicers=False)
    p.add("orqaga", "actionButton", (X0, 84, 150, 44), objects={
        "icon": P(DEF_, shapeType="back", lineColor=color(INK)),
        "text": P(show=True) + P(DEF_, text="Orqaga", fontSize=11, fontColor=color(INK), fontFamily=HEAD),
        "outline": P(show=True) + P(DEF_, lineColor=color("#C9CED6"), weight=1), "fill": P(show=False)},
        vco={"visualLink": P(show=True, type="Back"), "background": P(show=False), "border": P(show=False)},
        howCreated="InsertVisualButton")
    title_card(p, "dt_nom", (X0 + 170, 78, 900, 60), 24)
    kw = (CW - 5 * G) / 6
    for i, (m, l, a, u) in enumerate([
        ("Total Sales Revenue", "Daromad", RED, 0), ("Total Cars Sold", "Sotilgan", BLUE, 1),
        ("Average Selling Price", "O'rtacha narx", BLUE, 1), ("Average Car Condition", "O'rtacha holat", BLUE, None),
        ("Average Odometer Reading", "O'rtacha odometr", BLUE, 1), ("% Difference vs MMR", "Narx va MMR farqi", RED, None)]):
        kpi(p, f"dkpi{i + 1}", (X0 + i * (kw + G), 156, kw, 106), m, l, a, units=u, prec=1 if u == 0 else None)
    p.add("dt_model", "clusteredBarChart", (X0, 274, 640, 790),
          {"Category": [pc(S, "model", "Model")], "Y": [pm("Total Cars Sold", "Sotilgan")]}, bars(BLUE),
          ttl("Modellar", "tanlangan brend ichida eng ko'p sotilgan 15 model"),
          [topn("dt_model", S, "model", "Total Cars Sold", 15)], sort(mea("Total Cars Sold")))
    p.add("dt_trend", "lineChart", (X0 + 640 + G, 274, CW - 640 - G, 386),
          {"Category": [pc(CAL, "Year Month")], "Y": [pm("Total Cars Sold", "Sotilgan")]},
          {**axes(), "lineStyles": P(strokeWidth=3, showMarker=True, markerSize=7, lineChartType="linear"), "dataPoint": P(fill=color(RED)),
           "labels": P(show=True, fontSize=10, color=color(INK), labelDisplayUnits=1, labelPrecision=raw("0L")), "legend": P(show=False)},
          ttl("Oylik savdo"), sort_=sort(col(CAL, "Year Month"), "Ascending"))
    p.add("dt_yil", "tableEx", (X0 + 640 + G, 672, CW - 640 - G, 392),
          {"Values": [pc(S, "model", "Model", False), pc(S, "year", "Yil", False), pm("Total Cars Sold", "Sotilgan"),
                      pm("Average Selling Price", "O'rtacha narx"), pm("Average Car Condition", "Holat"),
                      pm("Average Odometer Reading", "Odometr"), pm("% Difference vs MMR", "MMR farqi")]},
          {**TABLE, "total": P(totals=False), **widths([
              (f"{S}.model", 230), (f"{S}.year", 90), (f"{MT}.Total Cars Sold", 130), (f"{MT}.Average Selling Price", 160),
              (f"{MT}.Average Car Condition", 110), (f"{MT}.Average Odometer Reading", 150),
              (f"{MT}.% Difference vs MMR", 130)])}, ttl("Model va yil bo'yicha tafsilot"), None, sort(mea("Total Cars Sold")))
    return p


def page_tip():
    p = Page(TIP, "Brend tooltip", size=(380, 250), displayOption="ActualSize", visibility="HiddenInViewMode",
             type="Tooltip", pageBinding={"name": TIP + "_binding", "type": "Tooltip", "parameters": []})
    title_card(p, "tt_nom", (10, 6, 360, 44), 16)
    for i, (m, l, a, u) in enumerate([("Total Cars Sold", "Sotilgan", BLUE, 1), ("Total Sales Revenue", "Daromad", RED, 0),
                                      ("Average Selling Price", "O'rtacha narx", BLUE, 1),
                                      ("% Difference vs MMR", "MMR farqi", RED, None)]):
        kpi(p, f"tt{i + 1}", (10 + (i % 2) * 182, 56 + (i // 2) * 94, 178, 88), m, l, a, 16, u, 1 if u == 0 else None)
    return p


# ------------------------------------------------------------------ theme, background, write
def theme():
    with open(os.path.join(HERE, BASE + ".json"), encoding="utf-8") as f:
        t = json.load(f)
    t["name"] = THEME
    t["dataColors"] = [BLUE, RED, GREEN, AMBER, PURPLE, "#7F8B99", "#97A1AD", "#AEB6C0"]
    t.update({"foreground": INK, "foregroundNeutralSecondary": MUTED, "foregroundNeutralTertiary": DIM,
              "background": CARD, "backgroundLight": BG, "backgroundNeutral": LINE, "tableAccent": RED,
              "good": GREEN, "bad": RED, "neutral": AMBER})
    vs = t.setdefault("visualStyles", {})
    st = vs.setdefault("*", {}).setdefault("*", {})
    st["background"] = [{"show": True, "transparency": 0, "color": {"solid": {"color": CARD}}}]
    st["border"] = [{"show": True, "width": 1, "radius": 8, "color": {"solid": {"color": LINE}}}]
    for ax in ("categoryAxis", "valueAxis"):
        st[ax] = [dict((st.get(ax) or [{}])[0], gridlineColor={"solid": {"color": LINE}},
                       labelColor={"solid": {"color": MUTED}})]
    st["title"] = [{"show": True, "titleWrap": True, "fontColor": {"solid": {"color": INK}}}]
    return t


def rail():
    from PIL import Image, ImageDraw, ImageFont
    k = 2
    im = Image.new("RGB", (W * k, H * k), BG)
    d = ImageDraw.Draw(im)
    d.rectangle([0, 0, 132 * k, H * k], fill=ASPHALT)
    # number-plate badge
    d.rounded_rectangle([14 * k, 22 * k, 118 * k, 78 * k], 8 * k, fill="#FFFFFF")
    d.rounded_rectangle([17 * k, 25 * k, 115 * k, 75 * k], 6 * k, outline=ASPHALT, width=2 * k)
    f = ImageFont.truetype("C:/Windows/Fonts/bahnschrift.ttf", 25 * k)
    f2 = ImageFont.truetype("C:/Windows/Fonts/bahnschrift.ttf", 9 * k)
    d.text((66 * k, 45 * k), "CAR 24", font=f, fill=ASPHALT, anchor="mm")
    d.text((66 * k, 66 * k), "AUCTION SALES", font=f2, fill=RED, anchor="mm")
    # lane markings
    for y in range(640, H + 60, 84):
        d.rounded_rectangle([61 * k, y * k, 71 * k, (y + 48) * k], 2 * k, fill="#E9B949")
    im.resize((W, H), Image.LANCZOS).save(os.path.join(REP, "StaticResources", "RegisteredResources", BGIMG))


def dump(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")


def build(extra_pages=()):
    if os.path.isdir(RP):
        shutil.rmtree(RP)
    rv = {"visual": "2.4.0", "report": "3.5.0", "page": "2.1.0"}
    dump(os.path.join(REP, "definition.pbir"),
         {"version": "4.0", "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
    dump(os.path.join(REP, ".platform"), {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "Report", "displayName": NAME},
        "config": {"version": "2.0", "logicalId": "5d1c7a40-9be3-4f0c-8a55-2e6f3b7c9d10"}})
    st = os.path.join(REP, "StaticResources")
    os.makedirs(os.path.join(st, "SharedResources", "BaseThemes"), exist_ok=True)
    shutil.copy(os.path.join(HERE, BASE + ".json"), os.path.join(st, "SharedResources", "BaseThemes"))
    os.makedirs(os.path.join(st, "SharedResources", "Shapemaps"), exist_ok=True)
    shutil.copy(os.path.join(HERE, USMAP + ".json"), os.path.join(st, "SharedResources", "Shapemaps"))
    dump(os.path.join(st, "RegisteredResources", THEME + ".json"), theme())
    rail()
    dump(os.path.join(RP, "version.json"), {"$schema": SCH + "versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
    dump(os.path.join(RP, "report.json"), {
        "$schema": SCH + "report/3.5.0/schema.json",
        "themeCollection": {"baseTheme": {"name": BASE, "reportVersionAtImport": rv, "type": "SharedResources"},
                            "customTheme": {"name": THEME + ".json", "reportVersionAtImport": rv, "type": "RegisteredResources"}},
        "objects": {"section": P(verticalAlignment="Top"), "outspacePane": P(expanded=False)},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources",
             "items": [{"name": BASE, "path": f"BaseThemes/{BASE}.json", "type": "BaseTheme"},
                       {"name": USMAP, "path": f"Shapemaps/{USMAP}.json", "type": "ShapeMap"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources",
             "items": [{"name": THEME + ".json", "path": THEME + ".json", "type": "CustomTheme"},
                       {"name": BGIMG, "path": BGIMG, "type": "Image"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized",
                     "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True, "useEnhancedTooltips": True,
                     "useDefaultAggregateDisplayName": True}})
    pages = [page_overview(), page_brand(), page_mmr(), *extra_pages, page_drill(), page_tip()]
    for p in pages:
        bg = {"color": color(BG if p.name != TIP else CARD), "transparency": 0}
        if p.name != TIP:
            bg["image"] = {"image": {"name": lit(BGIMG), "scaling": lit("Fit"), "url": {"expr": {"ResourcePackageItem": {
                "PackageName": "RegisteredResources", "PackageType": 1, "ItemName": BGIMG}}}}}
        dump(os.path.join(RP, "pages", p.name, "page.json"), {
            "$schema": SCH + "page/2.1.0/schema.json", "name": p.name, "displayName": p.title,
            "displayOption": "FitToPage", "height": p.h, "width": p.w,
            "objects": {"background": P(**bg), "outspace": P(color=color(BG), transparency=0)}, **p.extra})
        for v in p.vis:
            dump(os.path.join(RP, "pages", p.name, "visuals", v["name"], "visual.json"), v)
    dump(os.path.join(RP, "pages", "pages.json"), {"$schema": SCH + "pagesMetadata/1.1.0/schema.json",
                                                   "pageOrder": [p.name for p in pages], "activePageName": "umumiy"})
    for nm, ti, brand in (("bm_brend", "Brand View", True), ("bm_model", "Model View", False)):
        dump(os.path.join(RP, "bookmarks", nm + ".bookmark.json"), {
            "$schema": SCH + "bookmark/2.2.0/schema.json", "displayName": ti, "name": nm,
            "options": {"targetVisualNames": [], "suppressData": True},
            "explorationState": {"version": "1.3", "activeSection": "brend", "sections": {"brend": {
                "visualContainers": {}, "visualContainerGroups": {BV: {"isHidden": not brand}, MV: {"isHidden": brand}}}}}})
    dump(os.path.join(RP, "bookmarks", "bookmarks.json"), {"$schema": SCH + "bookmarksMetadata/1.0.0/schema.json",
                                                           "items": [{"name": "bm_brend"}, {"name": "bm_model"}]})
    dump(os.path.join(ROOT, NAME + ".pbip"), {"version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
                                              "settings": {"enableAutoRecovery": True}})
    print("report written:", len(pages), "pages,", sum(len(p.vis) for p in pages), "visuals")


if __name__ == "__main__":
    build()
