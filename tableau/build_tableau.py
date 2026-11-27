# -*- coding: utf-8 -*-
"""
Part 4b: Tableau dashboard.

Writes tableau/Access_Review_Dashboard.twbx (Tableau workbook + data packed together).
Data comes from tableau/access_summary.csv and tableau/risk_heat_map.csv
(made by src/prepare_tableau_data.py).

Run from the project folder:
    python3 tableau/build_tableau.py
"""
import csv
import io
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from tableauhyperapi import (HyperProcess, Telemetry, Connection, CreateMode, TableDefinition,
                             TableName, SqlType, Inserter)

HERE = Path(__file__).resolve().parent
TWB_NAME = "Access_Review_Dashboard.twb"
TWBX = HERE / "Access_Review_Dashboard.twbx"

# ---------- theme: same as the Reyes capstone dashboard ----------
# purple scale for low -> high, traffic-light colours for risk levels,
# deep purple KPI numbers, grey subtitles, white background
CREAM = "#ffffff"          # page background (white, like Reyes)
WHITE = "#ffffff"          # chart cards
HEADER = "#ffffff"         # no coloured title bar
INK = "#2E1F5E"            # deep purple titles
MUTED = "#6b6580"          # grey subtitles and notes
DEEP_PURPLE = "#2E1F5E"
PURPLE = "#5B3FA8"
LAVENDER = "#C9BFE6"
TEAL = PURPLE              # manager bars
TERRACOTTA = DEEP_PURPLE   # department bars
KPI_INK = DEEP_PURPLE
KPI_TEAL = DEEP_PURPLE
KPI_CORAL = "#B23A3A"      # P1 number in red, like the Reyes 'Red' band
LEVEL_COLORS = {"Critical": "#B23A3A", "High": "#D98E04", "Medium": "#D9A404", "Low": "#3E8E5E"}
PRIORITY_COLORS = {"P1 - Review first": DEEP_PURPLE, "P2 - Review this quarter": PURPLE,
                   "P3 - Routine review": LAVENDER}
BASELINE_COLORS = {"Outside baseline": DEEP_PURPLE, "Within baseline": LAVENDER,
                   "Not assessed (small department)": "#d6d3dc"}


def uid():
    return '{%s}' % str(uuid.uuid4()).upper()


def q(text):
    """Escape text for an XML attribute."""
    return escape(str(text), {"'": "&apos;", '"': "&quot;"})


# =====================================================================
# Data sources
# =====================================================================
class DataSource:
    def __init__(self, key, caption, csv_name, columns):
        # columns: list of (name, datatype, role, type)
        self.key = key
        self.name = "federated." + key
        self.caption = caption
        self.csv_name = csv_name
        self.hyper_name = csv_name.replace(".csv", ".hyper")
        self.columns = columns
        self.calcs = []          # (id, caption, datatype, formula, format)
        self.color_maps = []     # (instance name, {value: color})

    def ref(self, instance):
        return "[%s].%s" % (self.name, instance)


access = DataSource("access", "Access Summary", "access_summary.csv", [
    ("Department", "string", "dimension", "nominal"),
    ("Manager", "string", "dimension", "nominal"),
    ("Baseline Status", "string", "dimension", "nominal"),
    ("Decision", "string", "dimension", "nominal"),
    ("Priority", "string", "dimension", "nominal"),
    ("Top Department", "string", "dimension", "nominal"),
    ("Top Manager", "string", "dimension", "nominal"),
    ("Requests", "integer", "measure", "quantitative"),
    ("Denied", "integer", "measure", "quantitative"),
])
access.calcs = [
    ("Calculation_101", "Denial Rate", "real", "SUM([Denied]) / SUM([Requests])", "p0.0%"),
    ("Calculation_102", "Grants to Review", "integer",
     "SUM(IF [Priority] <> 'Not in review queue' THEN [Requests] ELSE 0 END)", "n#,##0"),
    ("Calculation_103", "P1 Grants", "integer",
     "SUM(IF [Priority] = 'P1 - Review first' THEN [Requests] ELSE 0 END)", "n#,##0"),
    ("Calculation_104", "Approved Outside Baseline", "integer",
     "SUM(IF [Baseline Status] = 'Outside baseline' AND [Decision] = 'Approved' THEN [Requests] ELSE 0 END)", "n#,##0"),
]

heat = DataSource("heat", "Risk Heat Map", "risk_heat_map.csv", [
    ("Likelihood", "integer", "measure", "quantitative"),
    ("Likelihood Label", "string", "dimension", "nominal"),
    ("Impact", "integer", "measure", "quantitative"),
    ("Impact Label", "string", "dimension", "nominal"),
    ("Score", "integer", "measure", "quantitative"),
    ("Level", "string", "dimension", "nominal"),
    ("Risk Count", "integer", "measure", "quantitative"),
    ("Risk IDs", "string", "dimension", "nominal"),
])

DATASOURCES = [access, heat]


# field instances: (instance name, column, derivation, type, datatype, role, datasource)
def dim(ds, col):
    return ("[none:%s:nk]" % col, "[%s]" % col, "None", "nominal", "string", "dimension", ds)


def total(ds, col):
    return ("[sum:%s:qk]" % col, "[%s]" % col, "Sum", "quantitative", "integer", "measure", ds)


def calc(ds, calc_id):
    dtype = [c[2] for c in ds.calcs if c[0] == calc_id][0]
    return ("[usr:%s:qk]" % calc_id, "[%s]" % calc_id, "User", "quantitative", dtype, "measure", ds)


def r(i):
    return i[6].ref(i[0])


DEPT, MGR, BASE, DECISION, PRIORITY = (dim(access, c) for c in
                                       ["Department", "Manager", "Baseline Status", "Decision", "Priority"])
TOP_DEPT, TOP_MGR = dim(access, "Top Department"), dim(access, "Top Manager")
REQUESTS = total(access, "Requests")
DENIAL_RATE = calc(access, "Calculation_101")
TO_REVIEW = calc(access, "Calculation_102")
P1 = calc(access, "Calculation_103")
OUTSIDE_APPROVED = calc(access, "Calculation_104")
LIK_LABEL, IMP_LABEL = dim(heat, "Likelihood Label"), dim(heat, "Impact Label")
LEVEL, RISK_IDS = dim(heat, "Level"), dim(heat, "Risk IDs")
LIKELIHOOD, IMPACT = total(heat, "Likelihood"), total(heat, "Impact")

access.color_maps = [(PRIORITY[0], PRIORITY_COLORS), (BASE[0], BASELINE_COLORS)]
heat.color_maps = [(LEVEL[0], LEVEL_COLORS)]

REMOTE_TYPE = {"string": 129, "integer": 20, "real": 5}
AGG = {"string": "Count", "integer": "Sum", "real": "Sum"}


def metadata_records(ds, parent):
    out = []
    for k, (name, dtype, role, typ) in enumerate(ds.columns):
        out.append(
            "          <metadata-record class='column'>\n"
            "            <remote-name>%s</remote-name>\n"
            "            <remote-type>%d</remote-type>\n"
            "            <local-name>[%s]</local-name>\n"
            "            <parent-name>[%s]</parent-name>\n"
            "            <remote-alias>%s</remote-alias>\n"
            "            <ordinal>%d</ordinal>\n"
            "            <local-type>%s</local-type>\n"
            "            <aggregation>%s</aggregation>\n"
            "            <contains-null>true</contains-null>\n"
            "          </metadata-record>"
            % (name, REMOTE_TYPE[dtype], name, parent, name, k, dtype, AGG[dtype]))
    return "\n".join(out)


def datasource_xml(ds):
    table = ds.csv_name.replace(".csv", "#csv")
    csv_cols = "\n".join("            <column datatype='%s' name='%s' ordinal='%d' />" % (dt, n, k)
                         for k, (n, dt, role, typ) in enumerate(ds.columns))
    cols = "\n".join("      <column datatype='%s' name='[%s]' role='%s' type='%s' />" % (dt, n, role, typ)
                     for (n, dt, role, typ) in ds.columns)
    calcs = "\n".join(
        "      <column caption='%s' datatype='%s' default-format='%s' name='[%s]' role='measure' type='quantitative'>\n"
        "        <calculation class='tableau' formula='%s' />\n"
        "      </column>" % (q(cap), dt, q(fmt), cid, q(formula))
        for (cid, cap, dt, formula, fmt) in ds.calcs)
    styles = ""
    if ds.color_maps:
        rules = []
        for inst, mapping in ds.color_maps:
            maps = "\n".join("          <map to='%s'>\n            <bucket>&quot;%s&quot;</bucket>\n          </map>"
                             % (color, q(value)) for value, color in mapping.items())
            rules.append("        <encoding attr='color' field='%s' type='palette'>\n%s\n        </encoding>" % (inst, maps))
        styles = ("      <style>\n        <style-rule element='mark'>\n%s\n        </style-rule>\n      </style>"
                  % "\n".join(rules))
    return """    <datasource caption='{cap}' inline='true' name='{name}' version='18.1'>
      <connection class='federated'>
        <named-connections>
          <named-connection caption='{key}' name='textscan.{key}'>
            <connection class='textscan' directory='Data/Data' filename='{csv}' password='' server='' />
          </named-connection>
        </named-connections>
        <relation connection='textscan.{key}' name='{csv}' table='[{table}]' type='table'>
          <columns character-set='UTF-8' header='yes' locale='en_US' separator=','>
{csv_cols}
          </columns>
        </relation>
        <metadata-records>
{meta}
        </metadata-records>
      </connection>
      <aliases enabled='yes' />
{cols}
{calcs}
      <extract count='-1' enabled='true' units='records'>
        <connection access_mode='readonly' authentication='auth-none' author-locale='en_US' class='hyper' dbname='Data/Data/{hyper}' default-settings='yes' schema='Extract' sslmode='' tablename='Extract' username='tableau_internal_user'>
          <relation name='Extract' table='[Extract].[Extract]' type='table' />
          <metadata-records>
{meta_extract}
          </metadata-records>
        </connection>
      </extract>
{styles}
    </datasource>""".format(cap=q(ds.caption), name=ds.name, key=ds.key, csv=ds.csv_name, table=table,
                            csv_cols=csv_cols, meta=metadata_records(ds, ds.csv_name), cols=cols, calcs=calcs,
                            hyper=ds.hyper_name, meta_extract=metadata_records(ds, "Extract"), styles=styles)


# =====================================================================
# Worksheets
# =====================================================================
def deps(instances):
    by_ds = {}
    for i in instances:
        by_ds.setdefault(i[6].name, []).append(i)
    out = []
    for ds_name, items in by_ds.items():
        ds = items[0][6]
        lines, seen = [], set()
        for (iname, cname, deriv, typ, dtype, role, _) in items:
            if cname in seen:
                continue
            seen.add(cname)
            calc_row = [c for c in ds.calcs if "[%s]" % c[0] == cname]
            if calc_row:
                cid, cap, dt, formula, fmt = calc_row[0]
                lines.append("            <column caption='%s' datatype='%s' default-format='%s' name='%s' role='measure' type='quantitative'>\n"
                             "              <calculation class='tableau' formula='%s' />\n"
                             "            </column>" % (q(cap), dt, q(fmt), cname, q(formula)))
            else:
                lines.append("            <column datatype='%s' name='%s' role='%s' type='%s' />"
                             % (dtype, cname, role, "quantitative" if role == "measure" else typ))
        seen_inst = set()
        for (iname, cname, deriv, typ, dtype, role, _) in items:
            if iname in seen_inst:
                continue
            seen_inst.add(iname)
            lines.append("            <column-instance column='%s' derivation='%s' name='%s' pivot='key' type='%s' />"
                         % (cname, deriv, iname, typ))
        out.append("          <datasource-dependencies datasource='%s'>\n%s\n          </datasource-dependencies>"
                   % (ds_name, "\n".join(lines)))
    return "\n".join(out)


def keep_filter(instance, values, exclude=False):
    members = "\n".join("              <groupfilter function='member' level='%s' member='&quot;%s&quot;' />"
                        % (instance[0], q(v)) for v in values)
    if exclude:
        body = ("            <groupfilter function='except'>\n"
                "              <groupfilter function='level-members' level='%s' />\n%s\n"
                "            </groupfilter>" % (instance[0], members.replace("              <", "              <")))
    elif len(values) == 1:
        body = members.replace("              <", "            <", 1)
    else:
        body = "            <groupfilter function='union'>\n%s\n            </groupfilter>" % members
    return "          <filter class='categorical' column='%s'>\n%s\n          </filter>" % (r(instance), body)


def worksheet(name, title, instances, rows="", cols="", mark="Bar", encodings=None, filters=(),
              sort="", mark_color=None, table_style="", show_title=True):
    ds_list = []
    for i in instances:
        if i[6] not in ds_list:
            ds_list.append(i[6])
    ds_xml = "\n".join("            <datasource caption='%s' name='%s' />" % (q(d.caption), d.name) for d in ds_list)
    slices = ""
    filter_cols = [f for f in filters]
    if filter_cols:
        slices = "          <slices>\n%s\n          </slices>\n" % "\n".join(
            "            <column>%s</column>" % r(i) for (i, _) in filter_cols)
    filter_xml = "".join(x + "\n" for (_, x) in filter_cols)
    enc = ""
    if encodings:
        enc = "            <encodings>\n%s\n            </encodings>\n" % "\n".join(
            "              <%s column='%s' />" % (kind, r(i)) for (kind, i) in encodings)
    pane_style = ""
    if mark_color:
        pane_style = ("            <style>\n              <style-rule element='mark'>\n"
                      "                <format attr='mark-color' value='%s' />\n"
                      "              </style-rule>\n            </style>\n" % mark_color)
    title_xml = ""
    if show_title:
        title_xml = ("      <layout-options>\n        <title>\n          <formatted-text>\n"
                     "            <run bold='true' fontcolor='%s' fontname='Arial' fontsize='12'>%s</run>\n"
                     "          </formatted-text>\n        </title>\n      </layout-options>\n" % (INK, q(title)))
    return """    <worksheet name='{name}'>
{title}      <table>
        <view>
          <datasources>
{ds}
          </datasources>
{deps}
{filters}{sort}{slices}          <aggregation value='true' />
        </view>
        <style>{tstyle}</style>
        <panes>
          <pane>
            <view>
              <breakdown value='auto' />
            </view>
            <mark class='{mark}' />
{enc}{pstyle}          </pane>
        </panes>
        <rows>{rows}</rows>
        <cols>{cols}</cols>
      </table>
    </worksheet>""".format(name=q(name), title=title_xml, ds=ds_xml, deps=deps(instances), filters=filter_xml,
                           sort=(sort + "\n") if sort else "", slices=slices, tstyle=table_style, mark=mark,
                           enc=enc, pstyle=pane_style, rows=rows, cols=cols)


def computed_sort(dim_instance, measure_instance, direction="DESC"):
    return ("          <sort class='computed' column='%s' direction='%s' using='%s' />"
            % (r(dim_instance), direction, r(measure_instance)))


def style_rule(element, formats):
    body = "\n".join("            <format attr='%s' value='%s' />" % (a, q(v)) for a, v in formats)
    return "\n          <style-rule element='%s'>\n%s\n          </style-rule>" % (element, body)


def kpi_style(color):
    return (style_rule("cell", [("font-size", "26"), ("font-weight", "bold"), ("color", color),
                                ("font-family", "Arial"), ("text-align", "center")])
            + style_rule("table", [("background-color", WHITE)]) + "\n        ")


BAR_STYLE = (style_rule("label", [("font-family", "Arial"), ("font-size", "9"), ("color", INK)])
             + style_rule("cell", [("font-family", "Arial"), ("font-size", "9")])
             + style_rule("header", [("font-family", "Arial"), ("font-size", "9")])
             + style_rule("table", [("background-color", WHITE)]) + "\n        ")

sheets = []
KPIS = [
    ("KPI Requests", "Access requests reviewed", REQUESTS, KPI_INK),
    ("KPI Denial Rate", "Requests denied", DENIAL_RATE, KPI_INK),
    ("KPI To Review", "Approved grants to re-check", TO_REVIEW, KPI_TEAL),
    ("KPI P1", "Review first (P1)", P1, KPI_CORAL),
]
for name, title, inst, color in KPIS:
    sheets.append(worksheet(name, title, [inst], mark="Text", encodings=[("text", inst)],
                            table_style=kpi_style(color)))

sheets.append(worksheet(
    "Baseline", "Unusual access is denied almost 3x more often",
    [BASE, DENIAL_RATE], rows=r(BASE), cols=r(DENIAL_RATE), mark="Bar",
    encodings=[("color", BASE), ("text", DENIAL_RATE)],
    sort=computed_sort(BASE, DENIAL_RATE), table_style=BAR_STYLE))

sheets.append(worksheet(
    "Review Queue", "8,199 approved grants to re-check, ranked by the risk model",
    [PRIORITY, REQUESTS], rows=r(PRIORITY), cols=r(REQUESTS), mark="Bar",
    encodings=[("color", PRIORITY), ("text", REQUESTS)],
    filters=[(PRIORITY, keep_filter(PRIORITY, ["Not in review queue"], exclude=True))],
    table_style=BAR_STYLE))

sheets.append(worksheet(
    "Top Departments", "Departments that deny the most (100+ requests)",
    [DEPT, DENIAL_RATE, TOP_DEPT], rows=r(DEPT), cols=r(DENIAL_RATE), mark="Bar",
    encodings=[("text", DENIAL_RATE)],
    filters=[(TOP_DEPT, keep_filter(TOP_DEPT, ["Top 10"]))],
    sort=computed_sort(DEPT, DENIAL_RATE), mark_color=TERRACOTTA, table_style=BAR_STYLE))

sheets.append(worksheet(
    "Top Managers", "Manager teams holding the most unusual access",
    [MGR, OUTSIDE_APPROVED, TOP_MGR], rows=r(MGR), cols=r(OUTSIDE_APPROVED), mark="Bar",
    encodings=[("text", OUTSIDE_APPROVED)],
    filters=[(TOP_MGR, keep_filter(TOP_MGR, ["Top 10"]))],
    sort=computed_sort(MGR, OUTSIDE_APPROVED), mark_color=TEAL, table_style=BAR_STYLE))

sheets.append(worksheet(
    "Heat Map", "Risk heat map: likelihood x impact",
    [LIK_LABEL, IMP_LABEL, LEVEL, RISK_IDS, LIKELIHOOD], rows=r(LIK_LABEL), cols=r(IMP_LABEL), mark="Square",
    encodings=[("color", LEVEL), ("text", RISK_IDS)],
    sort=computed_sort(LIK_LABEL, LIKELIHOOD),
    table_style=(style_rule("cell", [("font-family", "Arial"), ("font-size", "11"), ("font-weight", "bold"),
                                     ("color", INK), ("text-align", "center")])
                 + style_rule("header", [("font-family", "Arial"), ("font-size", "9")])
                 + style_rule("table", [("background-color", WHITE)]) + "\n        ")))

SHEET_NAMES = ["KPI Requests", "KPI Denial Rate", "KPI To Review", "KPI P1",
               "Baseline", "Review Queue", "Top Departments", "Top Managers", "Heat Map"]

# =====================================================================
# Dashboard
# =====================================================================
W, H = 1300, 980
TITLE = "Access Review &amp; Controls: Who Has Access They Should Not?"
SUBTITLE = ("32,769 real access requests (Amazon Employee Access Challenge, 2010-2011). "
            "Access is unusual when no one else in the same department has that resource.")
FOOTER = ("Model: logistic regression, ROC AUC 0.88 on held-out data; reviewing the riskiest 10% of requests "
          "catches 66.5% of denials. Manager = the employee's manager, not the approver (approver is not in the data). "
          "Risks, controls (NIST SP 800-53) and fixes are in the GRC workbook.")


def zone(zid, x, y, w, h, name=None, text=None, size=10, bold=False, color=INK, bg=None):
    attrs = "h='%d' id='%d' " % (h, zid)
    if name:
        attrs += "name='%s' " % q(name)
    if text is not None:
        attrs += "type-v2='text' "
    attrs += "w='%d' x='%d' y='%d'" % (w, x, y)
    style = ""
    if bg:
        style = ("\n          <zone-style>\n            <format attr='background-color' value='%s' />\n"
                 "            <format attr='margin' value='6' />\n          </zone-style>" % bg)
    if text is not None:
        run = ("            <run %sfontcolor='%s' fontname='Arial' fontsize='%d'>%s</run>"
               % ("bold='true' " if bold else "", color, size, text))
        return ("        <zone %s>\n          <formatted-text>\n%s\n          </formatted-text>%s\n        </zone>"
                % (attrs, run, style))
    if style:
        return "        <zone %s>%s\n        </zone>" % (attrs, style)
    return "        <zone %s />" % attrs


# positions are in 1/100000 of the dashboard
zones = [
    zone(10, 0, 0, 100000, 6000, text=TITLE, size=20, bold=True, color=INK, bg=HEADER),
    zone(11, 0, 6000, 100000, 3500, text=q(SUBTITLE), size=10, color=MUTED, bg=CREAM),
]
for k, nm in enumerate(["KPI Requests", "KPI Denial Rate", "KPI To Review", "KPI P1"]):
    zones.append(zone(20 + k, k * 25000, 9500, 25000, 12500, name=nm, bg=WHITE))
zones.append(zone(30, 0, 22000, 33000, 30000, name="Baseline", bg=WHITE))
zones.append(zone(31, 33000, 22000, 33000, 30000, name="Review Queue", bg=WHITE))
zones.append(zone(32, 66000, 22000, 34000, 30000, name="Heat Map", bg=WHITE))
zones.append(zone(33, 0, 52000, 50000, 41000, name="Top Departments", bg=WHITE))
zones.append(zone(34, 50000, 52000, 50000, 41000, name="Top Managers", bg=WHITE))
zones.append(zone(40, 0, 93000, 100000, 7000, text=q(FOOTER), size=9, color=MUTED, bg=CREAM))

dashboard = """  <dashboards>
    <dashboard name='Access Review'>
      <style>
        <style-rule element='table'>
          <format attr='background-color' value='{cream}' />
        </style-rule>
      </style>
      <size maxheight='{h}' maxwidth='{w}' minheight='{h}' minwidth='{w}' />
      <zones>
        <zone h='100000' id='1' type-v2='layout-basic' w='100000' x='0' y='0'>
{zones}
        </zone>
      </zones>
    </dashboard>
  </dashboards>""".format(cream=CREAM, h=H, w=W, zones="\n".join("  " + z for z in zones))

CARDS = """      <cards>
        <edge name='left'>
          <strip size='160'>
            <card type='pages' />
            <card type='filters' />
            <card type='marks' />
          </strip>
        </edge>
        <edge name='top'>
          <strip size='2147483647'>
            <card type='columns' />
          </strip>
          <strip size='2147483647'>
            <card type='rows' />
          </strip>
          <strip size='31'>
            <card type='title' />
          </strip>
        </edge>
      </cards>"""
ws_windows = "\n".join("    <window class='worksheet' name='%s'>\n%s\n    </window>" % (q(n), CARDS) for n in SHEET_NAMES)
viewpoints = "\n".join("        <viewpoint name='%s'>\n          <zoom type='entire-view' />\n        </viewpoint>" % q(n)
                       for n in SHEET_NAMES)
windows = """  <windows source-height='30'>
{ws}
    <window class='dashboard' maximized='true' name='Access Review'>
      <viewpoints>
{vp}
      </viewpoints>
      <active id='-1' />
    </window>
  </windows>""".format(ws=ws_windows, vp=viewpoints)

doc = ("<?xml version='1.0' encoding='utf-8' ?>\n"
       "<workbook source-build='2021.4.0 (20214.21.1214.0942)' source-platform='mac' version='18.1' "
       "xmlns:user='http://www.tableausoftware.com/xml/user'>\n"
       "  <preferences>\n    <preference name='ui.encoding.shelf.height' value='24' />\n"
       "    <preference name='ui.shelf.height' value='26' />\n  </preferences>\n"
       "  <datasources>\n" + "\n".join(datasource_xml(d) for d in DATASOURCES) + "\n  </datasources>\n"
       "  <worksheets>\n" + "\n".join(sheets) + "\n  </worksheets>\n"
       + dashboard + "\n" + windows + "\n</workbook>\n")


# =====================================================================
# Hyper extracts + package
# =====================================================================
HYPER_TYPES = {"string": SqlType.text(), "integer": SqlType.big_int(), "real": SqlType.double()}


def make_hyper(ds, folder):
    rows = list(csv.DictReader(open(HERE / ds.csv_name, encoding="utf-8")))
    path = folder / ds.hyper_name
    with HyperProcess(Telemetry.DO_NOT_SEND_USAGE_DATA_TO_TABLEAU, parameters={"log_dir": str(folder)}) as hp:
        with Connection(hp.endpoint, str(path), CreateMode.CREATE_AND_REPLACE) as con:
            con.catalog.create_schema("Extract")
            table = TableDefinition(TableName("Extract", "Extract"),
                                    [TableDefinition.Column(n, HYPER_TYPES[dt]) for (n, dt, _, _) in ds.columns])
            con.catalog.create_table(table)
            with Inserter(con, table) as ins:
                for row in rows:
                    ins.add_row([int(row[n]) if dt == "integer" else float(row[n]) if dt == "real" else row[n]
                                 for (n, dt, _, _) in ds.columns])
                ins.execute()
    return path


if __name__ == "__main__":
    import tempfile
    (HERE / TWB_NAME).write_text(doc, encoding="utf-8")
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        with zipfile.ZipFile(TWBX, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr(TWB_NAME, doc)
            for ds in DATASOURCES:
                z.write(HERE / ds.csv_name, "Data/Data/" + ds.csv_name)
                z.write(make_hyper(ds, tmp), "Data/Data/" + ds.hyper_name)
    print("wrote", HERE / TWB_NAME, "and", TWBX)
