"""Writes the report (PBIR) for Portfolio_Recon.Report: theme, pages, visuals, tips.
Power BI Desktop must be closed while this runs. Pages are 1280 x 720 and filtered to 2025."""
import json
import os
import shutil

HERE = os.path.dirname(os.path.abspath(__file__))
REPORT = os.path.join(os.path.dirname(HERE), "Portfolio_Recon.Report")
DEF = os.path.join(REPORT, "definition")
PAGES_DIR = os.path.join(DEF, "pages")
BASE = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"
PAGE_SCHEMA = f"{BASE}/page/2.1.0/schema.json"
VIS_SCHEMA = f"{BASE}/visualContainer/2.4.0/schema.json"
PAGES_SCHEMA = f"{BASE}/pagesMetadata/1.1.0/schema.json"
M = "_Measures"
GREEN, INK, QUIET = "#2F6B4F", "#1F2A24", "#3B4A42"


# ---------------------------------------------------------------- helpers
def col(table, name, show=None):
    p = {"field": {"Column": {"Expression": {"SourceRef": {"Entity": table}}, "Property": name}},
         "queryRef": f"{table}.{name}", "nativeQueryRef": name}
    if show:
        p["displayName"] = show
    return p


def mea(name, show=None, table=M):
    p = {"field": {"Measure": {"Expression": {"SourceRef": {"Entity": table}}, "Property": name}},
         "queryRef": f"{table}.{name}", "nativeQueryRef": name}
    if show:
        p["displayName"] = show
    return p


def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def color(hex_):
    return {"solid": {"color": lit(f"'{hex_}'")}}


def where_in(table, column, values, name):
    return {"name": name,
            "field": {"Column": {"Expression": {"SourceRef": {"Entity": table}}, "Property": column}},
            "type": "Categorical",
            "filter": {"Version": 2, "From": [{"Name": "t", "Entity": table, "Type": 0}],
                       "Where": [{"Condition": {"In": {
                           "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": column}}],
                           "Values": [[{"Literal": {"Value": v}}] for v in values]}}}]}}


class Page:
    def __init__(self, name, display):
        self.name, self.display, self.visuals, self.z = name, display, [], 0

    def add(self, vtype, x, y, w, h, roles=None, heading=None, filters=None, objects=None, container=None):
        self.z += 1
        v = {"$schema": VIS_SCHEMA, "name": f"{self.name[:10]}v{self.z:02d}",
             "position": {"x": x, "y": y, "z": self.z * 100, "width": w, "height": h, "tabOrder": self.z * 100},
             "visual": {"visualType": vtype, "drillFilterOtherVisuals": True}}
        if roles:
            v["visual"]["query"] = {"queryState": {r: {"projections": p} for r, p in roles.items()}}
        if objects:
            v["visual"]["objects"] = objects
        vco = dict(container or {})
        if heading:
            vco["title"] = [{"properties": {"show": lit("true"), "text": lit("'" + heading.replace("'", "''") + "'")}}]
        if vco:
            v["visual"]["visualContainerObjects"] = vco
        if filters:
            v["filterConfig"] = {"filters": filters}
        self.visuals.append(v)
        return v

    # ---- building blocks
    def text(self, x, y, w, h, paragraphs, band=False):
        """paragraphs: list of lists of (text, style) runs; style keys: bold, size, color."""
        paras = []
        for runs in paragraphs:
            tr = []
            for text, st in runs:
                style = {"fontSize": f"{st.get('size', 10)}pt", "color": st.get("color", INK)}
                if st.get("bold"):
                    style["fontWeight"] = "bold"
                tr.append({"value": text, "textStyle": style})
            paras.append({"textRuns": tr})
        container = {}
        if band:
            container = {"background": [{"properties": {"show": lit("true"), "color": color(GREEN), "transparency": lit("0D")}}]}
        return self.add("textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": paras}}]},
                        container=container)

    def header(self, title, question):
        self.text(0, 0, 1280, 60, [[(title, {"bold": True, "size": 18, "color": "#FFFFFF"}),
                                    ("     " + question, {"size": 11, "color": "#E3EDE7"})]], band=True)
        self.add("card", 16, 72, 760, 40, {"Values": [mea("Subheader")]},
                 objects={"labels": [{"properties": {"fontSize": lit("12D"), "color": color(QUIET)}}],
                          "categoryLabels": [{"properties": {"show": lit("false")}}]},
                 container={"border": [{"properties": {"show": lit("false")}}],
                            "background": [{"properties": {"show": lit("false")}}],
                            "title": [{"properties": {"show": lit("false")}}]})

    def slicer(self, x, table, column, label, w=150):
        return self.add("slicer", x, 68, w, 56, {"Values": [col(table, column, label)]},
                        objects={"data": [{"properties": {"mode": lit("'Dropdown'")}}]})

    def card(self, x, y, w, h, measure, label):
        return self.add("card", x, y, w, h, {"Values": [mea(measure)]}, heading=label)

    def tips(self, x, y, w, h, lines, title="How to read this page"):
        paras = [[(title, {"bold": True, "size": 11, "color": GREEN})]]
        for ln in lines:
            paras.append([("•  ", {"bold": True, "color": GREEN}), (ln, {"size": 10, "color": QUIET})])
        return self.text(x, y, w, h, paras)


YEAR_2025 = where_in("Dim Month", "Year", ["2025L"], "year2025")
NEEDS = where_in("Fact Person Month", "Needs Action", ["'Yes'"], "needsaction")
pages = []

# ---------------------------------------------------------------- 0. Start here
p = Page("p0start00000000001", "Start here")
p.text(0, 0, 1280, 60, [[("Benefits receivable reconciliation", {"bold": True, "size": 18, "color": "#FFFFFF"}),
                         ("     Synthetic data, 2025: billing, receipts, the payment log and the GL, tied out month by month",
                          {"size": 11, "color": "#E3EDE7"})]], band=True)
p.card(16, 80, 300, 110, "Ending Balance", "Ending balance, all accounts")
p.card(332, 80, 300, 110, "Exceptions", "Person-months needing action")
p.card(648, 80, 300, 110, "Collected After Death", "Collected after death")
p.card(964, 80, 300, 110, "RF Check (should be 0)", "Roll-forward check")
p.text(16, 206, 610, 498, [
    [("What each page answers", {"bold": True, "size": 13, "color": GREEN})],
    [("Roll-forward  ", {"bold": True}), ("Does opening + activity = ending for each account and month?", {"color": QUIET})],
    [("Tie-outs  ", {"bold": True}), ("Do billing, the ledger detail, each vendor and the payment log agree with the GL?", {"color": QUIET})],
    [("Exceptions  ", {"bold": True}), ("Who doesn't tie, why, and what to do next.", {"color": QUIET})],
    [("Medicare and age-outs  ", {"bold": True}), ("Who was billed a rate that should already have changed?", {"color": QUIET})],
    [("Load checks  ", {"bold": True}), ("Did every report load for every month? Check this first.", {"color": QUIET})],
    [("", {})],
    [("A good monthly routine", {"bold": True, "size": 13, "color": GREEN})],
    [("1.  Load checks: every report shows rows for the month.", {"color": QUIET})],
    [("2.  Roll-forward: the check column reads $0.00.", {"color": QUIET})],
    [("3.  Tie-outs: everything is $0.00 except check timing.", {"color": QUIET})],
    [("4.  Exceptions: work the list from the top, by cause.", {"color": QUIET})],
])
p.text(648, 206, 616, 498, [
    [("Tips", {"bold": True, "size": 13, "color": GREEN})],
    [("•  ", {"bold": True, "color": GREEN}), ("Use the dropdowns at the top right of each page. The grey line under the title always says what you are looking at.", {"color": QUIET})],
    [("•  ", {"bold": True, "color": GREEN}), ("Hold Ctrl to pick more than one item in a dropdown.", {"color": QUIET})],
    [("•  ", {"bold": True, "color": GREEN}), ("Dollar amounts in (parentheses) are credits or negatives.", {"color": QUIET})],
    [("•  ", {"bold": True, "color": GREEN}), ("Click a cause or a month in any table to filter the rest of the page. Click it again to clear.", {"color": QUIET})],
    [("•  ", {"bold": True, "color": GREEN}), ("Hover over a table and use Focus mode (the square icon) to see it full screen.", {"color": QUIET})],
    [("•  ", {"bold": True, "color": GREEN}), ("Vendor 1 and Vendor 2 draft mid-month for next month's premium. A removal found after the draft still gets drafted, and the payer is refunded.", {"color": QUIET})],
    [("•  ", {"bold": True, "color": GREEN}), ("Medicare starts the 1st of the month a person turns 65; a child ages out the month after turning 26.", {"color": QUIET})],
])
pages.append(p)

# ---------------------------------------------------------------- 1. Roll-forward
p = Page("p1rollforward00001", "Roll-forward")
p.header("Roll-forward", "Does opening + activity = ending, for each account and month?")
p.slicer(950, "Dim Account", "Account", "Account")
p.slicer(1110, "Dim Month", "Month", "Month")
p.card(16, 128, 405, 80, "Opening Balance", "Opening balance")
p.card(437, 128, 405, 80, "Ending Balance", "Ending balance")
p.card(858, 128, 406, 80, "RF Check (should be 0)", "Check (should be $0.00)")
p.add("pivotTable", 16, 216, 1248, 420, {
    "Rows": [col("Dim Month", "Month")],
    "Values": [mea("Opening Balance", "Opening"), mea("RF Billing", "Billing"), mea("RF Deposits", "Deposits"),
               mea("RF Checks", "Checks"), mea("RF Off-cycle", "Off-cycle"), mea("RF Returns", "Returns"),
               mea("RF Refunds", "Refunds"), mea("RF Retro adjustments", "Retro adj."), mea("RF Reclass", "Reclass"),
               mea("Ending Balance", "Ending"), mea("RF Check (should be 0)", "Check")]},
    heading="Opening, activity by type and ending, by month")
p.tips(16, 644, 620, 72, [
    "Read each row left to right: opening, plus every kind of activity, equals ending.",
    "The Check column should always be $0.00. Anything else means an entry type is missing.",
])
p.tips(644, 644, 620, 72, [
    "Credits show in (parentheses). Retirees open at ($500.00) and close at $2,000.00.",
    "Division doesn't apply here: the GL has no person detail.",
], title="Good to know")
pages.append(p)

# ---------------------------------------------------------------- 2. Tie-outs
p = Page("p2tieouts00000001", "Tie-outs")
p.header("Tie-outs", "Do the reports agree with the general ledger?")
p.slicer(950, "Dim Account", "Account", "Account")
p.slicer(1110, "Dim Month", "Month", "Month")
p.add("pivotTable", 16, 128, 932, 392, {
    "Rows": [col("Dim Month", "Month")],
    "Values": [mea("Tie: billing vs ledger detail", "Billing vs detail"), mea("Tie: ledger detail vs billing", "Detail vs billing"),
               mea("Tie: Vendor 1 deposit vs receipts", "Vendor 1"), mea("Tie: Vendor 2 deposit vs receipts", "Vendor 2"),
               mea("Tie: Internal ACH deposit vs receipts", "Internal ACH"), mea("Tie: check deposits vs payment log", "Checks vs log")]},
    heading="Synthetic data: each column compares two sources; $0.00 means they agree")
p.add("pivotTable", 16, 532, 932, 180, {
    "Rows": [col("Dim Account", "Account")],
    "Values": [mea("Tie: billing vs ledger detail", "Billing vs detail"), mea("Tie: ledger detail vs billing", "Detail vs billing"),
               mea("Ending Balance", "Ending balance")]},
    heading="By account, for the months selected")
p.tips(964, 124, 300, 580, [
    "Every column should read $0.00 except Checks vs log.",
    "Detail vs billing not $0.00: someone's costing isn't keyed, so the GL is missing billing. See Exceptions.",
    "Checks vs log is rarely zero: a check logged late in the month posts a few days later, in the next month.",
    "A December difference is checks that post in January 2026.",
    "Vendor deposits are matched by draft month: Vendor 1 and 2 draft mid-month for next month's premium.",
    "Account filters billing and detail; vendor ties always show the whole deposit.",
])
pages.append(p)

# ---------------------------------------------------------------- 3. Exceptions
p = Page("p3exceptions00001", "Exceptions")
p.header("Exceptions", "Who doesn't tie, why, and what to do next?")
p.slicer(670, "Fact Person Month", "Cause", "Cause", 180)
p.slicer(860, "Dim Account", "Account", "Account", 130)
p.slicer(1000, "Dim Person", "Division", "Division", 130)
p.slicer(1140, "Dim Month", "Month", "Month", 124)
p.card(16, 124, 300, 96, "Exceptions", "Person-months needing action")
p.card(332, 124, 300, 96, "Exception Amount", "Net difference")
p.card(648, 124, 300, 96, "Billed After Death", "Billed after death")
p.card(964, 124, 300, 96, "Collected After Death", "Collected after death")
p.add("tableEx", 16, 236, 380, 300, {
    "Values": [col("Fact Person Month", "Cause"), mea("Exceptions", "Count"), mea("Exception Amount", "Amount")]},
    heading="By cause, synthetic data (click one to filter)", filters=[NEEDS])
p.tips(16, 544, 380, 168, [
    "Only rows that need action are listed.",
    "Work by cause, then follow Next step.",
    "Costing not keyed: the GL is missing billing; make a manual entry.",
    "Retro-canceled: post the reversal for the unpaid months.",
])
p.add("tableEx", 412, 236, 852, 468, {
    "Values": [col("Fact Person Month", "Person Number", "Person"), col("Dim Person", "Last Name", "Name"),
               col("Fact Person Month", "Report Month", "Month"), col("Fact Person Month", "Cause"),
               col("Fact Person Month", "Billed"), col("Fact Person Month", "Paid"),
               col("Fact Person Month", "Difference", "Diff."), col("Fact Person Month", "Next Step")]},
    heading="Every exception, with its next step", filters=[NEEDS])
pages.append(p)

# ---------------------------------------------------------------- 4. Medicare and age-outs
p = Page("p4medicare000001", "Medicare and age-outs")
p.header("Medicare and age-outs", "Who was billed a rate that should already have changed?")
p.slicer(950, "Dim Person", "Division", "Division")
p.slicer(1110, "Dim Month", "Month", "Month")
p.card(16, 128, 616, 88, "Late Medicare Rows", "Months billed pre-65 while eligible")
p.card(648, 128, 616, 88, "Late Age-Out Rows", "Months billed before an age-out")
p.add("tableEx", 16, 224, 616, 400, {
    "Values": [col("Fact Billing", "Person Number", "Person"), col("Fact Billing", "Last Name", "Last name"),
               col("Fact Billing", "Report Month", "Month"), col("Fact Billing", "Age at Effective Date", "Age"),
               col("Fact Billing", "Medical", "Medical billed")]},
    heading="Late Medicare changes", filters=[where_in("Fact Billing", "Late Medicare Change", ["'Yes'"], "latemed")])
p.add("tableEx", 648, 224, 616, 400, {
    "Values": [col("Fact Billing", "Person Number", "Person"), col("Fact Billing", "Last Name", "Last name"),
               col("Fact Billing", "Report Month", "Month"), col("Fact Billing", "Dental", "Dental billed"),
               col("Fact Billing", "Total Premium", "Total billed")]},
    heading="Late dependent age-outs", filters=[where_in("Fact Billing", "Late Age-Out", ["'Yes'"], "lateage")])
p.tips(16, 632, 616, 84, [
    "Medicare starts the 1st of the month someone turns 65 (the month before if born on the 1st).",
    "Each row is a month billed the pre-65 rate while eligible: fix the rate, refund the difference.",
], title="Late Medicare changes")
p.tips(648, 632, 616, 84, [
    "A child ages out the month after turning 26.",
    "Each row is a month the rate should already have dropped: fix the tier, refund the difference.",
], title="Late age-outs")
pages.append(p)

# ---------------------------------------------------------------- 5. Load checks
p = Page("p5loadchecks00001", "Load checks")
p.header("Load checks", "Did every report load for every month?")
p.slicer(1110, "Dim Month", "Month", "Month")
p.add("pivotTable", 16, 124, 932, 580, {
    "Rows": [col("Dim Month", "Month")],
    "Values": [mea("Rows: Premium Billing", "Premium Billing"), mea("Rows: Receipts", "Receipts"),
               mea("Rows: Ledger Detail", "Ledger Detail"), mea("Rows: Ledger Postings", "Ledger Postings"), mea("Rows: Payment Log", "Payment Log")]},
    heading="Rows loaded per report per month")
p.tips(964, 124, 300, 580, [
    "Check this page first each month.",
    "Every report should show rows for every month. A blank means a file is missing from its folder.",
    "A count far from the month before is worth a look: a partial export or a duplicate file.",
    "To add a month, drop the new files in each report's folder and press Refresh.",
])
pages.append(p)

# ---------------------------------------------------------------- write pages
for d in os.listdir(PAGES_DIR):
    full = os.path.join(PAGES_DIR, d)
    if os.path.isdir(full):
        shutil.rmtree(full)
for pg in pages:
    pdir = os.path.join(PAGES_DIR, pg.name)
    os.makedirs(os.path.join(pdir, "visuals"))
    meta = {"$schema": PAGE_SCHEMA, "name": pg.name, "displayName": pg.display, "displayOption": "FitToPage",
            "height": 720, "width": 1280}
    if pg.name != "p0start00000000001":
        meta["filterConfig"] = {"filters": [YEAR_2025]}
    else:
        meta["filterConfig"] = {"filters": [YEAR_2025]}
    json.dump(meta, open(os.path.join(pdir, "page.json"), "w", encoding="utf-8"), indent=2)
    for v in pg.visuals:
        vdir = os.path.join(pdir, "visuals", v["name"])
        os.makedirs(vdir)
        json.dump(v, open(os.path.join(vdir, "visual.json"), "w", encoding="utf-8"), indent=2)
json.dump({"$schema": PAGES_SCHEMA, "pageOrder": [p.name for p in pages], "activePageName": pages[0].name},
          open(os.path.join(PAGES_DIR, "pages.json"), "w", encoding="utf-8"), indent=2)

# ---------------------------------------------------------------- theme
reg = os.path.join(REPORT, "StaticResources", "RegisteredResources")
os.makedirs(reg, exist_ok=True)
shutil.copy(os.path.join(HERE, "theme", "LedgerRecon.json"), os.path.join(reg, "LedgerRecon.json"))
rj_path = os.path.join(DEF, "report.json")
rj = json.load(open(rj_path, encoding="utf-8"))
base_ver = rj["themeCollection"]["baseTheme"]["reportVersionAtImport"]
rj["themeCollection"]["customTheme"] = {"name": "LedgerRecon.json", "reportVersionAtImport": base_ver,
                                        "type": "RegisteredResources"}
packs = [pk for pk in rj["resourcePackages"] if pk["name"] != "RegisteredResources"]
packs.append({"name": "RegisteredResources", "type": "RegisteredResources",
              "items": [{"name": "LedgerRecon.json", "path": "LedgerRecon.json", "type": "CustomTheme"}]})
rj["resourcePackages"] = packs
json.dump(rj, open(rj_path, "w", encoding="utf-8"), indent=2)
print("pages:", [p.display for p in pages], " visuals:", sum(len(p.visuals) for p in pages))
