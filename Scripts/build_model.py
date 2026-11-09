"""Writes the TMDL semantic model for Portfolio_Recon (Power BI project).
Indentation in TMDL is tabs; M and DAX bodies sit two levels below their property."""
import os
import textwrap

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.join(REPO, "Portfolio_Recon.SemanticModel", "definition")
DATA_FOLDER = r"C:\benefits-ar-reconciliation\Data"   # placeholder: set it to your copy of Data in Power BI
T = "\t"


def body(code, level):
    """Indent a multi-line M or DAX body to `level` tabs."""
    lines = textwrap.dedent(code).strip("\n").splitlines()
    return "\n".join((T * level + ln) if ln.strip() else "" for ln in lines)


def col(name, dtype, fmt=None, summarize="none", source=None, hidden=False, sort_by=None, calc=None):
    out = []
    if calc:
        out.append(f"{T}column '{name}' =\n{body(calc, 3)}")
    else:
        out.append(f"{T}column '{name}'")
    out.append(f"{T*2}dataType: {dtype}")
    if fmt:
        out.append(f"{T*2}formatString: {fmt}")
    out.append(f"{T*2}summarizeBy: {summarize}")
    if not calc:
        out.append(f"{T*2}sourceColumn: {source or name}")
    if hidden:
        out.append(f"{T*2}isHidden")
    if sort_by:
        out.append(f"{T*2}sortByColumn: '{sort_by}'")
    return "\n".join(out)


def calc_col(name, dtype, fmt=None, hidden=False):
    """Column of a calculated table (name inferred from the DAX)."""
    out = [f"{T}column '{name}'", f"{T*2}dataType: {dtype}"]
    if fmt:
        out.append(f"{T*2}formatString: {fmt}")
    out += [f"{T*2}summarizeBy: none", f"{T*2}isNameInferred", f"{T*2}sourceColumn: [{name}]"]
    if hidden:
        out.append(f"{T*2}isHidden")
    return "\n".join(out)


def measure(name, dax, fmt=None, folder=None, desc=None):
    fmt = fmt or MONEY
    out = []
    if desc:
        out.append(f"{T}/// {desc}")
    if "\n" in dax.strip():
        out.append(f"{T}measure '{name}' =\n{body(dax, 3)}")
    else:
        out.append(f"{T}measure '{name}' = {dax.strip()}")
    if fmt != "text":
        out.append(f"{T*2}formatString: {fmt}")
    if folder:
        out.append(f"{T*2}displayFolder: {folder}")
    return "\n".join(out)


def m_table(name, columns, m_code, measures=()):
    parts = [f"table '{name}'"] + list(measures) + list(columns)
    parts.append(f"{T}partition '{name}' = m\n{T*2}mode: import\n{T*2}source =\n{body(m_code, 4)}")
    return "\n\n".join(parts) + "\n"


def dax_table(name, columns, dax, measures=()):
    parts = [f"table '{name}'"] + list(measures) + list(columns)
    parts.append(f"{T}partition '{name}' = calculated\n{T*2}mode: import\n{T*2}source =\n{body(dax, 4)}")
    return "\n\n".join(parts) + "\n"


MONEY = r"$#,0.00;($#,0.00);$#,0.00"   # currency, negatives in parentheses
DATE = "mm/dd/yyyy"
MONTH = "mmm yyyy"
files = {}

# ---------------------------------------------------------------- expressions
files["expressions.tmdl"] = f'''expression DataFolder = "{DATA_FOLDER}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]

expression fnLoadFolder =
{body("""
    // Combines the 12 monthly files in one report folder and adds Report Month from the file name.
    (folder as text, sheet as text) as table =>
    let
        Files = Folder.Files(DataFolder & "\\" & folder),
        Xlsx = Table.SelectRows(Files, each [Extension] = ".xlsx" and not Text.StartsWith([Name], "~$")),
        Months = {"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"},
        // "March.xlsx" is March 2025; "January 2026.xlsx" carries its own year
        WithMonth = Table.AddColumn(Xlsx, "Report Month", each
            let
                Parts = Text.Split(Text.BeforeDelimiter([Name], "."), " "),
                Year = if List.Count(Parts) > 1 then Number.From(Parts{1}) else 2025
            in
                #date(Year, List.PositionOf(Months, Parts{0}) + 1, 1), type date),
        WithData = Table.AddColumn(WithMonth, "Data", each Excel.Workbook([Content], true){[Item = sheet, Kind = "Sheet"]}[Data]),
        Kept = Table.SelectColumns(WithData, {"Report Month", "Data"}),
        Columns = Table.ColumnNames(Kept{0}[Data]),
        Expanded = Table.ExpandTableColumn(Kept, "Data", Columns)
    in
        Expanded
""", 2)}
'''

# ---------------------------------------------------------------- Person (from the Worker List)
files["tables/Dim Person.tmdl"] = m_table("Dim Person", [
    col("Person Number", "int64", "0"),
    col("First Name", "string"),
    col("Last Name", "string"),
    col("Region", "int64", "0"),
    col("Division", "string"),
    col("Legal Entity", "string"),
    col("Business Unit", "string"),
    col("Most Recent Hire Date", "dateTime", DATE),
    col("Date of Birth", "dateTime", DATE),
    col("Date of Death", "dateTime", DATE),
    col("Employee Status", "string"),
], """
    // One row per person: their most recent payroll relationship decides region and division.
    // SSN is dropped on purpose: the report never needs it.
    let
        Source = Excel.Workbook(File.Contents(DataFolder & "\\Worker List.xlsx"), true),
        Sheet = Source{[Item = "Worker List", Kind = "Sheet"]}[Data],
        Typed = Table.TransformColumnTypes(Sheet, {{"Person Number", Int64.Type}, {"Region", Int64.Type}, {"Most Recent Hire Date", type date}, {"Date of Birth", type date}, {"Date of Death", type date}}),
        Latest = Table.Buffer(Table.Sort(Typed, {{"Person Number", Order.Ascending}, {"Most Recent Hire Date", Order.Descending}})),
        OnePerPerson = Table.Distinct(Latest, {"Person Number"}),
        Kept = Table.SelectColumns(OnePerPerson, {"Person Number", "First Name", "Last Name", "Region", "Division", "Legal Entity", "Business Unit", "Most Recent Hire Date", "Date of Birth", "Date of Death", "Employee Status"})
    in
        Kept
""")

# ---------------------------------------------------------------- Dependents
files["tables/Dim Dependent.tmdl"] = m_table("Dim Dependent", [
    col("Person Number", "int64", "0"),
    col("Dependent First Name", "string"),
    col("Dependent Last Name", "string"),
    col("Relationship", "string"),
    col("Date of Birth", "dateTime", DATE),
], """
    let
        Source = Excel.Workbook(File.Contents(DataFolder & "\\Dependents.xlsx"), true),
        Sheet = Source{[Item = "Dependents", Kind = "Sheet"]}[Data],
        Typed = Table.TransformColumnTypes(Sheet, {{"Person Number", Int64.Type}, {"Date of Birth", type date}})
    in
        Typed
""")

# ---------------------------------------------------------------- Premium Billing
LATE_MEDICARE = """
    // Medicare eligible but still billed a pre-65 medical rate (the highest post-65 rate is 620.00)
    IF (
        'Fact Billing'[Worker Type] = "Retiree"
            && 'Fact Billing'[Medicare Eligible] = "Yes"
            && 'Fact Billing'[Medical] > 620,
        "Yes",
        "No"
    )
"""
LATE_AGEOUT = """
    // After the month a child turns 26, dental should drop. Same dental as the flag month = late.
    VAR FlagMonth =
        CALCULATE (
            MIN ( 'Fact Billing'[Report Month] ),
            ALLEXCEPT ( 'Fact Billing', 'Fact Billing'[Person Number] ),
            'Fact Billing'[Dependent Turning 26] = "Yes"
        )
    VAR DentalAtFlag =
        LOOKUPVALUE (
            'Fact Billing'[Dental],
            'Fact Billing'[Person Number], 'Fact Billing'[Person Number],
            'Fact Billing'[Report Month], FlagMonth
        )
    RETURN
        IF (
            NOT ISBLANK ( FlagMonth )
                && 'Fact Billing'[Report Month] > FlagMonth
                && 'Fact Billing'[Dental] = DentalAtFlag,
            "Yes",
            "No"
        )
"""
files["tables/Fact Billing.tmdl"] = m_table("Fact Billing", [
    col("Report Month", "dateTime", MONTH),
    col("Person Number", "int64", "0"),
    col("First Name", "string"),
    col("Last Name", "string"),
    col("Medical", "decimal", MONEY, "sum"),
    col("Dental", "decimal", MONEY, "sum"),
    col("Total Premium", "decimal", MONEY, "sum"),
    col("Payment Method", "string"),
    col("Division", "string"),
    col("Worker Type", "string"),
    col("Account Number", "int64", "0"),
    col("Effective Date", "dateTime", DATE),
    col("Age at Effective Date", "int64", "0"),
    col("Medicare Eligible", "string"),
    col("Dependent Turning 26", "string"),
    col("Late Medicare Change", "string", calc=LATE_MEDICARE),
    col("Late Age-Out", "string", calc=LATE_AGEOUT),
], """
    let
        Source = fnLoadFolder("Premium Billing", "Premium Billing"),
        Typed = Table.TransformColumnTypes(Source, {{"Person Number", Int64.Type}, {"Medical", Currency.Type}, {"Dental", Currency.Type}, {"Total Premium", Currency.Type}, {"Effective Date", type date}, {"Age at Effective Date", Int64.Type}}),
        Account = Table.AddColumn(Typed, "Account Number", each if [Worker Type] = "Retiree" then 1 else 2, Int64.Type)
    in
        Account
""")

# ---------------------------------------------------------------- Receipts (Vendor 1, Vendor 2, Internal ACH)
files["tables/Fact Receipts.tmdl"] = m_table("Fact Receipts", [
    col("Report Month", "dateTime", MONTH),
    col("Source", "string"),
    col("Person Number", "int64", "0"),
    col("First Name", "string"),
    col("Last Name", "string"),
    col("Premium Received", "decimal", MONEY, "sum"),
    col("Draft Date", "dateTime", DATE),
    col("Draft Month", "dateTime", MONTH),
], """
    // The three receipt reports stacked into one table, with the source kept
    let
        Vendor1 = Table.AddColumn(fnLoadFolder("Vendor 1", "Premium Received"), "Source", each "Vendor 1", type text),
        Vendor2 = Table.AddColumn(fnLoadFolder("Vendor 2", "Premium Received"), "Source", each "Vendor 2", type text),
        Internal = Table.AddColumn(fnLoadFolder("Internal ACH", "Premium Received"), "Source", each "Internal ACH", type text),
        Combined = Table.Combine({Vendor1, Vendor2, Internal}),
        Typed = Table.TransformColumnTypes(Combined, {{"Person Number", Int64.Type}, {"Premium Received", Currency.Type}, {"Draft Date", type date}}),
        // Vendors draft mid-month for next month's premium, so the deposit lands in the draft month
        DraftMonth = Table.AddColumn(Typed, "Draft Month", each Date.StartOfMonth([Draft Date]), type date)
    in
        DraftMonth
""")

# ---------------------------------------------------------------- Payment Log
files["tables/Fact Payment Log.tmdl"] = m_table("Fact Payment Log", [
    col("Person Number", "int64", "0"),
    col("First Name", "string"),
    col("Last Name", "string"),
    col("Account Number Affected", "int64", "0"),
    col("Action", "string"),
    col("Date", "dateTime", DATE),
    col("Amount", "decimal", MONEY, "sum"),
    col("Report Month", "dateTime", MONTH),
], """
    let
        Source = Excel.Workbook(File.Contents(DataFolder & "\\Payment Log.xlsx"), true),
        Sheet = Source{[Item = "Payment Log", Kind = "Sheet"]}[Data],
        Typed = Table.TransformColumnTypes(Sheet, {{"Person Number", Int64.Type}, {"Account Number Affected", Int64.Type}, {"Date", type date}, {"Amount", Currency.Type}}),
        Month = Table.AddColumn(Typed, "Report Month", each Date.StartOfMonth([Date]), type date)
    in
        Month
""")

# ---------------------------------------------------------------- Ledger Detail (per person, debits only)
files["tables/Fact Ledger Detail.tmdl"] = m_table("Fact Ledger Detail", [
    col("Report Month", "dateTime", MONTH),
    col("Person Number", "int64", "0"),
    col("Account Number", "int64", "0"),
    col("Business Unit", "string"),
    col("Debit", "decimal", MONEY, "sum"),
], """
    let
        Source = fnLoadFolder("Ledger Detail", "Ledger Detail"),
        Typed = Table.TransformColumnTypes(Source, {{"Person Number", Int64.Type}, {"Account Number", Int64.Type}, {"Debit", Currency.Type}})
    in
        Typed
""")

# ---------------------------------------------------------------- Ledger Postings (the actual GL)
files["tables/Fact Ledger Postings.tmdl"] = m_table("Fact Ledger Postings", [
    col("Report Month", "dateTime", MONTH),
    col("Transaction ID", "string"),
    col("Post Number", "string"),
    col("Accounting Date", "dateTime", DATE),
    col("Account Number", "int64", "0"),
    col("Description", "string"),
    col("Debit", "decimal", MONEY, "sum"),
    col("Credit", "decimal", MONEY, "sum"),
    col("Entry Group", "string"),
    col("Deposit Source", "string"),
], """
    let
        Source = fnLoadFolder("Ledger Postings", "Ledger Postings"),
        Zeros = Table.ReplaceValue(Source, null, 0, Replacer.ReplaceValue, {"Debit", "Credit"}),
        Typed = Table.TransformColumnTypes(Zeros, {{"Accounting Date", type date}, {"Account Number", Int64.Type}, {"Debit", Currency.Type}, {"Credit", Currency.Type}}),
        Group = Table.AddColumn(Typed, "Entry Group", each
            if [Description] = "Premium billing" then "Billing"
            else if Text.StartsWith([Description], "Deposit - ") then "Deposits"
            else if [Description] = "Check deposit" then "Checks"
            else if Text.StartsWith([Description], "Retro") then "Retro adjustments"
            else [Description], type text),
        Source2 = Table.AddColumn(Group, "Deposit Source", each if Text.StartsWith([Description], "Deposit - ") then Text.AfterDelimiter([Description], "Deposit - ") else null, type text)
    in
        Source2
""")

# ---------------------------------------------------------------- Person Month: the person-level match
CAUSE = """
    VAR DateOfDeath = RELATED ( 'Dim Person'[Date of Death] )
    VAR Billed = 'Fact Person Month'[Billed]
    VAR Paid = 'Fact Person Month'[Paid]
    VAR Diff = ROUND ( 'Fact Person Month'[Difference], 2 )
    VAR DepLife = 'Fact Person Month'[Dependent Life]
    RETURN
        SWITCH (
            TRUE (),
            'Fact Person Month'[Report Month] > DATE ( 2025, 12, 31 ), "Prepaid next year",
            Billed > 0 && NOT ISBLANK ( DateOfDeath ) && 'Fact Person Month'[Report Month] > EOMONTH ( DateOfDeath, 0 ), "Billed after death",
            Billed > 0 && 'Fact Person Month'[GL Billed] = 0, "Costing not keyed (GL missing)",
            Billed > 0 && Paid <= 0 && 'Fact Person Month'[Last Billed Month] < DATE ( 2025, 12, 1 )
                && 'Fact Person Month'[Payment Method] <> "Annual payment", "Retro-canceled, not adjusted",
            Billed = 0 && 'Fact Person Month'[Drafted] > 0, "Drafted after removal",
            'Fact Person Month'[Drafted] > 0 && 'Fact Person Month'[Payment Method] = "Monthly check", "Drafted in error",
            'Fact Person Month'[Payment Method] = "Annual payment", "Annual payment (timing)",
            Billed = 0 && Paid > 0, "Received, not billed",
            'Fact Person Month'[Returns] < 0 && Diff < 0, "Returned draft",
            Diff = 0, "Ties",
            ROUND ( Diff - DepLife, 2 ) = 0, "Dependent life in receipt",
            'Fact Person Month'[Off-cycle] > 0 && Diff > 0, "Off-cycle catch-up",
            Paid = 0 && Billed > 0, "Missed payment",
            Diff < 0, "Short or unpaid",
            Diff > 0, "Overpaid",
            "Review"
        )
"""
NEXT_STEP = """
    SWITCH (
        'Fact Person Month'[Cause],
        "Billed after death", "Retro adjustment; refund due",
        "Drafted in error", "Return the draft",
        "Drafted after removal", "Refund the payer",
        "Costing not keyed (GL missing)", "Post the missing billing; correct the setup",
        "Retro-canceled, not adjusted", "Post the retro reversal",
        "Prepaid next year", "None: 2026 premium",
        "Annual payment (timing)", "Check the yearly total",
        "Received, not billed", "Find out why; refund or bill",
        "Returned draft", "Collect, or cancel",
        "Dependent life in receipt", "None: belongs in account 3",
        "Off-cycle catch-up", "None: catch-up payment",
        "Missed payment", "Collect, or cancel",
        "Short or unpaid", "Collect the balance",
        "Overpaid", "Apply or refund",
        "Ties", "None",
        "Review"
    )
"""
NEEDS_ACTION = """
    IF ( 'Fact Person Month'[Cause] IN { "Ties", "Dependent life in receipt", "Off-cycle catch-up", "Annual payment (timing)", "Prepaid next year" }, "No", "Yes" )
"""
files["tables/Fact Person Month.tmdl"] = m_table("Fact Person Month", [
    col("Person Number", "int64", "0"),
    col("Report Month", "dateTime", MONTH),
    col("Worker Type", "string"),
    col("Payment Method", "string"),
    col("Account Number", "int64", "0"),
    col("Billed", "decimal", MONEY, "sum"),
    col("Drafted", "decimal", MONEY, "sum"),
    col("Log Paid", "decimal", MONEY, "sum"),
    col("Off-cycle", "decimal", MONEY, "sum"),
    col("Returns", "decimal", MONEY, "sum"),
    col("Dependent Life", "decimal", MONEY, "sum"),
    col("GL Billed", "decimal", MONEY, "sum"),
    col("Last Billed Month", "dateTime", MONTH),
    col("Paid", "decimal", MONEY, "sum"),
    col("Difference", "decimal", MONEY, "sum"),
    col("Cause", "string", calc=CAUSE),
    col("Next Step", "string", calc=NEXT_STEP),
    col("Needs Action", "string", calc=NEEDS_ACTION),
], """
    // One row per person per month: billed vs everything received, from every source.
    // The joins are full outer, so someone missing from either side still shows up.
    let
        Keys = {"Person Number", "Report Month"},
        Billed = Table.Group(#"Fact Billing", Keys, {
            {"Billed", each List.Sum([Total Premium]), Currency.Type},
            {"Worker Type", each List.First([Worker Type]), type text},
            {"Payment Method", each List.First([Payment Method]), type text}}),
        Drafted = Table.Group(#"Fact Receipts", Keys, {{"Drafted", each List.Sum([Premium Received]), Currency.Type}}),
        Log2025 = Table.SelectRows(#"Fact Payment Log", each Date.Year([Date]) = 2025 and [Action] <> "Refund"),
        Logged = Table.Group(Log2025, Keys, {
            {"Log Paid", each List.Sum(Table.SelectRows(_, each [Action] = "Check")[Amount]), Currency.Type},
            {"Off-cycle", each List.Sum(Table.SelectRows(_, each [Action] = "Off-cycle")[Amount]), Currency.Type},
            {"Returns", each List.Sum(Table.SelectRows(_, each [Action] = "Return")[Amount]), Currency.Type}}),
        DepLife = Table.Group(Table.SelectRows(#"Fact Ledger Detail", each [Account Number] = 3), Keys, {{"Dependent Life", each List.Sum([Debit]), Currency.Type}}),
        GLBilled = Table.Group(Table.SelectRows(#"Fact Ledger Detail", each [Account Number] <> 3), Keys, {{"GL Billed", each List.Sum([Debit]), Currency.Type}}),
        LastBilled = Table.Group(#"Fact Billing", {"Person Number"}, {{"Last Billed Month", each List.Max([Report Month]), type date}}),
        AllKeys = Table.Distinct(Table.Combine({Table.SelectColumns(Billed, Keys), Table.SelectColumns(Drafted, Keys), Table.SelectColumns(Logged, Keys), Table.SelectColumns(DepLife, Keys)})),
        J1 = Table.ExpandTableColumn(Table.NestedJoin(AllKeys, Keys, Billed, Keys, "B", JoinKind.LeftOuter), "B", {"Billed", "Worker Type", "Payment Method"}),
        J2 = Table.ExpandTableColumn(Table.NestedJoin(J1, Keys, Drafted, Keys, "D", JoinKind.LeftOuter), "D", {"Drafted"}),
        J3 = Table.ExpandTableColumn(Table.NestedJoin(J2, Keys, Logged, Keys, "L", JoinKind.LeftOuter), "L", {"Log Paid", "Off-cycle", "Returns"}),
        J4a = Table.ExpandTableColumn(Table.NestedJoin(J3, Keys, DepLife, Keys, "G", JoinKind.LeftOuter), "G", {"Dependent Life"}),
        J4b = Table.ExpandTableColumn(Table.NestedJoin(J4a, Keys, GLBilled, Keys, "H", JoinKind.LeftOuter), "H", {"GL Billed"}),
        J4 = Table.ExpandTableColumn(Table.NestedJoin(J4b, {"Person Number"}, LastBilled, {"Person Number"}, "LB", JoinKind.LeftOuter), "LB", {"Last Billed Month"}),
        // Months with no billing row (drafted after removal, or next year's draft) take the person's last known type and drafter
        Known = Table.Distinct(Table.Sort(Table.SelectColumns(Billed, {"Person Number", "Report Month", "Worker Type", "Payment Method"}), {{"Report Month", Order.Descending}}), {"Person Number"}),
        J5 = Table.ExpandTableColumn(Table.NestedJoin(J4, {"Person Number"}, Known, {"Person Number"}, "K", JoinKind.LeftOuter), "K", {"Worker Type", "Payment Method"}, {"Known Type", "Known Drafter"}),
        Type2 = Table.AddColumn(J5, "WT", each if [Worker Type] = null then [Known Type] else [Worker Type], type text),
        Drafter2 = Table.AddColumn(Type2, "PD", each if [Payment Method] = null then [Known Drafter] else [Payment Method], type text),
        Back = Table.RenameColumns(Table.RemoveColumns(Drafter2, {"Worker Type", "Payment Method", "Known Type", "Known Drafter"}), {{"WT", "Worker Type"}, {"PD", "Payment Method"}}),
        Zeros = Table.ReplaceValue(Back, null, 0, Replacer.ReplaceValue, {"Billed", "Drafted", "Log Paid", "Off-cycle", "Returns", "Dependent Life", "GL Billed"}),
        Paid = Table.AddColumn(Zeros, "Paid", each [Drafted] + [Log Paid] + [#"Off-cycle"] + [Returns], Currency.Type),
        Difference = Table.AddColumn(Paid, "Difference", each [Paid] - [Billed], Currency.Type),
        Account = Table.AddColumn(Difference, "Account Number", each if [Worker Type] = "Retiree" then 1 else 2, Int64.Type),
        Typed = Table.TransformColumnTypes(Account, {{"Billed", Currency.Type}, {"Drafted", Currency.Type}, {"Log Paid", Currency.Type}, {"Off-cycle", Currency.Type}, {"Returns", Currency.Type}, {"Dependent Life", Currency.Type}, {"GL Billed", Currency.Type}, {"Last Billed Month", type date}})
    in
        Typed
""")

# ---------------------------------------------------------------- Month and Account (calculated)
files["tables/Dim Month.tmdl"] = dax_table("Dim Month", [
    calc_col("Month Start", "dateTime", MONTH),
    calc_col("Month", "string"),
    calc_col("Month Sort", "int64", "0", hidden=True),
    calc_col("Year", "int64", "0"),
], """
    SELECTCOLUMNS (
        FILTER ( CALENDAR ( DATE ( 2024, 12, 1 ), DATE ( 2026, 1, 1 ) ), DAY ( [Date] ) = 1 ),
        "Month Start", [Date],
        "Month", FORMAT ( [Date], "mmm yyyy" ),
        "Month Sort", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
        "Year", YEAR ( [Date] )
    )
""").replace(f"{T}column 'Month'\n{T*2}dataType: string\n{T*2}summarizeBy: none\n{T*2}isNameInferred\n{T*2}sourceColumn: [Month]",
             f"{T}column 'Month'\n{T*2}dataType: string\n{T*2}summarizeBy: none\n{T*2}isNameInferred\n{T*2}sourceColumn: [Month]\n{T*2}sortByColumn: 'Month Sort'")

files["tables/Dim Account.tmdl"] = dax_table("Dim Account", [
    calc_col("Account Number", "int64", "0"),
    calc_col("Account", "string"),
], """
    DATATABLE (
        "Account Number", INTEGER,
        "Account", STRING,
        { { 1, "1 Retiree" }, { 2, "2 COBRA" }, { 3, "3 Dependent life" } }
    )
""")

# ---------------------------------------------------------------- Measures
M = []
F_BAL, F_RF, F_TIE, F_EXC, F_LOAD, F_PAY = "Balances", "Roll-forward", "Tie-outs", "Exceptions", "Load checks", "Billing and payments"
M.append(measure("GL Debit", "SUM ( 'Fact Ledger Postings'[Debit] )", folder=F_BAL))
M.append(measure("GL Credit", "SUM ( 'Fact Ledger Postings'[Credit] )", folder=F_BAL))
M.append(measure("GL Net", "ROUND ( [GL Debit] - [GL Credit], 2 )", folder=F_BAL, desc="Debits minus credits, to the cent: positive is a debit balance"))
M.append(measure("Ending Balance", """
    CALCULATE (
        [GL Net],
        FILTER ( ALL ( 'Dim Month' ), 'Dim Month'[Month Start] <= MAX ( 'Dim Month'[Month Start] ) )
    )
""", folder=F_BAL, desc="Running balance through the last month in view, including the beginning balance"))
M.append(measure("Period Activity", "CALCULATE ( [GL Net], 'Fact Ledger Postings'[Entry Group] <> \"Beginning balance\" )", folder=F_BAL))
M.append(measure("Opening Balance", "[Ending Balance] - [Period Activity]", folder=F_BAL))
for grp in ["Billing", "Deposits", "Checks", "Off-cycle", "Return", "Refund", "Retro adjustments", "Reclass"]:
    label = {"Return": "Returns", "Refund": "Refunds"}.get(grp, grp)
    M.append(measure(f"RF {label}", f"CALCULATE ( [GL Net], 'Fact Ledger Postings'[Entry Group] = \"{grp}\" )", folder=F_RF))
M.append(measure("RF Check (should be 0)",
                 "[Opening Balance] + [RF Billing] + [RF Deposits] + [RF Checks] + [RF Off-cycle] + [RF Returns] + [RF Refunds] + [RF Retro adjustments] + [RF Reclass] - [Ending Balance]",
                 folder=F_RF, desc="Opening + every entry group - ending: anything but 0 means an entry type is missing"))

M.append(measure("Billed", "SUM ( 'Fact Billing'[Total Premium] )", folder=F_PAY))
M.append(measure("Drafted Received", "SUM ( 'Fact Receipts'[Premium Received] )", folder=F_PAY))
M.append(measure("Checks Logged", "CALCULATE ( SUM ( 'Fact Payment Log'[Amount] ), 'Fact Payment Log'[Action] = \"Check\" )", folder=F_PAY))
M.append(measure("Off-cycle Logged", "CALCULATE ( SUM ( 'Fact Payment Log'[Amount] ), 'Fact Payment Log'[Action] = \"Off-cycle\" )", folder=F_PAY))
M.append(measure("Returns Logged", "CALCULATE ( SUM ( 'Fact Payment Log'[Amount] ), 'Fact Payment Log'[Action] = \"Return\" )", folder=F_PAY))
M.append(measure("Refunds Issued", "- CALCULATE ( SUM ( 'Fact Payment Log'[Amount] ), 'Fact Payment Log'[Action] = \"Refund\" )", folder=F_PAY))
M.append(measure("Ledger Detail Debits", "SUM ( 'Fact Ledger Detail'[Debit] )", folder=F_PAY))

M.append(measure("Tie: billing vs ledger detail", "[RF Billing] - [Ledger Detail Debits]", folder=F_TIE,
                 desc="Billing journal against the per-person ledger detail, by account and month"))
M.append(measure("Tie: ledger detail vs billing",
                 "CALCULATE ( [Ledger Detail Debits], 'Fact Ledger Detail'[Account Number] <> 3 ) - [Billed]", folder=F_TIE,
                 desc="Accounts 1 and 2 against Premium Billing; dependent life (3) is not on Premium Billing"))
for src in ["Vendor 1", "Vendor 2", "Internal ACH"]:
    M.append(measure(f"Tie: {src} deposit vs receipts", f"""
        CALCULATE ( [GL Credit], 'Fact Ledger Postings'[Deposit Source] = "{src}", REMOVEFILTERS ( 'Dim Account' ) )
            - CALCULATE (
                [Drafted Received],
                'Fact Receipts'[Source] = "{src}",
                REMOVEFILTERS ( 'Dim Month' ),
                TREATAS ( VALUES ( 'Dim Month'[Month Start] ), 'Fact Receipts'[Draft Month] )
            )
    """, folder=F_TIE, desc=f"The {src} lump deposit in the GL against the {src} receipt report, by draft month"))
M.append(measure("Tie: check deposits vs payment log", "- [RF Checks] - [Checks Logged]", folder=F_TIE,
                 desc="Checks posted in the GL against checks logged, by month: differences are cutoff timing or misposts"))

M.append(measure("Exceptions", "CALCULATE ( COUNTROWS ( 'Fact Person Month' ), 'Fact Person Month'[Needs Action] = \"Yes\" )", "#,0", folder=F_EXC))
M.append(measure("Exception Amount", "CALCULATE ( SUM ( 'Fact Person Month'[Difference] ), 'Fact Person Month'[Needs Action] = \"Yes\" )", folder=F_EXC))
M.append(measure("Billed After Death", "CALCULATE ( SUM ( 'Fact Person Month'[Billed] ), 'Fact Person Month'[Cause] = \"Billed after death\" )", folder=F_EXC,
                 desc="Premium billed for months after the date of death"))
M.append(measure("Collected After Death", "CALCULATE ( SUM ( 'Fact Person Month'[Paid] ), 'Fact Person Month'[Cause] = \"Billed after death\" )", folder=F_EXC,
                 desc="What was actually collected for those months: owed back to the estate"))
M.append(measure("Late Medicare Rows", "CALCULATE ( COUNTROWS ( 'Fact Billing' ), 'Fact Billing'[Late Medicare Change] = \"Yes\" )", "#,0", folder=F_EXC))
M.append(measure("Late Age-Out Rows", "CALCULATE ( COUNTROWS ( 'Fact Billing' ), 'Fact Billing'[Late Age-Out] = \"Yes\" )", "#,0", folder=F_EXC))

M.append(measure("Subheader", """
    // What the page is showing, built from the slicers: "1 Retiree  |  All divisions  |  Mar 2025 - Jun 2025"
    VAR Acct =
        IF (
            ISFILTERED ( 'Dim Account'[Account] ),
            CONCATENATEX ( VALUES ( 'Dim Account'[Account] ), 'Dim Account'[Account], ", ", 'Dim Account'[Account] ),
            "All accounts"
        )
    VAR Divs = COUNTROWS ( VALUES ( 'Dim Person'[Division] ) )
    VAR Div =
        IF (
            ISFILTERED ( 'Dim Person'[Division] ),
            IF ( Divs > 3, Divs & " divisions", CONCATENATEX ( VALUES ( 'Dim Person'[Division] ), 'Dim Person'[Division], ", ", 'Dim Person'[Division] ) ),
            "All divisions"
        )
    VAR FirstMonth = MIN ( 'Dim Month'[Month Start] )
    VAR LastMonth = MAX ( 'Dim Month'[Month Start] )
    VAR Months =
        IF (
            ISFILTERED ( 'Dim Month'[Month] ),
            IF ( FirstMonth = LastMonth, FORMAT ( FirstMonth, "mmm yyyy" ), FORMAT ( FirstMonth, "mmm yyyy" ) & " - " & FORMAT ( LastMonth, "mmm yyyy" ) ),
            "Jan 2025 - Dec 2025"
        )
    VAR Causes =
        IF (
            ISFILTERED ( 'Fact Person Month'[Cause] ),
            "  |  " & CONCATENATEX ( VALUES ( 'Fact Person Month'[Cause] ), 'Fact Person Month'[Cause], ", ", 'Fact Person Month'[Cause] ),
            ""
        )
    RETURN
        Acct & "  |  " & Div & "  |  " & Months & Causes
""", "text", folder="Display", desc="Dynamic page subheader that reads the account, division, month and cause slicers"))
M.append(measure("Rows: Premium Billing", "COUNTROWS ( 'Fact Billing' )", "#,0", folder=F_LOAD))
M.append(measure("Rows: Receipts", "COUNTROWS ( 'Fact Receipts' )", "#,0", folder=F_LOAD))
M.append(measure("Rows: Ledger Detail", "COUNTROWS ( 'Fact Ledger Detail' )", "#,0", folder=F_LOAD))
M.append(measure("Rows: Ledger Postings", "COUNTROWS ( 'Fact Ledger Postings' )", "#,0", folder=F_LOAD))
M.append(measure("Rows: Payment Log", "COUNTROWS ( 'Fact Payment Log' )", "#,0", folder=F_LOAD))

files["tables/_Measures.tmdl"] = dax_table("_Measures", [calc_col("Placeholder", "string", hidden=True)],
                                           'ROW ( "Placeholder", BLANK () )', measures=M)

# ---------------------------------------------------------------- relationships
REL = [
    ("bs_person", "'Fact Billing'.'Person Number'", "'Dim Person'.'Person Number'"),
    ("bs_month", "'Fact Billing'.'Report Month'", "'Dim Month'.'Month Start'"),
    ("bs_account", "'Fact Billing'.'Account Number'", "'Dim Account'.'Account Number'"),
    ("rc_person", "'Fact Receipts'.'Person Number'", "'Dim Person'.'Person Number'"),
    ("rc_month", "'Fact Receipts'.'Report Month'", "'Dim Month'.'Month Start'"),
    ("log_person", "'Fact Payment Log'.'Person Number'", "'Dim Person'.'Person Number'"),
    ("log_month", "'Fact Payment Log'.'Report Month'", "'Dim Month'.'Month Start'"),
    ("log_account", "'Fact Payment Log'.'Account Number Affected'", "'Dim Account'.'Account Number'"),
    ("gld_person", "'Fact Ledger Detail'.'Person Number'", "'Dim Person'.'Person Number'"),
    ("gld_month", "'Fact Ledger Detail'.'Report Month'", "'Dim Month'.'Month Start'"),
    ("gld_account", "'Fact Ledger Detail'.'Account Number'", "'Dim Account'.'Account Number'"),
    ("glr_month", "'Fact Ledger Postings'.'Report Month'", "'Dim Month'.'Month Start'"),
    ("glr_account", "'Fact Ledger Postings'.'Account Number'", "'Dim Account'.'Account Number'"),
    ("pm_person", "'Fact Person Month'.'Person Number'", "'Dim Person'.'Person Number'"),
    ("pm_month", "'Fact Person Month'.'Report Month'", "'Dim Month'.'Month Start'"),
    ("pm_account", "'Fact Person Month'.'Account Number'", "'Dim Account'.'Account Number'"),
    ("dep_person", "'Dim Dependent'.'Person Number'", "'Dim Person'.'Person Number'"),
]
files["relationships.tmdl"] = "\n".join(
    f"relationship {n}\n{T}fromColumn: {a}\n{T}toColumn: {b}\n" for n, a, b in REL)

TABLES = ["Dim Person", "Dim Dependent", "Dim Month", "Dim Account", "Fact Billing", "Fact Receipts", "Fact Payment Log",
          "Fact Ledger Detail", "Fact Ledger Postings", "Fact Person Month", "_Measures"]
model = open(os.path.join(ROOT, "model.tmdl"), encoding="utf-8").read()
model = model.split("\nref table")[0].rstrip("\n") + "\n"
model += "".join(f"\nref table '{t}'" for t in TABLES) + "\n"
files["model.tmdl"] = model

for rel, text in files.items():
    path = os.path.join(ROOT, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    print("wrote", rel)
