"""CarSales semantic model generator (TMDL) - exam TZ (2).docx.

Source: car_prices.csv (never modified). All cleaning is in Power Query, calculated columns/tables and
measures in DAX, exactly as the TZ asks. Run with this report closed in Power BI Desktop.
"""
import os
import uuid

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NAME = "CarSales_Dashboard"
SM = os.path.join(ROOT, f"{NAME}.SemanticModel")
DEF = os.path.join(SM, "definition")
CSV = r"C:\Users\Asus\Documents\car_prices.csv"

MT = "_Measures"
USD, PCT, INT = "\\$#,0", "0.0%;-0.0%;0.0%", "#,0"


def tag(key):
    """Stable lineage tags, so a rebuild does not break the report."""
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "carsales/" + key))


def q(name):
    return name if all(c.isalnum() or c == "_" for c in name) else "'" + name.replace("'", "''") + "'"


def ind(text, n):
    pad = "\t" * n
    return "\n".join(pad + line if line.strip() else "" for line in text.strip("\n").split("\n"))


def write(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text.rstrip("\n") + "\n")


# ------------------------------------------------------------------ Power Query
M_SALES = r'''
let
    Manba = Csv.Document ( File.Contents ( CsvPath ), [ Delimiter = ",", Columns = 16, Encoding = 65001, QuoteStyle = QuoteStyle.Csv ] ),
    Sarlavha = Table.PromoteHeaders ( Manba, [ PromoteAllScalars = true ] ),
    // 26 ta qatorda ustunlar surilgan (state ichida VIN turibdi) - yaroqsiz
    Surilmagan = Table.SelectRows ( Sarlavha, each Text.Length ( [state] ) = 2 ),
    // TZ 7: make, model, sellingprice bo'sh qatorlar chiqariladi
    Toza = Table.SelectRows ( Surilmagan, each [make] <> "" and [model] <> "" and [sellingprice] <> "" ),
    BoshNull = Table.ReplaceValue ( Toza, "", null, Replacer.ReplaceValue, { "condition", "odometer", "mmr", "body", "transmission", "color", "interior", "trim", "vin" } ),
    Turlar = Table.TransformColumnTypes ( BoshNull, { { "year", Int64.Type }, { "condition", type number }, { "odometer", type number }, { "mmr", type number }, { "sellingprice", type number } }, "en-US" ),
    // make: katta-kichik harf va qisqartmalar bitta nomga keltiriladi
    MakeLugat = [ vw = "Volkswagen", mercedes = "Mercedes-Benz", #"mercedes-b" = "Mercedes-Benz", landrover = "Land Rover", #"chev truck" = "Chevrolet", #"ford truck" = "Ford", #"ford tk" = "Ford", #"dodge tk" = "Dodge", #"gmc truck" = "GMC", #"mazda tk" = "Mazda", #"hyundai tk" = "Hyundai", bmw = "BMW", gmc = "GMC", mini = "MINI", fiat = "FIAT" ],
    Make = Table.TransformColumns ( Turlar, { { "make", each Record.FieldOrDefault ( MakeLugat, Text.Lower ( _ ), Text.Proper ( _ ) ), type text } } ),
    // model: bir xil modelning eng ko'p uchragan yozilishi olinadi (Altima / altima)
    ModelGuruh = Table.Group ( Table.AddColumn ( Table.SelectColumns ( Toza, { "model" } ), "mk", each Text.Lower ( [model] ), type text ), { "mk" }, { { "nom", each List.Mode ( [model] ), type text } } ),
    ModelLugat = Record.FromList ( ModelGuruh[nom], ModelGuruh[mk] ),
    ModelTayyor = Table.TransformColumns ( Make, { { "model", each Record.Field ( ModelLugat, Text.Lower ( _ ) ), type text } } ),
    BodyLugat = [ suv = "SUV", supercrew = "SuperCrew", supercab = "SuperCab", #"crewmax cab" = "CrewMax Cab", #"regular-cab" = "Regular Cab", #"cts coupe" = "CTS Coupe", #"cts wagon" = "CTS Wagon", #"cts-v coupe" = "CTS-V Coupe", #"cts-v wagon" = "CTS-V Wagon", #"tsx sport wagon" = "TSX Sport Wagon" ],
    Matn = Table.TransformColumns ( ModelTayyor, {
        { "body", each if _ = null then "Noma'lum" else Record.FieldOrDefault ( BodyLugat, Text.Lower ( _ ), Text.Proper ( _ ) ), type text },
        { "transmission", each if _ = null then "Noma'lum" else Text.Proper ( _ ), type text },
        { "color", each if _ = null or _ = "—" then "Noma'lum" else Text.Proper ( _ ), type text },
        { "interior", each if _ = null or _ = "—" then "Noma'lum" else Text.Proper ( _ ), type text },
        // "nissan-infiniti lt" va "nissan infiniti lt" - bitta sotuvchi
        { "seller", each Text.Proper ( Text.Replace ( Text.Replace ( Text.Trim ( _ ), "-", " " ), "  ", " " ) ), type text },
        { "state", each Text.Upper ( _ ), type text },
        // 999999 - odometr o'qilmagani belgisi, o'rtachani buzadi
        { "odometer", each if _ = 999999 then null else _, type number },
        // "Tue Dec 16 2014 12:30:00 GMT-0800 (PST)" -> 2014-12-16 (auksionning mahalliy sanasi)
        { "saledate", each Date.FromText ( Text.Middle ( _, 4, 11 ), [ Format = "MMM dd yyyy", Culture = "en-US" ] ), type date }
    } ),
    // 45 xil kuzov nomi diagramma uchun 9 guruhga yig'iladi; slayserda asl body qoladi
    Guruh = Table.AddColumn ( Matn, "Body Group", each
        let b = Text.Lower ( [body] ) in
        if b = "noma'lum" then "Noma'lum"
        else if Text.Contains ( b, "sedan" ) then "Sedan"
        else if b = "suv" then "SUV"
        else if Text.Contains ( b, "hatchback" ) then "Hatchback"
        else if Text.Contains ( b, "minivan" ) then "Minivan"
        else if Text.Contains ( b, "convertible" ) then "Convertible"
        else if Text.Contains ( b, "coupe" ) or b = "koup" then "Coupe"
        else if Text.Contains ( b, "wagon" ) then "Wagon"
        else if Text.Contains ( b, "cab" ) or b = "supercrew" then "Pickup"
        else "Van", type text ),
    Ustunlar = Table.SelectColumns ( Guruh, { "year", "make", "model", "trim", "body", "Body Group", "transmission", "vin", "state", "condition", "odometer", "color", "interior", "seller", "mmr", "sellingprice", "saledate" } )
in
    Ustunlar
'''

STATES = """AL Alabama|AZ Arizona|CA California|CO Colorado|FL Florida|GA Georgia|HI Hawaii|IL Illinois|IN Indiana|LA Louisiana
MA Massachusetts|MD Maryland|MI Michigan|MN Minnesota|MO Missouri|MS Mississippi|NC North Carolina|NE Nebraska|NJ New Jersey
NM New Mexico|NV Nevada|NY New York|OH Ohio|OK Oklahoma|OR Oregon|PA Pennsylvania|SC South Carolina|TN Tennessee|TX Texas
UT Utah|VA Virginia|WA Washington|WI Wisconsin|PR Puerto Rico|AB Alberta|NS Nova Scotia|ON Ontario|QC Quebec"""


def m_states():
    rows = []
    for part in STATES.replace("\n", "|").split("|"):
        code, nm = part[:2], part[3:].strip()
        country = "Canada" if code in ("AB", "NS", "ON", "QC") else "United States"
        loc = nm if code == "PR" else f"{nm}, {country}"
        rows.append(f'        {{ "{code}", "{nm}", "{country}", "{loc}" }}')
    return ("let\n    Jadval = #table ( type table [ state = text, State = text, Country = text, Location = text ], {\n"
            .replace("State = text", "#\"State Name\" = text") + ",\n".join(rows) + "\n    } )\nin\n    Jadval")


# ------------------------------------------------------------------ columns
def c(name, dtype, fmt=None, summ="none", hidden=False, extra=(), src=None):
    return dict(name=name, dtype=dtype, fmt=fmt, summ=summ, hidden=hidden, extra=list(extra), src=src or name)


SALES = [c("year", "int64", "0"), c("make", "string"), c("model", "string"), c("trim", "string"), c("body", "string"),
         c("Body Group", "string"), c("transmission", "string"), c("vin", "string"), c("state", "string"),
         c("condition", "double", "0.0"), c("odometer", "double", INT), c("color", "string"), c("interior", "string"),
         c("seller", "string"), c("mmr", "double", USD), c("sellingprice", "double", USD),
         c("saledate", "dateTime", "dd.mm.yyyy")]

# TZ 7: calculated columns (DAX)
CALC = [("Sale Month", "string", 'FORMAT ( Sales[saledate], "MMM yyyy" )', None, ["sortByColumn: 'Sale Month No'"], False),
        ("Sale Month No", "int64", "YEAR ( Sales[saledate] ) * 100 + MONTH ( Sales[saledate] )", "0", [], True),
        ("Price Category", "string",
         'SWITCH ( TRUE (), Sales[sellingprice] < 10000, "Low", Sales[sellingprice] <= 20000, "Medium", "High" )',
         None, ["sortByColumn: 'Price Category No'"], False),
        ("Price Category No", "int64",
         "SWITCH ( TRUE (), Sales[sellingprice] < 10000, 1, Sales[sellingprice] <= 20000, 2, 3 )", "0", [], True),
        ("MMR Diff %", "double", "DIVIDE ( Sales[sellingprice] - Sales[mmr], Sales[mmr] )", "0.0%", [], False)]

# ------------------------------------------------------------------ calculated tables
CALENDAR = '''
ADDCOLUMNS (
    CALENDAR ( DATE ( YEAR ( MIN ( Sales[saledate] ) ), 1, 1 ), EOMONTH ( MAX ( Sales[saledate] ), 0 ) ),
    "Year", YEAR ( [Date] ),
    "Quarter", "Q" & QUARTER ( [Date] ),
    "Month Name", FORMAT ( [Date], "MMMM", "en-US" ),
    "Month No", MONTH ( [Date] ),
    "Year Month", FORMAT ( [Date], "yyyy-MM" ),
    "Year Quarter", YEAR ( [Date] ) & " Q" & QUARTER ( [Date] ),
    "Year Month No", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
    "Year Quarter No", YEAR ( [Date] ) * 10 + QUARTER ( [Date] )
)
'''
CAL_COLS = [("Date", "dateTime", "dd.mm.yyyy", ["isKey"], False), ("Year", "int64", "0", [], False),
            ("Quarter", "string", None, [], False),
            ("Month Name", "string", None, ["sortByColumn: 'Month No'"], False), ("Month No", "int64", "0", [], True),
            ("Year Month", "string", None, ["sortByColumn: 'Year Month No'"], False),
            ("Year Quarter", "string", None, ["sortByColumn: 'Year Quarter No'"], False),
            ("Year Month No", "int64", "0", [], True), ("Year Quarter No", "int64", "0", [], True)]

# ------------------------------------------------------------------ measures
M = []


def meas(name, dax, fmt, folder, desc):
    M.append((name, dax, fmt, folder, desc))


F1, F2, F3, F4, F5 = "1. KPI", "2. DAX measures", "3. Time intelligence", "4. Bonus", "5. Dizayn"
meas("Total Sales Revenue", "SUM ( Sales[sellingprice] )", USD, F1, "TZ: SUM of sellingprice")
meas("Total Cars Sold", "COUNT ( Sales[vin] )", INT, F1, "TZ: COUNT of VIN")
meas("Average Selling Price", "AVERAGE ( Sales[sellingprice] )", USD, F1, "TZ: o'rtacha sotish narxi")
meas("Average Car Condition", "AVERAGE ( Sales[condition] )", "0.0", F1, "TZ: o'rtacha holat (1-49 shkala)")
meas("Average Odometer Reading", "AVERAGE ( Sales[odometer] )", INT, F1, "TZ: o'rtacha odometr (999999 chiqarilgan)")
meas("% Difference vs MMR", """
VAR Baza = FILTER ( Sales, NOT ISBLANK ( Sales[mmr] ) )
RETURN
    DIVIDE ( SUMX ( Baza, Sales[sellingprice] - Sales[mmr] ), SUMX ( Baza, Sales[mmr] ) )
""", PCT, F1, "TZ: (sellingprice - mmr) / mmr, yig'indilar nisbati")

meas("Cars Sold Above MMR", """
COUNTROWS ( FILTER ( Sales, NOT ISBLANK ( Sales[mmr] ) && Sales[sellingprice] > Sales[mmr] ) )
""", INT, F2, "TZ: MMR dan yuqori narxda sotilgan mashinalar soni")
meas("% Above MMR Price", """
DIVIDE ( [Cars Sold Above MMR], COUNTROWS ( FILTER ( Sales, NOT ISBLANK ( Sales[mmr] ) ) ) )
""", PCT, F2, "TZ: MMR dan yuqori narxda sotilganlar foizi")
meas("Avg Selling Price by Make", """
CALCULATE ( [Average Selling Price], ALLSELECTED ( Sales ), VALUES ( Sales[make] ) )
""", USD, F2, "TZ: brend bo'yicha o'rtacha narx; model qatorida ham brend o'rtachasini ko'rsatadi")
meas("Make Rank", """
IF ( ISINSCOPE ( Sales[make] ), RANKX ( ALLSELECTED ( Sales[make] ), [Total Cars Sold],, DESC, DENSE ) )
""", "0", F2, "Brendning savdo hajmi bo'yicha o'rni")
meas("Top 5 Brands Cars Sold", "IF ( [Make Rank] <= 5, [Total Cars Sold] )", INT, F2, "TZ: savdo hajmi bo'yicha top 5 brend")
meas("Avg Condition by Body Type", """
CALCULATE ( [Average Car Condition], ALLSELECTED ( Sales ), VALUES ( Sales[Body Group] ) )
""", "0.0", F2, "TZ: kuzov turi bo'yicha o'rtacha holat")
meas("Sales by Transmission Type", """
CALCULATE ( [Total Sales Revenue], ALLSELECTED ( Sales ), VALUES ( Sales[transmission] ) )
""", USD, F2, "TZ: transmissiya turi bo'yicha savdo")
meas("Price Deviation from MMR", """
SUMX ( FILTER ( Sales, NOT ISBLANK ( Sales[mmr] ) ), Sales[sellingprice] - Sales[mmr] )
""", "\\$#,0;-\\$#,0;\\$0", F2, "TZ: narxning MMR dan og'ishi (Variance), $")
meas("Price Deviation per Car", """
DIVIDE ( [Price Deviation from MMR], COUNTROWS ( FILTER ( Sales, NOT ISBLANK ( Sales[mmr] ) ) ) )
""", "\\$#,0;-\\$#,0;\\$0", F2, "Bitta mashinaga to'g'ri keladigan og'ish, $")

meas("Revenue Previous Month", "CALCULATE ( [Total Sales Revenue], DATEADD ( 'Calendar'[Date], -1, MONTH ) )", USD, F3,
     "Oldingi oy daromadi")
meas("Revenue MoM %", """
VAR Oldingi = [Revenue Previous Month]
RETURN
    IF ( NOT ISBLANK ( Oldingi ) && NOT ISBLANK ( [Total Sales Revenue] ), DIVIDE ( [Total Sales Revenue] - Oldingi, Oldingi ) )
""", PCT, F3, "Oldingi oyga nisbatan o'zgarish")
meas("Revenue YTD", "TOTALYTD ( [Total Sales Revenue], 'Calendar'[Date] )", USD, F3, "Yil boshidan jami")

meas("MMR Margin Value", "SELECTEDVALUE ( 'MMR Margin'[MMR Margin], 0.05 )", "0%", F4, "What-if: tanlangan chegara, standart 5%")
meas("Model Rank", """
IF (
    ISINSCOPE ( Sales[model] ),
    RANKX ( ALLSELECTED ( Sales[make], Sales[model] ), [Total Cars Sold],, DESC, DENSE )
)
""", "0", F4, "RANKX: eng ko'p sotilgan modellar reytingi")
meas("Price Status", """
VAR Farq = [% Difference vs MMR]
VAR Chegara = [MMR Margin Value]
RETURN
    SWITCH ( TRUE (), ISBLANK ( Farq ), BLANK (), Farq > Chegara, "Overpriced", Farq < - Chegara, "Underpriced", "Fair" )
""", None, F4, "DAX tasnif: Fair / Overpriced / Underpriced")
meas("Cars by Price Class", """
VAR Chegara = [MMR Margin Value]
VAR Sinf = SELECTEDVALUE ( 'Price Class'[Price Class] )
RETURN
    SWITCH (
        Sinf,
        "Overpriced", CALCULATE ( COUNTROWS ( Sales ), KEEPFILTERS ( Sales[MMR Diff %] > Chegara ) ),
        "Underpriced", CALCULATE ( COUNTROWS ( Sales ), KEEPFILTERS ( Sales[MMR Diff %] < - Chegara && NOT ISBLANK ( Sales[MMR Diff %] ) ) ),
        "Fair", CALCULATE ( COUNTROWS ( Sales ), KEEPFILTERS ( Sales[MMR Diff %] >= - Chegara && Sales[MMR Diff %] <= Chegara && NOT ISBLANK ( Sales[MMR Diff %] ) ) ),
        COUNTROWS ( FILTER ( Sales, NOT ISBLANK ( Sales[mmr] ) ) )
    )
""", INT, F4, "Har bir mashina alohida tasniflanadi, chegara what-if slayseridan")

meas("Deviation Color", 'IF ( [% Difference vs MMR] >= 0, "#0F8F72", "#D9480F" )', None, F5, "MMR dan yuqori - yashil, past - qizil")
meas("Bitta rang", '"#1C6E9E"', None, F5, "Treemap uchun bitta rang")
meas("Selected Car Title", """
VAR Mk = SELECTEDVALUE ( Sales[make], "Barcha brendlar" )
VAR Md = SELECTEDVALUE ( Sales[model] )
RETURN
    Mk & IF ( ISBLANK ( Md ), "", " " & Md )
""", None, F5, "Drill-through va tooltip sarlavhasi")


# ------------------------------------------------------------------ writers
def column_block(table, x, calc_table=False):
    out = [f"\tcolumn {q(x['name'])}", f"\t\tdataType: {x['dtype']}"]
    if x["hidden"]:
        out.append("\t\tisHidden")
    if x["fmt"]:
        out.append(f"\t\tformatString: {x['fmt']}")
    out += [f"\t\tlineageTag: {tag(table + '.' + x['name'])}", f"\t\tsummarizeBy: {x['summ']}"]
    if calc_table:
        out.append("\t\tisNameInferred")
    out.append(f"\t\tsourceColumn: {x['src']}")
    out += [f"\t\t{e}" for e in x["extra"]]
    out += ["", "\t\tannotation SummarizationSetBy = User"]
    if x["dtype"] == "dateTime":
        out += ["", "\t\tannotation UnderlyingDateTimeDataType = Date"]
    return "\n".join(out)


def calc_table(table, cols, dax, extra_head=()):
    parts = [f"table {q(table)}", f"\tlineageTag: {tag(table)}", *extra_head, ""]
    for x in cols:
        parts += [column_block(table, x, True), ""]
    parts += [f"\tpartition {q(table)} = calculated", "\t\tmode: import", "\t\tsource =", ind(dax, 4), "",
              "\tannotation PBI_Id = " + tag(table + "/id").replace("-", "")]
    return "\n".join(parts)


def build():
    tdir = os.path.join(DEF, "tables")
    if os.path.isdir(tdir):
        for f in os.listdir(tdir):
            os.remove(os.path.join(tdir, f))

    # Sales
    parts = ["table Sales", f"\tlineageTag: {tag('Sales')}", ""]
    for x in SALES:
        parts += [column_block("Sales", x), ""]
    for nm, dt, dax, fmt, extra, hidden in CALC:
        parts += [f"\tcolumn {q(nm)} = {dax}", f"\t\tdataType: {dt}"]
        if hidden:
            parts.append("\t\tisHidden")
        if fmt:
            parts.append(f"\t\tformatString: {fmt}")
        parts += [f"\t\tlineageTag: {tag('Sales.' + nm)}", "\t\tsummarizeBy: none", *[f"\t\t{e}" for e in extra], "",
                  "\t\tannotation SummarizationSetBy = User", ""]
    parts += ["\tpartition Sales = m", "\t\tmode: import", "\t\tsource =", ind(M_SALES, 4), "",
              "\tannotation PBI_ResultType = Table"]
    write(os.path.join(tdir, "Sales.tmdl"), "\n".join(parts))

    # State dimension
    scol = [c("state", "string", hidden=True, extra=["isKey"]), c("State Name", "string"), c("Country", "string"),
            c("Location", "string", extra=["dataCategory: StateOrProvince"])]
    parts = ["table State", f"\tlineageTag: {tag('State')}", ""]
    for x in scol:
        parts += [column_block("State", x), ""]
    parts += ["\tpartition State = m", "\t\tmode: import", "\t\tsource =", ind(m_states(), 4), "",
              "\tannotation PBI_ResultType = Table"]
    write(os.path.join(tdir, "State.tmdl"), "\n".join(parts))

    # Calendar, what-if parameter, price classes, trend field parameter
    write(os.path.join(tdir, "Calendar.tmdl"), calc_table(
        "Calendar", [c(n, d, f, extra=e, hidden=h, src=f"[{n}]") for n, d, f, e, h in CAL_COLS], CALENDAR,
        ["\tdataCategory: Time"]))
    mm = c("MMR Margin", "double", "0%", src="[MMR Margin]")
    text = calc_table("MMR Margin", [mm],
                      'SELECTCOLUMNS ( GENERATESERIES ( 1, 20, 1 ), "MMR Margin", DIVIDE ( [Value], 100 ) )')
    text = text.replace("\t\tannotation SummarizationSetBy = User",
                        "\t\textendedProperty ParameterMetadata =\n\t\t\t\t{\n\t\t\t\t  \"version\": 0\n\t\t\t\t}\n\n"
                        "\t\tannotation SummarizationSetBy = User", 1)
    write(os.path.join(tdir, "MMR Margin.tmdl"), text)
    write(os.path.join(tdir, "Price Class.tmdl"), calc_table(
        "Price Class", [c("Price Class", "string", src="[Price Class]", extra=["sortByColumn: 'Class No'"]),
                        c("Class No", "int64", "0", hidden=True, src="[Class No]")],
        'DATATABLE ( "Price Class", STRING, "Class No", INTEGER, { { "Underpriced", 1 }, { "Fair", 2 }, { "Overpriced", 3 } } )'))

    t = "Trend davri"
    write(os.path.join(tdir, f"{t}.tmdl"), f"""table '{t}'
	lineageTag: {tag(t)}

	column '{t}'
		dataType: string
		lineageTag: {tag(t + '1')}
		summarizeBy: none
		sourceColumn: [Value1]
		sortByColumn: '{t} Order'

		relatedColumnDetails
			groupByColumn: '{t} Fields'

		annotation SummarizationSetBy = Automatic

	column '{t} Fields'
		dataType: string
		isHidden
		lineageTag: {tag(t + '2')}
		summarizeBy: none
		sourceColumn: [Value2]
		sortByColumn: '{t} Order'

		extendedProperty ParameterMetadata =
				{{
				  "version": 3,
				  "kind": 2
				}}

		annotation SummarizationSetBy = Automatic

	column '{t} Order'
		dataType: int64
		isHidden
		formatString: 0
		lineageTag: {tag(t + '3')}
		summarizeBy: sum
		sourceColumn: [Value3]

		annotation SummarizationSetBy = Automatic

	partition '{t}' = calculated
		mode: import
		source =
				{{
				    ( "Oylik", NAMEOF ( 'Calendar'[Year Month] ), 0 ),
				    ( "Choraklik", NAMEOF ( 'Calendar'[Year Quarter] ), 1 )
				}}

	annotation PBI_Id = {tag(t + '/id').replace('-', '')}
""")

    # measures
    parts = [f"table {MT}", f"\tlineageTag: {tag(MT)}", ""]
    for nm, dax, fmt, folder, desc in M:
        parts += [f"\t/// {desc}", f"\tmeasure {q(nm)} =", ind(dax, 3)]
        if fmt:
            parts.append(f"\t\tformatString: {fmt}")
        parts += [f"\t\tdisplayFolder: {folder}", f"\t\tlineageTag: {tag('m/' + nm)}", ""]
    parts += ["\tcolumn Ustun", "\t\tdataType: string", "\t\tisHidden", f"\t\tlineageTag: {tag('ustun')}",
              "\t\tsummarizeBy: none", "\t\tsourceColumn: Ustun", "", "\t\tannotation SummarizationSetBy = Automatic", "",
              f"\tpartition {MT} = m", "\t\tmode: import", "\t\tsource =", ind("#table ( type table [Ustun = text], {} )", 4),
              "", "\tannotation PBI_ResultType = Table"]
    write(os.path.join(tdir, f"{MT}.tmdl"), "\n".join(parts))

    write(os.path.join(DEF, "relationships.tmdl"),
          f"relationship {tag('r1')}\n\tfromColumn: Sales.saledate\n\ttoColumn: Calendar.Date\n\n"
          f"relationship {tag('r2')}\n\tfromColumn: Sales.state\n\ttoColumn: State.state\n")
    write(os.path.join(DEF, "expressions.tmdl"),
          f'expression CsvPath = "{CSV}" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]\n'
          f"\tlineageTag: {tag('CsvPath')}\n\n\tannotation PBI_ResultType = Text\n")
    order = ["Sales", "State", "Calendar", "MMR Margin", "Price Class", "Trend davri", MT]
    write(os.path.join(DEF, "model.tmdl"),
          "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tsourceQueryCulture: en-US\n"
          "\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n\n"
          "annotation __PBI_TimeIntelligenceEnabled = 0\n\nannotation PBI_ProTooling = [\"DevMode\"]\n\n"
          "annotation PBI_QueryOrder = [\"CsvPath\",\"Sales\",\"State\",\"_Measures\"]\n\n"
          + "\n".join(f"ref table {q(t)}" for t in order) + "\n\nref cultureInfo en-US\n")
    write(os.path.join(DEF, "database.tmdl"), "database\n\tcompatibilityLevel: 1606\n")
    write(os.path.join(DEF, "cultures", "en-US.tmdl"), "cultureInfo en-US\n")
    write(os.path.join(SM, "definition.pbism"), '{\n  "version": "4.2",\n  "settings": {}\n}\n')
    write(os.path.join(SM, ".platform"), """{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
  "metadata": { "type": "SemanticModel", "displayName": "%s" },
  "config": { "version": "2.0", "logicalId": "%s" }
}""" % (NAME, tag("sm")))
    print("model written:", len(order), "tables,", len(M), "measures")


if __name__ == "__main__":
    build()
