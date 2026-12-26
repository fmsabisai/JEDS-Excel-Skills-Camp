"""Builds every practice and solution workbook with desktop Excel, then checks them.

Needs Windows, Microsoft Excel, Node, and the Python packages pywin32 and pillow. From the project folder:
    node tests/labs.test.js labs.json
    python tools/build_workbooks.py labs.json        (all of them)
    python tools/build_workbooks.py labs.json 0      (only the workbook with this number)
"""
import json, math, random, re, sys
from pathlib import Path
import win32com.client as w32

ROOT = Path(__file__).resolve().parent.parent
LABS = json.loads(Path(sys.argv[1]).read_text(encoding='utf8'))
ONLY = {int(a) for a in sys.argv[2:]}
OUT, SOL, IMG = ROOT / 'workbooks', ROOT / 'workbooks' / 'solutions', ROOT / 'assets' / 'img'
SOL.mkdir(parents=True, exist_ok=True)
rgb = lambda h: int(h[4:6] + h[2:4] + h[0:2], 16)
RED, SUN, GREY, INK, PALE, INPUT, LINE = map(rgb, ('DA291C', 'F0B323', '6D6F71', '373737', 'FFF6DC', 'F4F4F4', 'D9D9D9'))


def rows(start, data):
    """[[..],[..]] placed from column A at row `start`."""
    return {f'{chr(65 + j)}{start + i}': v for i, r in enumerate(data) for j, v in enumerate(r) if v is not None}


class P:
    """One practice sheet. ans = [(task, range, model formula, options)]"""
    def __init__(s, name, title, task, cells, ans, panel='F', widths=None, fmt=None, charts=(), after=None, manual=()):
        s.__dict__.update(locals()); del s.__dict__['s']


_ = None
random.seed(35)
# ---------------------------------------------------------------- practice content
BOOK = {}
BOOK[0] = ('00-first-steps', 'First steps in Excel', [
    P('Shopping', '1. A shopping list', 'Click D6, type =B6*C6 and press Enter. Drag the small corner square of D6 down to D9. Then add the total in D11 with =SUM(D6:D9).',
      rows(5, [['Item', 'Price (N$)', 'Quantity', 'Cost (N$)'], ['Exercise book', 18, 5], ['Pen', 7, 4], ['Calculator', 240, 1], ['Ruler', 15, 2], [_], ['Total']]),
      [('Price times quantity, copied down', 'D6:D9', '=B6*C6', {}), ('Total cost', 'D11', '=SUM(D6:D9)', {})], fmt={'D6:D11': '#,##0.00'},
      manual=['Change the number of pens to 10 and watch the total', 'Make the total bold']),
    P('Marks', '2. Test marks', 'Use one function in each yellow cell. Each one looks at the marks in B6 to B15.',
      rows(5, [['Student', 'Mark (%)', _, 'Question', 'Answer'], ['Student 1', 62, _, 'Average mark'], ['Student 2', 48, _, 'Highest mark'], ['Student 3', 75, _, 'Lowest mark'], ['Student 4', 81, _, 'Number of marks'], *[[f'Student {i}', m] for i, m in zip(range(5, 11), (55, 69, 90, 37, 58, 66))]]),
      [('Average: use AVERAGE', 'E6', '=AVERAGE(B6:B15)', {}), ('Highest: use MAX', 'E7', '=MAX(B6:B15)', {}), ('Lowest: use MIN', 'E8', '=MIN(B6:B15)', {}), ('How many: use COUNT', 'E9', '=COUNT(B6:B15)', {})], panel='G', fmt={'E6': '0.0'},
      manual=['Make column A wider or narrower by dragging the line between A and B']),
    P('Budget', '3. A monthly budget', 'Add up the costs, then find what is left. The amounts are examples: replace them with your own.',
      rows(5, [['Money in (N$)', 4500], [_], ['Costs', 'N$'], ['Rent', 1800], ['Food', 1200], ['Taxi', 450], ['Airtime', 150], ['Books', 300], [_], ['Total costs'], ['Money left']]),
      [('Add all costs with SUM', 'B14', '=SUM(B8:B12)', {}), ('Money in minus total costs', 'B15', '=B5-B14', {})], fmt={'B5:B15': '#,##0.00'},
      manual=['Give the heading row 7 a colour and make it bold', 'Draw a column chart of A7 to B12', 'Save the file in your Excel Camp folder']),
])
BOOK[1] = ('01-column-and-pump', 'Set up a calculation someone else can check', [
    P('Footing', 'Bearing pressure under a pad footing', 'Complete the calculation. Then change the footing size until the utilisation is just below 1.',
      rows(5, [['Column load, N', 900, 'kN'], ['Footing length, L', 2.4, 'm'], ['Footing width, B', 2.4, 'm'], ['Footing thickness, t', .5, 'm'], ['Concrete unit weight', 25, 'kN/m³'], ['Allowable bearing pressure', 200, 'kPa'], [_], ['Self-weight', _, 'kN'], ['Total load', _, 'kN'], ['Bearing pressure', _, 'kPa'], ['Utilisation', _, '–'], ['Extra column load possible', _, 'kN']]),
      [('Self-weight = L B t × unit weight', 'B12', '=B6*B7*B8*B9', {}), ('Total load', 'B13', '=B5+B12', {}), ('Pressure = total load ÷ area', 'B14', '=B13/(B6*B7)', {}), ('Utilisation', 'B15', '=B14/B10', {}), ('Load that could still be added', 'B16', '=(B10-B14)*B6*B7', {})]),
    P('Pump energy', 'What a borehole pump costs to run', 'The tariff is illustrative. Look up the current one for your area and see what changes.',
      rows(5, [['Motor output', 15, 'kW'], ['Motor efficiency', .9, '–'], ['Running time per day', 6, 'h'], ['Days per month', 26, 'days'], ['Tariff', 2.1, 'N$/kWh'], [_], ['Electrical input', _, 'kW'], ['Energy per month', _, 'kWh'], ['Cost per month', _, 'N$'], ['Cost per year', _, 'N$']]),
      [('Input = output ÷ efficiency', 'B11', '=B5/B6', {}), ('Energy per month', 'B12', '=B11*B7*B8', {}), ('Cost per month', 'B13', '=B12*B9', {}), ('Cost per year', 'B14', '=B13*12', {})]),
])
BOOK[2] = ('02-design-tables', 'Write one formula, fill a whole table', [
    P('Deflection', 'Midspan deflection of a beam (mm)', 'δ = 5wL⁴ ÷ (384EI). Write one formula in B9 and fill it across and down. E is in GPa and I in cm⁴, so multiply E·I by 0.01 to get kN·m².',
      rows(5, [['E (GPa)', 200], ['I (cm⁴)', 8360], [_], ['Span L (m) ↓   Load w (kN/m) →', 5, 10, 15, 20], [3], [4], [5], [6], [7], [8]]),
      [('Deflection table, one formula', 'B9:E14', '=5*B$8*$A9^4/(384*$B$5*$B$6*0.01)*1000', {})], panel='G', fmt={'B9:E14': '0.0'}),
    P('Pipe velocity', 'Velocity in a pipe (m/s)', 'Flow is in L/s and diameter in mm. After filling the table, use conditional formatting to colour velocities between 0.6 and 2.0 m/s.',
      rows(5, [['Flow (L/s) ↓   Diameter (mm) →', 80, 100, 150, 200, 250], [5], [10], [20], [30], [50]]),
      [('Velocity table, one formula', 'B6:F10', '=($A6/1000)/(PI()*(B$5/1000)^2/4)', {})], panel='H', fmt={'B6:F10': '0.00'}),
    P('Rebar areas', 'Area of reinforcing bars (mm²)', 'The table in the back of every concrete textbook, from one formula. Round to whole mm².',
      rows(5, [['Number of bars ↓   Diameter (mm) →', 10, 12, 16, 20, 25, 32], [1], [2], [3], [4], [5], [6], [8], [10]]),
      [('Area table, one rounded formula', 'B6:G13', '=ROUND($A6*PI()*B$5^2/4,0)', {})], panel='I', fmt={'B6:G13': '0'}),
])
BOOK[3] = ('03-functions-and-units', 'Use the functions engineers need', [
    P('Traverse', 'Closed traverse with bearings', 'ΔE = d sin θ and ΔN = d cos θ, with bearings in degrees from north. A closed traverse should return to its start.',
      rows(5, [['Leg', 'Distance (m)', 'Bearing (°)', 'ΔE (m)', 'ΔN (m)'], ['A–B', 120.45, 45.2], ['B–C', 98.32, 132.75], ['C–D', 141.1, 221.4], ['D–A', 101.2, 316.62], [_], ['Total', _, _], ['Misclosure (m)'], ['Accuracy 1 :']]),
      [('ΔE column', 'D6:D9', '=B6*SIN(RADIANS(C6))', {}), ('ΔN column', 'E6:E9', '=B6*COS(RADIANS(C6))', {}), ('Total ΔE and ΔN', 'D11:E11', '=SUM(D6:D9)', {}), ('Misclosure = √(ΣΔE² + ΣΔN²)', 'B12', '=SQRT(D11^2+E11^2)', {}), ('Accuracy = total distance ÷ misclosure', 'B13', '=SUM(B6:B9)/B12', {})],
      panel='G', fmt={'D6:E11': '0.000', 'B12': '0.000', 'B13': '0'}),
    P('Head loss', 'Head loss in a pipeline', 'Haaland: 1/√f = −1.8 log₁₀[(ε/D ÷ 3.7)^1.11 + 6.9/Re]. Then hf = f (L/D) V²/(2g).',
      rows(5, [['Flow, Q', 18, 'L/s'], ['Diameter, D', 150, 'mm'], ['Length, L', 1200, 'm'], ['Roughness, ε', .1, 'mm'], ['Kinematic viscosity, ν', .000001, 'm²/s'], ['Gravity, g', 9.81, 'm/s²'], [_], ['Velocity', _, 'm/s'], ['Reynolds number', _, '–'], ['Friction factor', _, '–'], ['Head loss', _, 'm'], ['Pressure loss', _, 'kPa']]),
      [('Velocity', 'B12', '=(B5/1000)/(PI()*(B6/1000)^2/4)', {}), ('Reynolds number', 'B13', '=B12*(B6/1000)/B9', {}), ('Haaland friction factor', 'B14', '=(-1.8*LOG10((B8/B6/3.7)^1.11+6.9/B13))^-2', {}), ('Head loss', 'B15', '=B14*B7/(B6/1000)*B12^2/(2*B10)', {}), ('Pressure loss = ρgh, water at 1000 kg/m³', 'B16', '=B15*B10', {})],
      fmt={'B9': '0.0E+00', 'B12': '0.000', 'B13': '#,##0', 'B14': '0.00000', 'B15:B16': '0.00'}),
    P('Quantities', 'Slab quantities, rounded for ordering', 'Order whole units only. Add the waste before you round.',
      rows(5, [['Slab length', 14.5, 'm'], ['Slab width', 9.2, 'm'], ['Slab thickness', 150, 'mm'], ['Waste allowance', .05, '–'], ['Truck capacity', 6, 'm³'], ['Bar spacing', 200, 'mm'], ['Edge cover', 40, 'mm'], [_], ['Concrete with waste', _, 'm³'], ['Trucks', _, 'trucks'], ['Order volume, up to the next 0.5 m³', _, 'm³'], ['Bars across the length', _, 'bars']]),
      [('Concrete including waste', 'B13', '=B5*B6*B7/1000*(1+B8)', {}), ('Whole trucks', 'B14', '=ROUNDUP(B13/B9,0)', {}), ('Next 0.5 m³', 'B15', '=CEILING(B13,0.5)', {}), ('Bars = spaces (rounded up) + 1', 'B16', '=ROUNDUP((B5*1000-2*B11)/B10,0)+1', {})]),
])
BOOK[4] = ('04-decisions-and-lookups', 'Make decisions and look up design data', [
    P('Beam checks', 'Check a schedule of beams', 'A beam passes if both utilisations are at most 1. Status: "Fail" above 1, "Tight" above 0.9, otherwise "OK", based on the larger utilisation.',
      rows(5, [['Beam', 'M (kN·m)', 'M capacity', 'V (kN)', 'V capacity', 'Util. M', 'Util. V', 'Governing', 'Status'], ['B1', 86, 120, 74, 180], ['B2', 131, 120, 96, 180], ['B3', 112, 120, 101, 180], ['B4', 64, 95, 143, 150], ['B5', 58, 95, 152, 150], ['B6', 90, 95, 60, 150]]),
      [('Moment utilisation', 'F6:F11', '=B6/C6', {}), ('Shear utilisation', 'G6:G11', '=D6/E6', {}), ('Larger of the two', 'H6:H11', '=MAX(F6:G6)', {}), ('Status text', 'I6:I11', '=IF(H6>1,"Fail",IF(H6>0.9,"Tight","OK"))', {})], panel='K', fmt={'F6:H11': '0.00'}),
    P('Cable schedule', 'Size the cables for a workshop', 'Single-phase circuits. Pick the smallest cable that carries the current, then check the voltage drop against the limit. Catalogue values are illustrative.',
      {**rows(5, [['Circuit', 'Current (A)', 'Length (m)', 'Size (mm²)', 'R (mΩ/m)', 'Drop (V)', 'Drop OK?'], ['Lights', 9, 40], ['Sockets', 24, 28], ['Welder', 58, 22], ['Compressor', 39, 55], ['Lathe', 31, 18], ['Office', 18, 65]]),
       **rows(14, [['Limit on drop (V)', 11.5], [_], ['Size (mm²)', 'Rating (A)', 'R (mΩ/m)'], [2.5, 27, 7.41], [4, 36, 4.61], [6, 46, 3.08], [10, 63, 1.83], [16, 85, 1.15], [25, 112, .727]])},
      [('Smallest suitable size', 'D6:D11', '=INDEX($A$17:$A$22,COUNTIF($B$17:$B$22,"<"&B6)+1)', {}), ('Resistance of that size', 'E6:E11', '=INDEX($C$17:$C$22,MATCH(D6,$A$17:$A$22,0))', {}), ('Voltage drop = 2 I L R ÷ 1000', 'F6:F11', '=2*B6*C6*E6/1000', {}), ('"Yes" or "No"', 'G6:G11', '=IF(F6<=$B$14,"Yes","No")', {})], panel='I', fmt={'F6:F11': '0.0'}),
])
BOOK[5] = ('05-charts', 'Draw charts that hold up in a report', [
    P('Pump curve', 'Pump and system curves', 'Fill the columns, then draw both curves on one scatter chart with axis titles and units. Mark the operating point as a third series with one marker.',
      rows(5, [['Shut-off head H₀ (m)', 62], ['Pump coefficient a', .012], ['Static head Hs (m)', 24], ['System coefficient b', .017], ['Operating flow (L/s)'], ['Operating head (m)'], [_], ['Q (L/s)', 'Pump H (m)', 'System H (m)'], [0], [8], [16], [24], [32], [40], [48]]),
      [('Pump head', 'B13:B19', '=$B$5-$B$6*A13^2', {}), ('System head', 'C13:C19', '=$B$7+$B$8*A13^2', {}), ('Operating flow', 'B9', '=SQRT((B5-B7)/(B6+B8))', {}), ('Operating head', 'B10', '=B5-B6*B9^2', {})],
      fmt={'B9:B10': '0.0', 'B13:C19': '0.0'}, manual=['Scatter chart with smooth lines, not a line chart', 'Both axes have a title and a unit', 'The operating point is marked and labelled']),
    P('Tensile test', 'Stress–strain curve from a tensile test', 'Made-up test data. Calculate stress and strain, plot them, and take E from the elastic part, rows 11 to 15.',
      rows(5, [['Diameter (mm)', 10], ['Gauge length (mm)', 50], ['Area (mm²)'], ['E (GPa)'], [_], ['Force (kN)', 'Extension (mm)', 'Stress (MPa)', 'Strain (–)'], [0, 0], [4.8, .015], [9.5, .030], [14.2, .046], [18.9, .060], [24.4, .100], [25.1, .400], [29.8, 1.6], [34.2, 4.1], [35.9, 7.2], [33.0, 9.4]]),
      [('Area', 'B7', '=PI()*B5^2/4', {}), ('Stress', 'C11:C21', '=A11*1000/$B$7', {}), ('Strain', 'D11:D21', '=B11/$B$6', {}), ('E from the elastic points only', 'B8', '=SLOPE(C11:C15,D11:D15)/1000', {})],
      fmt={'B7': '0.00', 'B8': '0.0', 'C11:C21': '0', 'D11:D21': '0.0000'}, manual=['Strain on the x-axis, stress on the y-axis', 'Markers for data, trendline on the elastic points only', 'Trendline equation agrees with your SLOPE value']),
])
sites, tests = ['Ongwediva', 'Oshakati', 'Ondangwa', 'Eenhana'], []
mu = {'Ongwediva': 36, 'Oshakati': 33.5, 'Ondangwa': 35, 'Eenhana': 32}
for i in range(240):
    s, age = random.choice(sites), random.choice([7, 28, 28])
    tests.append([f'C{i + 1:03d}', s, age, random.choice(['25/30', '30/37']), round(random.gauss(mu[s] * (.72 if age == 7 else 1), 2.8), 1), round(random.gauss(78, 14) / 5) * 5])
BOOK[6] = ('06-site-data', 'Clean and summarise site and lab data', [
    P('Clean', 'Repair a messy delivery list', 'Column A mixes supplier and town, separated by a comma. Column B has units and spaces. Produce clean columns.',
      rows(5, [['Raw supplier', 'Raw mass', 'Supplier', 'Town', 'Mass (t)'], ['  northern sand , ondangwa', ' 12.4 t'], ['OKAVANGO STONE,rundu ', '9.85 t '], [' namib cement,  oshikango', '30 t'], ['Etosha Steel , TSUMEB', '  7.25 t'], [_], ['Total']]),
      [('Supplier in Proper Case', 'C6:C9', '=PROPER(TRIM(LEFT(A6,FIND(",",A6)-1)))', {}), ('Town in Proper Case', 'D6:D9', '=PROPER(TRIM(MID(A6,FIND(",",A6)+1,50)))', {}), ('Mass as a number', 'E6:E9', '=VALUE(TRIM(SUBSTITUTE(B6,"t","")))', {}), ('Total mass', 'E11', '=SUM(E6:E9)', {})], panel='G'),
    P('Summary', 'Summarise 240 cube tests', 'The records are on the Data sheet, in a Table called Tests, and are made up. Use 28-day results only.',
      rows(5, [['Age (days)', 28], ['Required (MPa)', 30], [_], ['Site', 'Tests', 'Average (MPa)', 'Lowest (MPa)', 'Below required', '% below'], ['Ongwediva'], ['Oshakati'], ['Ondangwa'], ['Eenhana'], ['All sites']]),
      [('Number of tests', 'B9:B12', '=COUNTIFS(Tests[Site],$A9,Tests[Age],$B$5)', {}), ('Average strength', 'C9:C12', '=AVERAGEIFS(Tests[Strength],Tests[Site],$A9,Tests[Age],$B$5)', {}), ('Lowest strength', 'D9:D12', '=MINIFS(Tests[Strength],Tests[Site],$A9,Tests[Age],$B$5)', {}), ('Results below required', 'E9:E12', '=COUNTIFS(Tests[Site],$A9,Tests[Age],$B$5,Tests[Strength],"<"&$B$6)', {}), ('Share below required', 'F9:F12', '=E9/B9', {}), ('Total tests, all sites', 'B13', '=SUM(B9:B12)', {})],
      panel='H', fmt={'C9:D12': '0.0', 'F9:F12': '0%'}, manual=['Build a PivotTable: Site in rows, Age in columns, average Strength', 'The PivotTable agrees with your formulas']),
])
norris = '.1 .2 338.8 337.4 118.1 118.2 888 884.6 9.2 10.1 228.1 226.5 668.5 666.3 998.5 996.3 449.1 448.6 778.9 777 559.2 558.2 .3 .4 .1 .6 778.1 775.5 668.8 666.9 339.3 338 448.9 447.5 10.8 11.6 557.7 556 228.3 228.1 998 995.8 888.8 887.6 119.6 120.2 .3 .3 .6 .3 557.6 556.8 339.3 339.1 888 887.2 998.5 999 778.9 779 10.2 11.1 117.6 118.3 228.9 229.2 668.4 669.1 449.2 448.9 .2 .5'.split()
nor = [[float(norris[i + 1]), float(norris[i])] for i in range(0, 72, 2)]
BOOK[7] = ('07-statistics', 'Find the signal in test results', [
    P('Soil density', 'Compaction tests on a road layer', 'Made-up field densities. Report the scatter, the 95% confidence interval of the mean and the chance of a result below the specification.',
      rows(5, [['Density (kg/m³)', _, 'Result', 'Value'], [2065, _, 'Count, n'], [2042, _, 'Mean'], [2088, _, 'Standard deviation'], [2051, _, 'Coefficient of variation'], [2073, _, '± 95% confidence of the mean'], [2036, _, 'Specification', 2030], [2059, _, 'P(result below specification)'], [2080], [2047], [2070]]),
      [('Count', 'D6', '=COUNT(A6:A15)', {}), ('Mean', 'D7', '=AVERAGE(A6:A15)', {}), ('Sample standard deviation', 'D8', '=STDEV.S(A6:A15)', {}), ('Coefficient of variation', 'D9', '=D8/D7', {}), ('CONFIDENCE.T(0.05, s, n)', 'D10', '=CONFIDENCE.T(0.05,D8,D6)', {}), ('NORM.DIST probability', 'D12', '=NORM.DIST(D11,D7,D8,TRUE)', {})],
      fmt={'D7:D8': '0.0', 'D9': '0.0%', 'D10': '0.0', 'D12': '0.0%'}),
    P('NIST check', 'Verify Excel against certified values', 'The Norris data set from the NIST Statistical Reference Datasets. y is the ozone-monitor reading, x the customer’s. Certified values are in column F.',
      {**rows(5, [['x', 'y', _, 'Quantity', 'Yours', 'Certified'], *nor]), 'D6': 'Slope', 'D7': 'Intercept', 'D8': 'R²', 'D9': 'Std error of slope', 'D10': 'Std error of y', 'D11': 'Largest residual (absolute)', 'F6': 1.00211681802045, 'F7': -.262323073774029, 'F8': .999993745883712, 'F9': .429796848199937e-3, 'F10': .884796396144373},
      [('Slope', 'E6', '=SLOPE(B6:B41,A6:A41)', {}), ('Intercept', 'E7', '=INTERCEPT(B6:B41,A6:A41)', {}), ('R²', 'E8', '=RSQ(B6:B41,A6:A41)', {}), ('INDEX(LINEST(…,TRUE,TRUE), 2, 1)', 'E9', '=INDEX(LINEST(B6:B41,A6:A41,TRUE,TRUE),2,1)', {}), ('INDEX(LINEST(…,TRUE,TRUE), 3, 2)', 'E10', '=INDEX(LINEST(B6:B41,A6:A41,TRUE,TRUE),3,2)', {}), ('Largest |y − (m x + c)|', 'E11', '=MAX(ABS(B6:B41-(E6*A6:A41+E7)))', {'arr': 1})],
      panel='H', fmt={'E6:F11': '0.00000000'}),
    P('Pump fit', 'Fit a quadratic pump curve', 'Fit H = c₂Q² + c₁Q + c₀ with one LINEST formula in E6. It spills across to G6, highest power first.',
      rows(5, [['Q (L/s)', 'H (m)', 'H fitted', _, 'c₂', 'c₁', 'c₀'], [0, 48.2], [5, 47.6], [10, 45.9], [15, 42.7], [20, 38.8], [25, 33.4], [30, 27.1]]),
      [('Coefficients with LINEST(y, x^{1,2})', 'E6:G6', '=LINEST(B6:B12,A6:A12^{1,2})', {'spill': 1}), ('Fitted head', 'C6:C12', '=$E$6*A6^2+$F$6*A6+$G$6', {})], panel='I', fmt={'E6:G6': '0.00000', 'C6:C12': '0.00'}),
])
BOOK[8] = ('08-economics', 'Decide which project pays', [
    P('Loan', 'Repayment schedule for a compressor', 'Fill the first year of the schedule. The payment stays the same, but the split between interest and capital changes.',
      rows(5, [['Loan (N$)', 260000], ['Interest per year', .115], ['Term (years)', 4], ['Monthly payment (N$)'], [_], ['Month', 'Opening balance', 'Interest', 'Capital', 'Closing balance'], *[[m] for m in range(1, 13)]]),
      [('Payment as a positive amount', 'B8', '=-PMT(B6/12,B7*12,B5)', {}), ('Opening balance, month 1', 'B11', '=B5', {}), ('Opening balance, months 2 to 12', 'B12:B22', '=E11', {}), ('Interest on the opening balance', 'C11:C22', '=B11*$B$6/12', {}), ('Capital = payment − interest', 'D11:D22', '=$B$8-C11', {}), ('Closing balance', 'E11:E22', '=B11-D11', {})], panel='G', fmt={'B8': '#,##0.00', 'B11:E22': '#,##0.00', 'B6': '0.0%'}),
    P('Compare', 'Three ways to light a campus road', 'Illustrative costs in N$. All costs are negative. The option with the highest NPV (least negative) is cheapest over 8 years.',
      rows(5, [['Discount rate', .1], [_], ['Year', 'Grid, sodium', 'Grid, LED', 'Solar LED'], [0, -310000, -390000, -560000], *[[y, -92000, -47000, -11000 - (95000 if y == 5 else 0)] for y in range(1, 9)], [_], ['NPV'], ['Rank (1 = best)'], ['IRR of LED over sodium']]),
      [('NPV of each option', 'B18:D18', '=B8+NPV($B$5,B9:B16)', {}), ('Rank with RANK.EQ', 'B19:D19', '=RANK.EQ(B18,$B$18:$D$18)', {}), ('IRR of the difference, LED − sodium', 'B20', '=IRR(C8:C16-B8:B16)', {'arr': 1})], fmt={'B8:D18': '#,##0', 'B20': '0.0%', 'B5': '0%'}),
    P('Depreciation', 'Depreciate an excavator', 'Fill all three methods over 6 years. DB rounds its rate to three decimals, so its total can differ slightly.',
      rows(5, [['Cost (N$)', 1850000], ['Salvage (N$)', 250000], ['Life (years)', 6], [_], ['Year', 'Straight line', 'Sum of digits', 'Reducing balance'], *[[y] for y in range(1, 7)], ['Total']]),
      [('SLN', 'B10:B15', '=SLN($B$5,$B$6,$B$7)', {}), ('SYD', 'C10:C15', '=SYD($B$5,$B$6,$B$7,A10)', {}), ('DB', 'D10:D15', '=DB($B$5,$B$6,$B$7,A10)', {}), ('Totals', 'B16:D16', '=SUM(B10:B15)', {})], fmt={'B10:D16': '#,##0'}),
])
V = 50; r0 = (V / (2 * math.pi)) ** (1 / 3)
colebrook = lambda c: f'(-2*LOG10($B$6/3.7+2.51/($A{{r}}*SQRT({c}))))^-2'
BOOK[9] = ('09-goal-seek-and-solver', 'Solve equations you cannot rearrange', [
    P('Normal depth', 'Normal depth in a trapezoidal channel', 'Side slopes are 1 vertical to z horizontal. Set up the formulas, then use Goal Seek to bring the scaled residual B16 to 0 by changing B10.',
      rows(5, [['Design flow, Q (m³/s)', 6], ['Bed width, b (m)', 2], ['Side slope, z', 1.5], ['Slope, S', .0015], ['Manning n', .025], ['Depth, y (m): your guess', 1], ['Area, A (m²)'], ['Wetted perimeter, P (m)'], ['Hydraulic radius, R (m)'], ['Calculated Q (m³/s)'], ['Froude number'], ['Residual × 1000']]),
      [('A = (b + z y) y', 'B11', '=(B6+B7*B10)*B10', {}), ('P = b + 2y√(1 + z²)', 'B12', '=B6+2*B10*SQRT(1+B7^2)', {}), ('R = A ÷ P', 'B13', '=B11/B12', {}), ('Manning flow', 'B14', '=B11*B13^(2/3)*SQRT(B8)/B9', {}), ('Fr = V ÷ √(g A ÷ top width)', 'B15', '=(B14/B11)/SQRT(9.81*B11/(B6+2*B7*B10))', {}), ('Residual × 1000', 'B16', '=(B14-B5)*1000', {}), ('Goal Seek: depth found', 'B10', _, {'custom': 'IF(OR(B14="",B16=""),"○ To do",IF(AND(ABS(B14-B5)<0.005,B14>0),"✔ Correct","✘ Not yet"))', 'goal': ('B16', 0, 'B10')})],
      fmt={'B10:B16': '0.0000', 'B8': '0.0000'}),
    P('Colebrook', 'Friction factors by iteration', 'Start with f = 0.02 in column B. Each column to the right improves it. One formula fills C9:G13.',
      rows(5, [[_], ['Relative roughness, ε/D', .0004], [_], ['Reynolds number', 'Start', 'Step 1', 'Step 2', 'Step 3', 'Step 4', 'Step 5'], [10000, .02], [50000, .02], [200000, .02], [1000000, .02], [10000000, .02]]),
      [('Colebrook, filled across and down', 'C9:G13', '=(-2*LOG10($B$6/3.7+2.51/($A9*SQRT(B9))))^-2', {})], panel='I', fmt={'B9:G13': '0.000000', 'A9:A13': '#,##0'}),
    P('Solver tank', 'Least steel for a closed cylindrical tank', 'Set up volume and area, then use Solver: minimise B10 by changing B6:B7, subject to B9 = B5. Try two starting points.',
      rows(5, [['Required volume (m³)', V], ['Radius, r (m): Solver changes this', 1.5], ['Height, h (m): Solver changes this', 5], [_], ['Volume (m³)'], ['Surface area (m²)'], ['Ratio h ÷ (2r)']]),
      [('Volume = πr²h', 'B9', '=PI()*B6^2*B7', {}), ('Area = 2πr² + 2πrh', 'B10', '=2*PI()*B6^2+2*PI()*B6*B7', {}), ('Height ÷ diameter', 'B11', '=B7/(2*B6)', {}), ('Solver: volume met with the least area', 'B6:B7', _, {'custom': 'IF(OR(B9="",B10=""),"○ To do",IF(AND(ABS(B9-B5)<0.05,B10<=3*(2*PI())^(1/3)*B5^(2/3)*1.001),"✔ Correct","✘ Not yet"))', 'set': {'B6': r0, 'B7': 2 * r0}})], fmt={'B6:B11': '0.000'}),
])
BOOK[10] = ('10-matrices', 'Solve many equations at once', [
    P('Circuit', 'Four-mesh resistor network', 'Solve A·I = V with one formula in G6. Then multiply back, and find the power delivered by the sources, ΣV·I.',
      rows(5, [['I₁', 'I₂', 'I₃', 'I₄', 'V (V)', _, 'I (A)', 'Check A·I'], [15, -5, 0, 0, 48], [-5, 20, -8, 0, 0], [0, -8, 18, -6, 0], [0, 0, -6, 14, -12], [_], ['Determinant'], ['Source power (W)']]),
      [('Currents with MMULT and MINVERSE', 'G6:G9', '=MMULT(MINVERSE(A6:D9),E6:E9)', {'spill': 1}), ('Check: A × I', 'H6:H9', '=MMULT(A6:D9,G6:G9)', {'spill': 1}), ('Determinant', 'B11', '=MDETERM(A6:D9)', {}), ('Power = SUMPRODUCT(V, I)', 'B12', '=SUMPRODUCT(E6:E9,G6:G9)', {})], panel='J', fmt={'G6:G9': '0.0000', 'H6:H9': '0.00', 'B11:B12': '0.00'}),
    P('Truss joint', 'Equilibrium of a loaded pin', 'Three members meet at a pin. F₁ is known. Resolve horizontally and vertically, then solve for F₂ and F₃. Angles are anticlockwise from the x-axis, tension is positive.',
      rows(5, [['Load W, downwards (kN)', 45], ['F₁ (kN)', -30], ['Angle of F₁ (°)', 0], ['Angle of F₂ (°)', 60], ['Angle of F₃ (°)', 135], [_], ['Equation', 'F₂', 'F₃', 'Right side'], ['ΣFx = 0'], ['ΣFy = 0'], [_], ['F₂ (kN)'], ['F₃ (kN)']]),
      [('Coefficients in ΣFx', 'B12', '=COS(RADIANS(B8))', {}), ('…', 'C12', '=COS(RADIANS(B9))', {}), ('Coefficients in ΣFy', 'B13', '=SIN(RADIANS(B8))', {}), ('…', 'C13', '=SIN(RADIANS(B9))', {}), ('Right side = −F₁ cos θ₁', 'D12', '=-B6*COS(RADIANS(B7))', {}), ('Right side = W − F₁ sin θ₁', 'D13', '=B5-B6*SIN(RADIANS(B7))', {}), ('Both forces', 'B15:B16', '=MMULT(MINVERSE(B12:C13),D12:D13)', {'spill': 1})], fmt={'B12:D13': '0.0000', 'B15:B16': '0.00'}),
    P('Blend', 'Blend three aggregates', 'The blend must have 40% passing 4.75 mm and 12% passing 0.3 mm, and the fractions must add up to 1. Find the fractions.',
      rows(5, [['Equation', 'Stone', 'Sand', 'Fines', 'Target', _, 'Fraction'], ['Passing 4.75 mm', .05, .95, 1, .40], ['Passing 0.3 mm', .01, .20, .80, .12], ['Sum of fractions', 1, 1, 1, 1], [_], ['All fractions between 0 and 1?']]),
      [('Fractions of stone, sand and fines', 'G6:G8', '=MMULT(MINVERSE(B6:D8),E6:E8)', {'spill': 1}), ('"Yes" or "No"', 'B10', '=IF(AND(G6:G8>=0,G6:G8<=1),"Yes","No")', {'arr': 1})], panel='I', fmt={'G6:G8': '0.0%'}),
])
BOOK[11] = ('11-numerical-methods', 'Integrate, find roots and march through time', [
    P('Newton', 'Compressibility by Newton–Raphson', 'Van der Waals for CO₂: f(V) = (P + a/V²)(V − b) − RT. Start from the ideal gas volume, V = RT ÷ P, in L/mol.',
      rows(5, [['P (atm)', 30], ['T (K)', 320], ['R (L·atm/(mol·K))', .082057], ['a (L²·atm/mol²)', 3.592], ['b (L/mol)', .04267], [_], ['Step', 'V (L/mol)', 'f(V)', "f′(V)"], [0], [1], [2], [3], [4], [5]]),
      [('Start: V = RT ÷ P', 'B12', '=B7*B6/B5', {}), ('f(V)', 'C12:C17', '=($B$5+$B$8/B12^2)*(B12-$B$9)-$B$7*$B$6', {'abs': 1e-9}), ('f′(V) = P − a/V² + 2ab/V³', 'D12:D17', '=$B$5-$B$8/B12^2+2*$B$8*$B$9/B12^3', {}), ('Next V', 'B13:B17', '=B12-C12/D12', {})], fmt={'B12:B17': '0.000000', 'C12:C17': '0.00E+00', 'D12:D17': '0.000'}),
    P('Integration', 'Earthworks volume from cross-sections', 'Cross-section areas every 20 m along a road. Compare the trapezoidal rule with Simpson’s rule: h/3 × (first + 4 × odd + 2 × even + last).',
      rows(5, [['Station (m)', 'Area (m²)', 'Simpson factor'], *[[20 * i, a] for i, a in enumerate([12.4, 18.9, 27.3, 33.8, 36.1, 31.7, 22.6, 14.2, 8.5])], [_], ['Trapezoidal (m³)'], ['Simpson (m³)'], ['Difference (%)']]),
      [('Trapezoidal volume', 'B16', '=SUMPRODUCT((A7:A14-A6:A13)*(B7:B14+B6:B13))/2', {}), ('Factors 1, 4, 2, 4 … 1, typed or by formula', 'C6:C14', '=IF(OR(ROW()=6,ROW()=14),1,IF(MOD(ROW(),2)=1,4,2))', {'typed': 1}), ('Simpson volume', 'B17', '=(A7-A6)/3*SUMPRODUCT(B6:B14,C6:C14)', {}), ('Difference in %, relative to Simpson', 'B18', '=(B16-B17)/B17*100', {})], fmt={'B16:B17': '0.0', 'B18': '0.00'}),
    P('RK4', 'Cooling with Euler and Runge–Kutta', 'dT/dt = −k(T − Tₐ). Fill Euler, the four slopes and RK4, then compare both with the exact solution.',
      rows(5, [['k (1/h)', .4], ['Air, Tₐ (°C)', 28], ['Step, Δt (h)', 1], [_], ['Time (h)', 'Euler', 'RK4', 'k₁', 'k₂', 'k₃', 'k₄', 'Exact'], [0, 85, 85], *[[t] for t in range(1, 9)]]),
      [('Euler', 'B11:B18', '=B10-$B$5*(B10-$B$6)*$B$7', {}), ('k₁', 'D10:D18', '=-$B$5*(C10-$B$6)', {}), ('k₂', 'E10:E18', '=-$B$5*(C10+D10*$B$7/2-$B$6)', {}), ('k₃', 'F10:F18', '=-$B$5*(C10+E10*$B$7/2-$B$6)', {}), ('k₄', 'G10:G18', '=-$B$5*(C10+F10*$B$7-$B$6)', {}), ('RK4', 'C11:C18', '=C10+(D10+2*E10+2*F10+G10)*$B$7/6', {}), ('Exact', 'H10:H18', '=$B$6+($B$10-$B$6)*EXP(-$B$5*A10)', {})], panel='J', fmt={'B10:H18': '0.000'}),
])
BOOK[12] = ('12-tools-and-audit', 'Build tools others can trust', [
    P('LET', 'One readable formula per result', 'Use LET (Microsoft 365 or Excel 2021 or later) so that each formula names its steps. Column buckling: Pcr = π²EI ÷ (KL)².',
      rows(5, [['E (GPa)', 200], ['Outer diameter (mm)', 114], ['Wall thickness (mm)', 5], ['Length, L (m)', 4.2], ['Effective length factor, K', 1], ['Yield stress (MPa)', 275], [_], ['Second moment, I (mm⁴)'], ['Buckling load (kN)'], ['Yield load (kN)'], ['Governing mode']]),
      [('I = π(D⁴ − d⁴)/64', 'B12', '=LET(D,B6,di,D-2*B7,PI()*(D^4-di^4)/64)', {}), ('Euler buckling load', 'B13', '=LET(EI,B5*1000*B12,Le,B9*B8*1000,PI()^2*EI/Le^2/1000)', {}), ('Yield load = area × yield stress', 'B14', '=LET(D,B6,di,D-2*B7,area,PI()*(D^2-di^2)/4,area*B10/1000)', {}), ('"Buckling" or "Yield"', 'B15', '=IF(B13<B14,"Buckling","Yield")', {})], fmt={'B12': '#,##0', 'B13:B14': '0.0'}, manual=['Turn the buckling formula into a named LAMBDA called PCR', 'Restrict K to a list: 0.5, 0.7, 1, 2']),
    P('Audit', 'Fix the seven faults', 'A colleague designed this rising main. Column B holds their results and column D the formulas they used. Every one contains a fault. Write correct formulas in column E. Water: ρ = 1000 kg/m³, g = 9.81 m/s².',
      rows(5, [['Input', 'Value', 'Unit'], ['Flow', 22, 'L/s'], ['Diameter', 150, 'mm'], ['Length', 850, 'm'], ['Friction factor', .019, '–'], ['Static lift', 31, 'm'], ['Efficiency', .7, '–'], ['Hours per day', 10, 'h'], ['Tariff', 2.1, 'N$/kWh'], [_],
               ['Step', 'Their value', 'Unit', 'Their formula', 'Your formula'], ['Area', 17671.4587, 'm²', 'PI()*B7^2/4'], ['Velocity', 1244.946, 'm/s', 'B6/(PI()*0.15^2/4)'], ['Friction loss', 818.58, 'm', 'B9*B8/(B7/1000)*1.245^2/2*9.81'], ['Total head', 31, 'm', 'SUM(B10)'], ['Power', 4.683, 'kW', '9.81*(B6/1000)*B10*B11'], ['Energy per year', 15000, 'kWh', 'ROUND(4.683,0)*B12*300'], ['Cost per year', 31500, 'N$', 'B21*2.1']]),
      [('Area: unit fault', 'E16', '=PI()*(B7/1000)^2/4', {}), ('Velocity: unit fault and a typed diameter', 'E17', '=B6/1000/E16', {}), ('Friction loss: missing brackets', 'E18', '=B9*B8/(B7/1000)*E17^2/(2*9.81)', {}), ('Total head: friction left out', 'E19', '=B10+E18', {}), ('Power: wrong head, efficiency on the wrong side', 'E20', '=9.81*(B6/1000)*E19/B11', {}), ('Energy for 365 days, without early rounding', 'E21', '=E20*B12*365', {}), ('Cost: typed tariff', 'E22', '=E21*B13', {})], panel='G', widths={'D': 34, 'E': 16}, fmt={'E16': '0.0000', 'E17:E20': '0.000', 'E21:E22': '#,##0'}),
])

# ---------------------------------------------------------------- building
w32.gencache.EnsureModule('{00020813-0000-0000-C000-000000000046}', 0, 1, 9)  # early binding, needed for After=
xl = w32.gencache.EnsureDispatch(w32.DispatchEx('Excel.Application')._oleobj_)
xl.Visible = False; xl.DisplayAlerts = False; xl.ScreenUpdating = False
problems, compared = [], 0


def cellset(a):
    m = re.match(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$', a); c = lambda s: ord(s) - 64
    a1, r1, a2, r2 = m[1], int(m[2]), m[3] or m[1], int(m[4] or m[2])
    return [f'{chr(64 + j)}{i}' for i in range(r1, r2 + 1) for j in range(c(a1), c(a2) + 1)]


def base(ws, title, task, width):
    ws.Cells.Font.Name = 'Arial'; ws.Cells.Font.Size = 10; ws.Cells.Font.Color = INK
    ws.Range('A1').Value = title; ws.Range('A2').Value = task
    b = ws.Range(ws.Cells(1, 1), ws.Cells(1, width)); b.Interior.Color = SUN; b.Font.Size = 15; b.Font.Bold = True; b.RowHeight = 32; b.VerticalAlignment = -4108
    t = ws.Range(ws.Cells(2, 1), ws.Cells(2, width)); t.MergeCells = True; t.WrapText = True; t.VerticalAlignment = -4160; ws.Rows(2).RowHeight = 34
    ws.Activate(); xl.ActiveWindow.DisplayGridlines = False; xl.ActiveWindow.Zoom = 110


def look(rng, fill=None, bold=False):
    rng.Borders.LineStyle = 1; rng.Borders.Color = LINE
    if fill is not None: rng.Interior.Color = fill
    if bold: rng.Font.Bold = True


def put(ws, cells):
    for a, v in cells.items(): ws.Range(a).Value = ("'" + v) if isinstance(v, str) else v


def scatter(ws, box, series, xt, yt, title=None, line_type=False):
    co = ws.ChartObjects().Add(*box); ch = co.Chart
    ch.ChartType = 65 if line_type else -4169
    while ch.SeriesCollection().Count: ch.SeriesCollection(1).Delete()
    for name, x, y, color, style in series:
        s = ch.SeriesCollection().NewSeries(); s.Name = name; s.XValues = ws.Range(x); s.Values = ws.Range(y)
        if not line_type: s.ChartType = 73 if style == 'line' else 74 if style == 'both' else -4169
        if style != 'dots': s.Format.Line.ForeColor.RGB = color; s.Format.Line.Weight = 2.5
        if style != 'line': s.MarkerStyle = 8; s.MarkerSize = 9; s.MarkerBackgroundColor = color; s.MarkerForegroundColor = color
    ch.HasLegend = len(series) > 1
    if ch.HasLegend: ch.Legend.Position = -4107; ch.Legend.Font.Size = 12
    ch.HasTitle = bool(title)
    if title: ch.ChartTitle.Text = title; ch.ChartTitle.Font.Size = 14
    for i, t in ((1, xt), (2, yt)):
        ax = ch.Axes(i); ax.HasTitle = True; ax.AxisTitle.Text = t; ax.AxisTitle.Font.Size = 12; ax.TickLabels.Font.Size = 11
        if i == 2: ax.TickLabels.NumberFormat = '0'; ax.MajorGridlines.Format.Line.ForeColor.RGB = LINE
    ch.ChartArea.Font.Name = 'Arial'; ch.ChartArea.Font.Color = INK; ch.ChartArea.Format.Line.Visible = False
    return ch


def example(wb, lab):
    """A lesson lab, solved in real Excel, with the formulas written out beside it."""
    ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); ws.Name = 'Lab ' + lab['id']
    ws.Cells.Font.Name = 'Arial'; ws.Cells.Font.Size = 10; ws.Cells.Font.Color = INK
    ws.Activate(); xl.ActiveWindow.DisplayGridlines = False; xl.ActiveWindow.Zoom = 110
    put(ws, lab['cells']); used = [a for a in lab['cells']]
    for a in used: look(ws.Range(a))
    n = max(ord(a[0]) - 64 for t in lab['targets'] for a in cellset(t.get('spill') or t.get('fill') or t['cell'])); n = max(n, *(ord(a[0]) - 64 for a in used)) + 2
    ws.Columns(1).ColumnWidth = 32
    for j in range(2, n): ws.Columns(j).ColumnWidth = 17
    ws.Columns(n).ColumnWidth = 40; ws.Columns(n + 1).ColumnWidth = 78
    ws.Cells(1, n).Value = 'Step'; ws.Cells(1, n + 1).Value = 'Formula'; look(ws.Range(ws.Cells(1, n), ws.Cells(1, n + 1)), SUN, True)
    for t in lab['targets']:
        z = t.get('fill') or t['cell']
        if t.get('spill'): ws.Range(t['cell']).Formula2 = t['f']
        else: ws.Range(z).Formula2 = t['f']
        look(ws.Range(t.get('spill') or z), PALE)
    for i, t in enumerate(lab['targets']):
        ws.Cells(2 + i, n).Value = f"{t.get('spill') or t.get('fill') or t['cell']}: {t['ask']}"; ws.Cells(2 + i, n + 1).Formula2 = f"=FORMULATEXT({t['cell']})"
        look(ws.Range(ws.Cells(2 + i, n), ws.Cells(2 + i, n + 1)))
        ws.Cells(2 + i, n).WrapText = True; ws.Cells(2 + i, n + 1).WrapText = True; ws.Cells(2 + i, n + 1).Font.Name = 'Consolas'


def practice(wb, p, idx, solved):
    ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); ws.Name = p.name
    pc = ord(p.panel) - 64
    base(ws, p.title, p.task, max(pc + 1, 7))
    ws.Columns(1).ColumnWidth = 36
    for j in range(2, pc): ws.Columns(j).ColumnWidth = 17
    for c, w in (p.widths or {}).items(): ws.Columns(c).ColumnWidth = w
    ws.Columns(pc - 1).ColumnWidth = 3 if chr(63 + pc) + '5' not in p.cells and not any(chr(63 + pc) == a[0] for a in p.cells) else 17
    put(ws, p.cells)
    ansc = {a for _, r, f, o in p.ans for a in cellset(r)}
    for a, v in p.cells.items():
        look(ws.Range(a), INPUT if isinstance(v, (int, float)) and a not in ansc else None)
    heads = [r for r in {int(re.sub(r'\D', '', a)) for a in p.cells} if sum(isinstance(v, str) for a, v in p.cells.items() if int(re.sub(r'\D', '', a)) == r) >= 3 and not any(isinstance(v, (int, float)) for a, v in p.cells.items() if int(re.sub(r'\D', '', a)) == r)]
    for a in p.cells:
        if int(re.sub(r'\D', '', a)) in heads: look(ws.Range(a), rgb('E9E9E9'), True)
    for f, n in (p.fmt or {}).items(): ws.Range(f).NumberFormat = n
    # hidden key: a live copy that reads the same inputs
    key = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); key.Name = f'K{idx}'
    for a in p.cells: key.Range(a).Formula2 = f"='{p.name}'!{a}"
    for _t, r, f, o in p.ans:
        if f: (key.Range(r.split(':')[0]) if o.get('spill') else key.Range(r)).Formula2 = f
    # task panel
    L = p.panel; M = chr(ord(L) + 1)
    ws.Columns(L).ColumnWidth = 46; ws.Columns(M).ColumnWidth = 34
    ws.Range(f'{L}5').Value = 'Task'; ws.Range(f'{M}5').Value = 'Check'; look(ws.Range(f'{L}5:{M}5'), SUN, True)
    for i, (t, r, f, o) in enumerate(p.ans):
        look(ws.Range(r), PALE); first = r.split(':')[0]; k = f"'K{idx}'!{r}"
        ws.Range(f'{L}{6 + i}').Value = f'{r}: {t}' if t != '…' else f'{r}: as above'
        if o.get('custom'): chk = '=IFERROR(' + o['custom'] + ',"✘ Not yet")'
        else:
            bad = f'SUMPRODUCT(--(ABS({r}-{k})>0.001*ABS({k})+{o.get("abs", 1e-9)}))' if not isinstance(key.Range(first).Value, str) else f'SUMPRODUCT(--({r}<>{k}))'
            live = 'TRUE' if o.get('typed') else f'ISFORMULA({first})'
            chk = f'=IF(COUNTA({r})=0,"○ To do",IF(COUNTA({r})<ROWS({r})*COLUMNS({r}),"… Fill the whole range",IFERROR(IF({bad}>0,"✘ Not yet",IF({live},"✔ Correct","△ Right value: now use a formula")),"✘ Not yet")))'
        ws.Range(f'{M}{6 + i}').Formula2 = chk; look(ws.Range(f'{L}{6 + i}:{M}{6 + i}'))
        ws.Range(f'{L}{6 + i}').WrapText = True
    end = 6 + len(p.ans)
    rng = ws.Range(f'{M}6:{M}{end - 1}'); rng.Font.Bold = True
    for sym, col in (('✔', '3F6B1F'), ('✘', 'DA291C'), ('△', '9A6700')):
        fc = rng.FormatConditions.Add(2, 0, f'=LEFT({M}6,1)="{sym}"'); fc.Font.Color = rgb(col)
    if p.manual:
        ws.Range(f'{L}{end + 1}').Value = 'Check these yourself'; look(ws.Range(f'{L}{end + 1}:{M}{end + 1}'), rgb('E9E9E9'), True)
        for i, m in enumerate(p.manual): ws.Range(f'{L}{end + 2 + i}').Value = '□ ' + m; ws.Range(f'{L}{end + 2 + i}').WrapText = True
    if solved:
        for _t, r, f, o in p.ans:
            if f: (ws.Range(first := r.split(':')[0]) if o.get('spill') else ws.Range(r)).Formula2 = f
        for _t, r, f, o in p.ans:
            for a, v in (o.get('set') or {}).items(): ws.Range(a).Value = v
            if o.get('goal'):
                s, target, by = o['goal']
                for _i in range(3): ws.Range(s).GoalSeek(target, ws.Range(by))
    ws.Activate(); ws.Range('A1').Select()
    return f"'{p.name}'!{M}6:{M}{end - 1}", len(p.ans)


def data_sheet(wb):
    ws = wb.Worksheets.Add(After=wb.Worksheets(1)); ws.Name = 'Data'
    ws.Range('A1:F1').Value = (('ID', 'Site', 'Age', 'Class', 'Strength', 'Slump'),); ws.Range(f'A2:F{len(tests) + 1}').NumberFormat = 'General'
    ws.Range(f'D2:D{len(tests) + 1}').NumberFormat = '@'; ws.Range(f'A2:F{len(tests) + 1}').Value = tuple(map(tuple, tests))
    lo = ws.ListObjects.Add(1, ws.Range(f'A1:F{len(tests) + 1}'), None, 1); lo.Name = 'Tests'; lo.TableStyle = 'TableStyleLight1'
    ws.Cells.Font.Name = 'Arial'; ws.Cells.Font.Size = 10; ws.Range('H1').Value = 'Made-up records for practice'


def sensitivity(wb):
    """A live two-way Data Table for lesson 8."""
    ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); ws.Name = 'Sensitivity'
    base(ws, 'Which assumption matters most?', 'NPV of a solar pump over 15 years, for several discount rates and yearly savings. The amounts are illustrative. Change the grey cells, then look at how Excel built the table: Data > What-If Analysis > Data Table.', 7)
    put(ws, rows(5, [['Extra cost today (N$)', 185000], ['Saving per year (N$)', 30000], ['Discount rate', .1], ['Life (years)', 15], ['NPV (N$)'], [_], ['Rate down, saving across', 20000, 25000, 30000, 35000, 40000], *[[r] for r in (.06, .08, .1, .12, .14, .16)]]))
    ws.Range('B9').Formula = '=-B5-PV(B7,B8,B6)'; ws.Range('A11').Formula = '=B9'; ws.Range('A11').NumberFormat = '"Rate (down) and saving (across)"'
    ws.Range('A11:F17').Table(ws.Range('B6'), ws.Range('B7'))
    ws.Columns(1).ColumnWidth = 36
    for j in range(2, 8): ws.Columns(j).ColumnWidth = 17
    look(ws.Range('A5:B9')); look(ws.Range('A11:F17')); look(ws.Range('B5:B8'), INPUT); look(ws.Range('B11:F11'), INPUT, True); look(ws.Range('A12:A17'), INPUT, True); look(ws.Range('B9'), None, True)
    ws.Range('B5:B6').NumberFormat = ws.Range('B9').NumberFormat = ws.Range('B11:F17').NumberFormat = '#,##0'; ws.Range('B7').NumberFormat = ws.Range('A12:A17').NumberFormat = '0%'
    for op_, col in ((5, '3F6B1F'), (6, 'DA291C')): ws.Range('B12:F17').FormatConditions.Add(1, op_, '=0').Font.Color = rgb(col)
    ws.Range('A19').Value = 'Green: solar is cheaper. Red: diesel is cheaper.'; ws.Activate(); ws.Range('A1').Select()
    xl.Calculate()
    want = -185000 + 30000 * (1 - 1.1 ** -15) / .1
    if abs(ws.Range('D14').Value - want) > .01: problems.append(f'sensitivity table: {ws.Range("D14").Value} should be {want}')


def figures(wb, n):
    """Charts for the solution files, also exported as pictures for the website."""
    done = []
    if n == 5:
        ws = wb.Worksheets('Pump curve'); 
        ch = scatter(ws, (20, 360, 620, 340), [('Pump', 'A13:A19', 'B13:B19', RED, 'line'), ('System', 'A13:A19', 'C13:C19', GREY, 'line'), ('Operating point', 'B9', 'B10', SUN, 'dots')], 'Flow, Q (L/s)', 'Head, H (m)'); ch.SeriesCollection(3).MarkerSize = 14; done.append((ch, 'pump-curve'))
        ws = wb.Worksheets('Tensile test')
        ch = scatter(ws, (20, 380, 620, 340), [('Test data', 'D11:D21', 'C11:C21', GREY, 'both'), ('Elastic points', 'D11:D15', 'C11:C15', RED, 'dots')], 'Strain (–)', 'Stress (MPa)')
        tl = ch.SeriesCollection(2).Trendlines().Add(-4132); tl.Format.Line.ForeColor.RGB = RED; tl.Forward = .0006; ch.Axes(1).MinimumScale = 0; ch.Axes(1).TickLabels.NumberFormat = '0.00'; done.append((ch, 'stress-strain'))
        ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); ws.Name = 'Line vs scatter'
        ws.Range('A1:B1').Value = (('Time (min)', 'Level (m)'),); ws.Range('A2:B8').Value = tuple((t, round(4 - .1 * t, 2)) for t in (0, 1, 2, 5, 10, 20, 30)); ws.Columns(1).ColumnWidth = 14
        a = scatter(ws, (180, 10, 400, 300), [('Level', 'A2:A8', 'B2:B8', RED, 'both')], 'Time (min)', 'Level (m)', 'Line chart: misleading', True)
        b = scatter(ws, (590, 10, 400, 300), [('Level', 'A2:A8', 'B2:B8', RED, 'both')], 'Time (min)', 'Level (m)', 'Scatter chart: correct')
        for c in (a, b): c.Axes(2).MinimumScale = 0; c.Axes(2).MaximumScale = 5
        done += [(a, '_line'), (b, '_scatter')]
    if n == 9:
        ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); ws.Name = 'Rating curve'
        ws.Range('A1:C1').Value = (('Depth (m)', 'Q (m³/s)', 'Design Q'),)
        for i in range(13): ws.Cells(2 + i, 1).Value = i * .15
        ws.Range('B2:B14').Formula2 = "=2.5*A2*(2.5*A2/(2.5+2*A2))^(2/3)*SQRT(0.001)/0.013"; ws.Range('C2:C14').Value = 4; ws.Range('E1').Value = 'Channel of lab 9.1'
        ch = scatter(ws, (260, 30, 620, 340), [('Channel capacity', 'A2:A14', 'B2:B14', RED, 'line'), ('Design flow, 4 m³/s', 'A2:A14', 'C2:C14', GREY, 'line')], 'Depth, y (m)', 'Flow, Q (m³/s)'); ch.Axes(1).MaximumScale = 1.8; ch.Axes(1).TickLabels.NumberFormat = '0.0'; done.append((ch, 'manning'))
    if n == 11:
        ws = wb.Worksheets('RK4'); ch = scatter(ws, (20, 340, 620, 340), [('Exact', 'A10:A18', 'H10:H18', GREY, 'line'), ('Euler', 'A10:A18', 'B10:B18', SUN, 'both'), ('RK4', 'A10:A18', 'C10:C18', RED, 'dots')], 'Time (h)', 'Temperature (°C)'); ch.Axes(2).MinimumScale = 20; done.append((ch, 'euler-rk4'))
    for ch, name in done:
        ch.Parent.Parent.Activate(); ch.Parent.Activate(); ch.Export(str(IMG / f'{name}.png'), 'PNG')


def start(wb, n, title, solved, checks):
    ws = wb.Worksheets(1); ws.Name = 'Start'
    ws.Cells.Font.Name = 'Arial'; ws.Cells.Font.Size = 11; ws.Cells.Font.Color = INK
    ws.Activate(); xl.ActiveWindow.DisplayGridlines = False
    ws.Columns(1).ColumnWidth = 4; ws.Columns(2).ColumnWidth = 30; ws.Columns(3).ColumnWidth = 78
    ws.Rows(1).RowHeight = 76
    ws.Shapes.AddPicture(str(IMG / 'unam-logo.png'), False, True, 430, 12, 165, 165 * 155 / 466)
    ws.Range('A2:C2').Interior.Color = SUN; ws.Rows(2).RowHeight = 40
    ws.Range('B2').Value = title; ws.Range('B2').Font.Size = 18; ws.Range('B2').Font.Bold = True; ws.Rows(2).VerticalAlignment = -4108
    ws.Range('B3').Value = f"JEDS Excel Skills Camp, {'lesson ' + str(n) if n else 'capstone' if n is None else 'for beginners'}{': solutions' if solved else ''}"; ws.Range('B3').Font.Color = GREY; ws.Range('B3').Font.Name = 'Palatino Linotype'; ws.Range('B3').Font.Italic = True; ws.Rows(3).RowHeight = 26
    info = [('Grey cells', 'Inputs. Change them whenever you like; the checks follow.', INPUT), ('Yellow cells', 'Your formulas go here.', PALE), ('✔ Correct', 'The value is right and comes from a formula.', None), ('△ Right value', 'Correct today, but typed in. Replace it with a formula.', None), ('✘ Not yet', 'Look at units, brackets and $ signs.', None)]
    for i, (a, b, c) in enumerate(info): ws.Range(f'B{5 + i}').Value = a; ws.Range(f'C{5 + i}').Value = b; look(ws.Range(f'B{5 + i}'), c, True); look(ws.Range(f'C{5 + i}'))
    if checks:
        ws.Range('B11').Value = 'Your score'; total = sum(k for _, k in checks)
        ws.Range('C11').Formula2 = '=' + '+'.join(f'COUNTIF({r},"✔*")' for r, _ in checks) + f'&" of {total} tasks correct"'
        look(ws.Range('B11:C11'), SUN, True); ws.Range('B11:C11').Font.Size = 14; ws.Rows(11).RowHeight = 28
    ws.Range('B13').Value = 'The “Lab” sheets show the lesson examples, solved. The sheets after them are for you.' if n else '' if n is None else 'Click the sheet names at the bottom of the window, from left to right: Shopping, Marks, Budget.'
    ws.Range('B14').Value = 'Teaching material. Check every value against the applicable code before using it in real design.'; ws.Range('B14').Font.Color = GREY


def finish(wb, path):
    for i in range(1, wb.Worksheets.Count + 1):
        s = wb.Worksheets(i)
        if re.fullmatch(r'K\d+', s.Name): s.Visible = 2
        else: s.PageSetup.Orientation = 2; s.PageSetup.Zoom = False; s.PageSetup.FitToPagesWide = 1; s.PageSetup.FitToPagesTall = False
    wb.Worksheets(1).Activate()
    for k, v in (('Author', 'JEDS Excel Skills Camp'), ('Last Author', 'JEDS Excel Skills Camp')):
        wb.BuiltinDocumentProperties(k).Value = v
    wb.RemovePersonalInformation = True
    xl.CalculateFull(); wb.SaveAs(str(path), 51); wb.Close(False)


try:
    engine = {(d['lab'], d['a']): d['v'] for d in LABS['dump']}
    for n, (file, title, sheets) in BOOK.items():
        if ONLY and n not in ONLY: continue
        for solved in (False, True):
            wb = xl.Workbooks.Add()
            while wb.Worksheets.Count > 1: wb.Worksheets(2).Delete()
            if n == 6: data_sheet(wb)
            for lab in [l for l in LABS['labs'] if l['id'].split('.')[0] == str(n)]:
                example(wb, lab)
                if solved:
                    ws = wb.Worksheets('Lab ' + lab['id'])
                    for (i, a), v in engine.items():
                        if i != lab['id']: continue
                        x = ws.Range(a).Value2; compared += 1
                        same = abs(x - v) <= 1e-7 * max(1, abs(v)) if isinstance(v, (int, float)) and isinstance(x, (int, float)) else x == v
                        if not same: problems.append(f'lab {i} {a}: engine {v} / Excel {x}')
            checks = [practice(wb, p, i + 1, solved) for i, p in enumerate(sheets)]
            if n == 8: sensitivity(wb)
            if solved: figures(wb, n)
            start(wb, n, title, solved, checks)
            xl.CalculateFull()
            for r, _k in checks:
                sh, rng = r.split('!'); vals = wb.Worksheets(sh.strip("'")).Range(rng).Value; vals = [v[0] for v in vals] if isinstance(vals, tuple) else [vals]
                for i, v in enumerate(vals):
                    if solved != str(v).startswith('✔') or (not solved and not str(v).startswith('○')): problems.append(f'{file} solved={solved} {r} task {i + 1}: {v}')
            for i in range(1, wb.Worksheets.Count + 1):
                ws = wb.Worksheets(i)
                if solved:
                    for row in (ws.UsedRange.Value2 if isinstance(ws.UsedRange.Value2, tuple) else ()):
                        for v in row:
                            if isinstance(v, int) and v < -2146820000: problems.append(f'{file} {ws.Name}: error value')
            finish(wb, (SOL / f'{file}-solutions.xlsx') if solved else (OUT / f'{file}.xlsx'))
        print('built', file, flush=True)
    if ONLY: raise SystemExit('\n'.join(problems) or 'done, 0 problems')
    # capstone template
    wb = xl.Workbooks.Add()
    while wb.Worksheets.Count > 1: wb.Worksheets(2).Delete()
    for name, title, task, cells in [
        ('Cover', 'Project details', 'Fill this in first. A calculation without an owner and a date cannot be checked.', rows(5, [['Item', 'Entry', 'Notes'], ['Project title'], ['Brief chosen'], ['Prepared by'], ['Date'], ['Revision'], ['Purpose of the calculation'], ['Codes and references used']])),
        ('Inputs', 'Inputs and assumptions', 'One value per row, with its unit and where it comes from. Mark guesses as guesses.', rows(5, [['Quantity', 'Symbol', 'Value', 'Unit', 'Source or reason'], *[[' '] for _i in range(12)]])),
        ('Calculations', 'Calculations', 'One step per row. Formulas only: every number comes from the Inputs sheet.', rows(5, [['Step', 'Symbol', 'Value', 'Unit', 'Equation'], *[[' '] for _i in range(18)]])),
        ('Results', 'Results and checks', 'State the answer in one sentence, then show the checks.', rows(5, [['Check', 'Value', 'Limit', 'Pass?', 'Comment'], *[[' '] for _i in range(8)]])),
        ('Audit', 'Audit by a classmate', 'Use the checklist from lesson 12 and record every finding, including the ones you fixed.', rows(5, [['Finding', 'Sheet and cell', 'Severity', 'Fixed?', 'Checked by'], *[[' '] for _i in range(10)]])),
        ('Marks', 'Marking guide', 'Enter the marks in column C.', {**rows(5, [['Criterion', 'Available', 'Awarded'], ['Correct method and results, checked by hand', 30], ['Clear layout: inputs, units, calculations, results', 20], ['Formulas survive a change of inputs', 20], ['Charts ready for a report', 15], ['Audit by a classmate, with fixes recorded', 15], ['Total']])})]:
        ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); ws.Name = name; base(ws, title, task, 5); put(ws, cells)
        w = max(ord(a[0]) - 64 for a in cells); last = max(int(re.sub(r'\D', '', a)) for a in cells)
        look(ws.Range(ws.Cells(5, 1), ws.Cells(last, w))); look(ws.Range(ws.Cells(5, 1), ws.Cells(5, w)), rgb('E9E9E9'), True)
        ws.Columns(1).ColumnWidth = 48
        for j in range(2, 6): ws.Columns(j).ColumnWidth = 24
        if name == 'Marks': ws.Range('B11').Formula = '=SUM(B6:B10)'; ws.Range('C11').Formula = '=SUM(C6:C10)'
        ws.Activate(); ws.Range('A1').Select()
    start(wb, None, 'Capstone project template', False, [])
    for r in range(5, 10): wb.Worksheets('Start').Range(f'B{r}:C{r}').Clear()
    wb.Worksheets('Start').Range('B5').Value = 'Work through the sheets from left to right. Add sheets for tables and charts as you need them.'
    finish(wb, OUT / 'capstone-template.xlsx')
finally:
    xl.Quit()
from PIL import Image
a, b = (Image.open(IMG / f).convert('RGB') for f in ('_line.png', '_scatter.png'))
both = Image.new('RGB', (a.width + b.width + 16, max(a.height, b.height)), 'white'); both.paste(a, (0, 0)); both.paste(b, (a.width + 16, 0)); both.save(IMG / 'line-vs-scatter.png')
for f in ('_line.png', '_scatter.png'): (IMG / f).unlink()
print(f'{compared} engine results compared with Excel, {len(problems)} problems')
print('\n'.join(problems[:60]))
