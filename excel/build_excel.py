# Genera la planilla "Memoria de Cálculo Inteligente — Red de gas baja presión"
# Uso: python excel/build_excel.py  (salida: excel/Memoria_Calculo_Gas_BP.xlsx)
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

# ---------- datos normativos (mismos valores que js/normativa.js) ----------
TUBOS = [('3/8"', 1.092, 1800), ('1/2"', 1.384, 1800), ('3/4"', 1.994, 1800), ('1"', 2.604, 1800),
         ('1 1/4"', 3.212, 1980), ('1 1/2"', 3.824, 1980), ('2"', 5.042, 2160), ('2 1/2"', 6.262, 2160),
         ('3"', 7.480, 2340), ('4"', 9.920, 2420)]
GASES = [  # clave, nombre, C Pole, presión kPa, Δp máx Pa, PCS Mcal/m3, d, PCS MJ/m3, fuente
    ('LICUADO', 'Gas licuado (GLP)', 0.0017621, 2.75, 150, 22.4, 1.5, 93.78,
     'C Pole: PROCOBRE p.61 · Δp: D.S.66 Tabla VIII · PCS/d coherentes con C (PROCOBRE p.64) · presión: D.S.67 (2,7 nominal; 2,75 práctica de diseño)'),
    ('NATURAL', 'Gas natural (RM)', 0.0011916, 1.8, 120, 9.0, 0.59, 37.54,
     'C Pole: PROCOBRE p.61 · Δp: D.S.66 Tabla VIII · PCS: D.S.66 Tabla VI · d: memoria original · presión: D.S.67'),
    ('CIUDAD', 'Gas de ciudad (RM)', 0.00053417, 1.8, 120, 4.5, 0.86, 18.84,
     'C Pole: PROCOBRE p.61 · Δp: D.S.66 Tabla VIII · PCS y d: D.S.66 Tabla VI · presión: D.S.67'),
]
NJS = open(os.path.join(ROOT, 'js', 'normativa.js'), encoding='utf-8').read()
import re
COMUNAS = re.findall(r"'([^']+)':\s*(-?\d+)", NJS.split('N.TEMP_COMUNAS')[1].split('};')[0])
COMUNAS = sorted([(c, int(t)) for c, t in COMUNAS], key=lambda x: x[0])
XVII_T = [10, 5, 0, -5, -10, -15, -20]
XVII = {
    'Estufa': {'Bajo': [1.7, 3.5, 7.0, 10.5, 14.0, 17.4, 20.9], 'Medio': [3.5, 10.5, 20.9, 31.4, 41.9, 52.3, 62.8], 'Alto': [3.5, 14.0, 27.9, 41.9, 55.8, 69.8, 83.7]},
    'Calefón': {'Bajo': [2.3, 3.5, 4.6, 4.6, 4.6, 4.6, 4.6], 'Medio': [7.0, 10.5, 14.0, 14.0, 14.0, 14.0, 14.0], 'Alto': [7.0, 14.0, 20.9, 20.9, 20.9, 20.9, 20.9]},
    'Cocina': {'Bajo': [3.5, 4.6, 5.8, 5.8, 5.8, 5.8, 5.8], 'Medio': [4.6, 5.8, 7.0, 7.0, 7.0, 7.0, 7.0], 'Alto': [7.0, 8.1, 9.3, 9.3, 9.3, 9.3, 9.3]},
    'Calefón y Cocina': {'Bajo': [5.8, 8.1, 10.5, 10.5, 10.5, 10.5, 10.5], 'Medio': [11.6, 16.3, 20.9, 20.9, 20.9, 20.9, 20.9], 'Alto': [14.0, 25.7, 30.2, 30.2, 30.2, 30.2, 30.2]},
    'Estufa, Calefón y Cocina': {'Bajo': [7.6, 11.6, 17.4, 20.9, 24.4, 27.9, 31.4], 'Medio': [15.1, 26.7, 41.9, 52.3, 62.8, 73.3, 83.7], 'Alto': [17.4, 36.0, 58.2, 72.1, 86.1, 100.0, 114.0]},
    '2 Calefón y Cocina': {'Medio': [15.1, 21.5, 27.9, 27.9, 27.9, 27.9, 27.9], 'Alto': [17.4, 29.1, 40.7, 40.7, 40.7, 40.7, 40.7]},
    'Estufa, 2 Calefón y Cocina': {'Medio': [18.6, 32.0, 48.8, 59.3, 69.8, 80.2, 90.7], 'Alto': [20.9, 43.0, 68.6, 96.1, 96.5, 110.5, 124.4]},
    '2 Estufa, Calefón y Cocina': {'Medio': [16.9, 32.0, 52.3, 68.0, 83.7, 99.4, 108.2], 'Alto': [19.2, 43.0, 72.1, 93.0, 114.0, 134.9, 155.8]},
    '2 Estufa, 2 Calefón y Cocina': {'Medio': [20.4, 37.2, 59.3, 75.0, 90.7, 106.4, 115.1], 'Alto': [22.7, 50.0, 82.6, 103.5, 124.4, 145.4, 166.3]},
}
XVIII_T = [15, 10, 5, 0, -5, -10, -15, -20]
XVIII = {('45', 'Intermitente'): [44, 41, 37, 34, 30, 28, 23, 17], ('45', 'Continuo'): [38, 35, 31, 28, 24, 21, 16, 10],
         ('15', 'Intermitente'): [20, 19, 17, 16, 15, 14, 12, 9], ('15', 'Continuo'): [17, 16, 14, 13, 12, 10, 8, 6]}

ej = json.load(open(os.path.join(ROOT, 'data', 'ejemplo.json'), encoding='utf-8'))

# ---------- estilos ----------
F = 'Arial'
fN = Font(name=F, size=10); fB = Font(name=F, size=10, bold=True)
fT = Font(name=F, size=14, bold=True, color='FFFFFF'); fH = Font(name=F, size=10, bold=True, color='1B2A4A')
fIn = Font(name=F, size=10, color='0000FF'); fLink = Font(name=F, size=10, color='008000')
fSmall = Font(name=F, size=8, italic=True, color='555555')
fillT = PatternFill('solid', fgColor='1B2A4A'); fillH = PatternFill('solid', fgColor='21A9D8')
fillIn = PatternFill('solid', fgColor='FFF2CC'); fillOut = PatternFill('solid', fgColor='E7F5FB')
fillGrey = PatternFill('solid', fgColor='F2F2F2')
thin = Side(style='thin', color='999999'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
WRAP = Alignment(vertical='top', wrap_text=True)
NUM = '0.00;-0.00;;@'

wb = Workbook()

def titulo(ws, txt, sub, ancho=10):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ancho)
    ws['A1'] = txt; ws['A1'].font = fT; ws['A1'].fill = fillT; ws['A1'].alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ancho)
    ws['A2'] = sub; ws['A2'].font = fSmall
    ws.sheet_view.showGridLines = False

def head(ws, row, col, labels, widths=None):
    for i, l in enumerate(labels):
        c = ws.cell(row, col + i, l); c.font = fH; c.fill = fillH; c.alignment = CEN; c.border = BOX
        if widths: ws.column_dimensions[CL(col + i)].width = widths[i]

def inp(c, v=None):
    if v is not None: c.value = v
    c.font = fIn; c.fill = fillIn; c.border = BOX

def out(c, v, fmt=None, bold=False):
    c.value = v; c.font = fB if bold else fN; c.fill = fillOut; c.border = BOX
    if fmt: c.number_format = fmt

# ======================= TABLAS =======================
T = wb.active; T.title = 'TABLAS'
titulo(T, 'TABLAS NORMATIVAS', 'D.S. N°66/2007 (mod. D.S. 20/2008 y D.S. 13/2026) · D.S. N°67 · PROCOBRE · No editar salvo actualización normativa documentada', 12)
T['A3'] = 'Cobre tipo L (NCh 951 / ASTM B88) · K: D.S. 66 Tabla IX'; T['A3'].font = fB
head(T, 4, 1, ['Diámetro', 'D int (cm)', 'K', 'K·D^2,5'], [12, 11, 9, 12])
for i, (n, d, k) in enumerate(TUBOS):
    r = 5 + i
    T.cell(r, 1, n); T.cell(r, 2, d); T.cell(r, 3, k); T.cell(r, 4, f'=C{r}*B{r}^2.5')
    T.cell(r, 4).number_format = '0.0'
TUB = '$A$5:$A$14'; TUB_D = '$B$5:$B$14'; TUB_K = '$C$5:$C$14'; TUB_KD = '$D$5:$D$14'
T['F4'] = 'Lista diámetros'; T['F4'].font = fB
T['F5'] = 'AUTO'
for i, (n, _, _) in enumerate(TUBOS): T.cell(6 + i, 6, n)
T['H4'] = 'kW → Mcal/h'; T['H4'].font = fB; T['H5'] = 0.86
T['H5'].comment = Comment('1 kW = 860 kcal/h (criterio de la memoria original y PROCOBRE). Valor exacto 0,8598.', 'GeoIAN')
T['H6'] = 'Coef. f.2 D.S.66'; T['H6'].font = fB; T['H7'] = '=2.68*10^-7.5'; T['H7'].number_format = '0.000E+00'
T['H8'] = 'PCS propano (kWh/kg)'; T['H8'].font = fB; T['H9'] = 13.96
T['H10'] = 'Días reposición'; T['H10'].font = fB; T['H11'] = 20

T['A17'] = 'Propiedades de cálculo por tipo de gas'; T['A17'].font = fB
head(T, 18, 1, ['Clave', 'Gas', 'C Pole', 'Presión (kPa)', 'Δp máx (Pa)', 'PCS (Mcal/m³)', 'd rel.', 'PCS (MJ/m³)', 'Fuente'])
T.column_dimensions['I'].width = 70
for i, g in enumerate(GASES):
    for j, v in enumerate(g): T.cell(19 + i, 1 + j, v)
    T.cell(19 + i, 3).number_format = '0.0000000'
GAS_KEYS = '$A$19:$A$21'

r0 = 24
T.cell(r0, 1, 'D.S. 66 Tabla XVIII — Razón de vaporización (kW)').font = fB
head(T, r0 + 1, 1, ['Clave'] + [f'{t} °C' for t in XVIII_T])
for i, ((cil, reg), vals) in enumerate(XVIII.items()):
    T.cell(r0 + 2 + i, 1, f'{cil}|{reg}')
    for j, v in enumerate(vals): T.cell(r0 + 2 + i, 2 + j, v)
XVIII_HDR = f'$B${r0+1}:$I${r0+1}'
T.cell(r0 + 6, 1, 'Temperaturas XVIII'); [T.cell(r0 + 6, 2 + j, t) for j, t in enumerate(XVIII_T)]
XVIII_TROW = f'$B${r0+6}:$I${r0+6}'; XVIII_KEYS = f'$A${r0+2}:$A${r0+5}'; XVIII_VAL = f'$B${r0+2}:$I${r0+5}'

r1 = r0 + 9
T.cell(r1, 1, 'D.S. 66 Tabla XVII — Consumo diario (kW/día)').font = fB
head(T, r1 + 1, 1, ['Combinación|Nivel'] + [f'{t} °C' for t in XVII_T])
rr = r1 + 2
for combo, niv in XVII.items():
    for nivel in ['Bajo', 'Medio', 'Alto']:
        T.cell(rr, 1, f'{combo}|{nivel}')
        if nivel in niv:
            for j, v in enumerate(niv[nivel]): T.cell(rr, 2 + j, v)
        else:
            T.cell(rr, 9, 'No tabulado: se usa Medio').font = fSmall
        rr += 1
XVII_KEYS = f'$A${r1+2}:$A${rr-1}'; XVII_VAL = f'$B${r1+2}:$H${rr-1}'
T.cell(rr, 1, 'Temperaturas XVII'); [T.cell(rr, 2 + j, t) for j, t in enumerate(XVII_T)]
XVII_TROW = f'$B${rr}:$H${rr}'
T.column_dimensions['A'].width = 34
r2 = rr + 3
T.cell(r2, 1, 'Combinaciones Tabla XVII (lista)').font = fB
for i, c in enumerate(XVII.keys()): T.cell(r2 + 1 + i, 1, c)
COMBOS = f'$A${r2+1}:$A${r2+len(XVII)}'

r3 = r2 + len(XVII) + 3
T.cell(r3, 1, 'Temperatura de cálculo por comuna (°C) — base NCh1079 + 5 °C (D.S. 66 art. 63.3.3)').font = fB
head(T, r3 + 1, 1, ['Comuna', 'T cálculo (°C)'])
for i, (c, t) in enumerate(COMUNAS): T.cell(r3 + 2 + i, 1, c); T.cell(r3 + 2 + i, 2, t)
COM = f'$A${r3+2}:$A${r3+1+len(COMUNAS)}'; COMT = f'$B${r3+2}:$B${r3+1+len(COMUNAS)}'
for row in T.iter_rows(min_row=3):
    for c in row:
        if c.font == Font() or (c.font.name != F): c.font = Font(name=F, size=10, bold=c.font.bold, color=c.font.color)


# ======================= DATOS =======================
D = wb.create_sheet('DATOS', 0)
titulo(D, 'MEMORIA DE CÁLCULO — RED DE GAS EN BAJA PRESIÓN (COBRE TIPO L)',
       'Celdas amarillas con texto azul = datos de entrada · celdas celestes = calculadas · Base: D.S. N°66/2007 SEC · GeoIAN', 6)
D.column_dimensions['A'].width = 44; D.column_dimensions['B'].width = 46; D.column_dimensions['C'].width = 18; D.column_dimensions['D'].width = 58
D['A3'] = 'I.- ANTECEDENTES DEL PROYECTO'; D['A3'].font = fB
labels = ['Nombre del proyecto', 'Propietario', 'Dirección', 'Comuna', 'Teléfonos', 'E-mail', 'Instalador responsable', 'Reg. SEC', 'Clase', 'Fecha']
vals = [ej['proyecto'], 'Propietario de ejemplo', 'Dirección de ejemplo', ej['comuna'], '', '', 'Nombre instalador', '', 'Clase 3', '2026-12-20']
for i, (l, v) in enumerate(zip(labels, vals)):
    D.cell(4 + i, 1, l).font = fN; inp(D.cell(4 + i, 2), v)
# filas: 4 proy, 5 prop, 6 dir, 7 comuna, 8 tel, 9 email, 10 inst, 11 reg, 12 clase, 13 fecha
D['A15'] = 'II.- GAS Y PARÁMETROS DE DISEÑO'; D['A15'].font = fB
head(D, 16, 1, ['Parámetro', 'Entrada (vacío = norma)', 'Valor usado', 'Origen'])
inp(D['B17'], ej['gas']); D['A17'] = 'Tipo de gas (LICUADO / NATURAL / CIUDAD)'
out(D['C17'], f'=INDEX(TABLAS!$B$19:$B$21,MATCH(B17,TABLAS!{GAS_KEYS},0))')
D['D17'] = f'=INDEX(TABLAS!$I$19:$I$21,MATCH(B17,TABLAS!{GAS_KEYS},0))'
params = [('Presión de entrada (kPa)', 4, '0.00'), ('Pérdida de presión admisible (Pa)', 5, '0'),
          ('Poder calorífico superior (Mcal/m³)', 6, '0.00'), ('Densidad relativa d (aire = 1)', 7, '0.00')]
for i, (l, col, fmt) in enumerate(params):
    r = 18 + i
    D.cell(r, 1, l); inp(D.cell(r, 2))
    out(D.cell(r, 3), f'=IF(B{r}="",INDEX(TABLAS!${CL(col)}$19:${CL(col)}$21,MATCH($B$17,TABLAS!{GAS_KEYS},0)),B{r})', fmt)
D['D18'] = 'D.S. 67: presiones de servicio en baja presión'; D['D19'] = 'D.S. 66 Tabla VIII (GLP 150 Pa · GN y GC 120 Pa)'
D['D20'] = 'Ingresar el PCS del gas a distribuir (D.S. 20/2008) si difiere'; D['D21'] = 'Afecta f.2 D.S.66, caudal y altura'
D['A22'] = 'Constante fórmula de Pole modificada'
out(D['C22'], f'=INDEX(TABLAS!$C$19:$C$21,MATCH($B$17,TABLAS!{GAS_KEYS},0))', '0.0000000'); D['D22'] = 'PROCOBRE p.61'
D['A23'] = 'PCS (MJ/m³) para f.2 D.S. 66'
out(D['C23'], '=IF(B20="",INDEX(TABLAS!$H$19:$H$21,MATCH($B$17,TABLAS!$A$19:$A$21,0)),B20*4.1868)', '0.00')
D['A24'] = 'Incremento global por accesorios (% de longitud)'; inp(D['B24'], 0); out(D['C24'], '=B24/100', '0%')
D['D24'] = 'Opcional. Los accesorios también se ingresan por tramo (hoja TRAMOS)'
D['A25'] = 'Factor de simultaneidad'; inp(D['B25'], 1); out(D['C25'], '=IF(B25="",1,B25)', '0.00')
D['D25'] = 'D.S.66 b.2: vivienda = 1,0 · Tabla VII solo para matrices de varias viviendas'

D['A27'] = 'III.- DATOS PARA CÁLCULO DE CILINDROS (D.S. 66 art. 63)'; D['A27'].font = fB
head(D, 28, 1, ['Parámetro', 'Entrada', 'Valor usado', 'Origen'])
D['A29'] = 'Superficie construida (m²)'; inp(D['B29'], 45); out(D['C29'], '=B29', '0')
D['A30'] = 'Temperatura de cálculo (°C) — vacío = por comuna'; inp(D['B30'])
out(D['C30'], f'=IF(B30="",IFERROR(INDEX(TABLAS!{COMT},MATCH(B7,TABLAS!{COM},0)),5),B30)', '0')
D['D30'] = 'Tabla de comunas (NCh1079 + 5 °C). Valores: 15 a -20 en pasos de 5'
D['A31'] = 'Tipo de cilindro (45 ó 15)'; inp(D['B31'], 45); out(D['C31'], '=B31&""')
D['A32'] = 'Contenido del cilindro (kg) — vacío = tipo'; inp(D['B32']); out(D['C32'], '=IF(B32="",VALUE(C31),B32)', '0')
D['A33'] = 'Régimen de consumo'; inp(D['B33'], 'Intermitente'); out(D['C33'], '=B33'); D['D33'] = 'Doméstico: intermitente · Comercial/industrial: continuo'
D['A34'] = 'Combinación de artefactos (Tabla XVII)'; inp(D['B34'], 'Calefón y Cocina'); out(D['C34'], '=B34')
D['D34'] = 'La memoria original usó "Calefón y Cocina" (8,1 kW/día)'

D['A36'] = 'IV.- SISTEMA DE EVACUACIÓN DE GASES (INFORME O.C. 496)'; D['A36'].font = fB
EVAC = [('Material del conducto', 'Latón galvanizado (espesor 0,8 mm)'), ('Sección del conducto (4 vientos)', 'Aplica según diseño del conducto'),
        ('Diseño del conducto: sección', '5" de diámetro'),
        ('Altura de la chimenea (tiro natural)', 'La salida de los gases producto de la combustión se deberá situar a una altura mínima de 2,20 m respecto del nivel de piso exterior (art. 81.4.1 g.5).'),
        ('Ubicación de los terminales', 'Se encuentra en el extremo superior del conducto.'), ('Distancia entre conductos', 'No aplica, por ser un solo conducto.'),
        ('Sombrerete', 'Sombrerete plano de acero inoxidable; impide la entrada de aguas lluvia y viento.'),
        ('Condiciones del fabricante', 'Acero inoxidable, espesor 0,8 mm, forma cilíndrica para evacuar gases hacia el exterior por fachada.')]
for i, (l, v) in enumerate(EVAC):
    D.cell(37 + i, 1, l); inp(D.cell(37 + i, 2), v); D.cell(37 + i, 2).alignment = WRAP; D.row_dimensions[37 + i].height = 30
EV = lambda i: f'DATOS!$B${37 + i}'

dv = lambda f: DataValidation(type='list', formula1=f, allow_blank=True)
for fml, cell in [('"LICUADO,NATURAL,CIUDAD"', 'B17'), (f'TABLAS!{COM}', 'B7'), ('"45,15"', 'B31'), ('"Intermitente,Continuo"', 'B33'),
                  (f'TABLAS!{COMBOS}', 'B34'), ('"15,10,5,0,-5,-10,-15,-20"', 'B30'), ('"Clase 3,Clase 2,Clase 1"', 'B12')]:
    v = dv(fml); D.add_data_validation(v); v.add(cell)
for row in D.iter_rows(min_row=3, max_col=4):
    for c in row:
        if c.font.name != F: c.font = fN
for r in range(16, 35): D.cell(r, 4).font = fSmall; D.cell(r, 4).alignment = WRAP
GAS_C, P_KPA, DPMAX, PCS, DREL, PCS_MJ, ACC, FS = ('DATOS!$C$22', 'DATOS!$C$18', 'DATOS!$C$19', 'DATOS!$C$20',
                                                     'DATOS!$C$21', 'DATOS!$C$23', 'DATOS!$C$24', 'DATOS!$C$25')

# ======================= ARTEFACTOS =======================
A = wb.create_sheet('ARTEFACTOS', 1)
titulo(A, 'ARTEFACTOS A GAS', 'Potencia nominal de placa (D.S.66 b.1) y nodo de conexión (use números). Tipo A/B/C y recinto alimentan el informe O.C. 496.', 15)
hdrA = ['ID', 'Artefacto', 'Potencia (kW)', 'Nodo', 'Potencia (Mcal/h)', 'Ruta al abastecimiento', 'Tipo (A/B/C)', 'Evacuación', 'Recinto (ID)',
        'Potencia útil (kW)', 'Marca', 'Modelo', 'Serie', 'Cert. aprobación', 'Ø mín. conducto fachada (mm)']
head(A, 5, 1, hdrA, [7, 22, 12, 8, 13, 26, 10, 14, 11, 12, 13, 13, 12, 15, 18])
A.row_dimensions[5].height = 32
NA, A0 = 20, 6
NT, T0 = 30, 6
TR_B = f'TRAMOS!$B${T0}:$B${T0+NT-1}'; TR_C = f'TRAMOS!$C${T0}:$C${T0+NT-1}'
ANC = 15; AX = 17  # ancestros desde columna Q
for i in range(NA):
    r = A0 + i
    for cidx in list(range(1, 5)) + list(range(7, 15)): inp(A.cell(r, cidx))
    if i < len(ej['artefactos']):
        a = ej['artefactos'][i]
        for cidx, v in [(1, a['id']), (2, a['nombre']), (3, a['kW']), (4, int(a['nodo'])), (7, a.get('tipoArt', 'A')), (8, a.get('evacuacion', '')), (9, a.get('recinto', ''))]:
            A.cell(r, cidx, v)
    out(A.cell(r, 5), f'=IF(C{r}="","",C{r}*TABLAS!$H$5)', NUM)
    A.cell(r, AX, f'=IF(D{r}="","",D{r})')
    for k in range(1, ANC):
        prev = CL(AX + k - 1)
        A.cell(r, AX + k, f'=IF({prev}{r}="","",IFERROR(INDEX({TR_B},MATCH({prev}{r},{TR_C},0)),""))')
    parts = '&"/"&'.join(f'{CL(AX+k)}{r}' for k in range(ANC))
    out(A.cell(r, 6), f'=IF(D{r}="","","/"&{parts}&"/")')
    W = f'IF(J{r}="",C{r},J{r})'
    out(A.cell(r, 15), f'=IF(G{r}="B",IF({W}<=9.5,83,IF({W}<=11.5,90,IF({W}<=17.5,115,IF({W}<=24,125,IF({W}<=24.4,139,"No permitido: >24,4 kW"))))),"—")')
A.cell(A0 + NA, 2, 'TOTAL').font = fB
out(A.cell(A0 + NA, 3), f'=SUM(C{A0}:C{A0+NA-1})', '0.00', True)
out(A.cell(A0 + NA, 5), f'=SUM(E{A0}:E{A0+NA-1})', '0.00', True)
A['A3'] = 'Tipo A: cocina, estufa (sin conducto) · Tipo B: calefón tiro natural · Tipo C: cámara estanca. Ø mínimo según Tabla XXXIII (art. 81.4.1); sin potencia útil se usa la nominal.'; A['A3'].font = fSmall
for c in range(AX, AX + ANC): A.column_dimensions[CL(c)].width = 4
A.cell(5, AX, 'Aux.').font = fSmall
for fml, rng in [('"A,B,C"', f'G{A0}:G{A0+NA-1}'), ('"Sin conducto,Tiro natural,Forzado,Inducido,Balanceado"', f'H{A0}:H{A0+NA-1}')]:
    v = dv(fml); A.add_data_validation(v); v.add(rng)
ART = lambda col: f'ARTEFACTOS!${col}${A0}:${col}${A0+NA-1}'
ART_KW, ART_RUTA = ART('C'), ART('F')

# ======================= TRAMOS =======================
S = wb.create_sheet('TRAMOS', 2)
titulo(S, 'CÁLCULO DE TUBERÍAS POR TRAMO — POLE MODIFICADA + LONGITUD EQUIVALENTE + VERIFICACIÓN D.S. 66 f.2',
       'Δp = L·[P/(C·K·D^2,5)]². Paso 1: diámetro provisorio con longitudes reales. Paso 2: se suman accesorios (codo 90° = 30 D, codo 45° = 14 D, tee directa = 20 D, tee 90° = 60 D, llave = 100 D) y se elige el diámetro definitivo.', 30)
hdr = ['Tramo', 'Desde nodo', 'Hasta nodo', 'Largo real (m)', 'Diámetro (selección)', 'Desnivel h (m, + sube)', 'Codos 90°', 'Codos 45°', 'Tee directa', 'Tee 90°', 'Llaves',
       'Potencia (kW)', 'Potencia (Mcal/h)', 'Ø provisorio', 'L accesorios (m)', 'L cálculo (m)', 'Ø sugerido', 'Ø usado', 'D int (cm)', 'K',
       'Δp Pole (Pa)', 'Δp D.S.66 f.2 (Pa)', 'Δp altura (Pa)', 'Δp acumulada (Pa)', 'Caudal (m³/h)', 'Velocidad (m/s)', 'Presión final (Pa)', 'Verificación',
       'L acum. real (m)', 'L acum. cálculo (m)', 'Volumen (m³)', 'Ruta']
head(S, 5, 1, hdr, [7, 8, 8, 9, 11, 9, 7, 7, 7, 7, 7, 10, 10, 10, 10, 10, 10, 10, 9, 7, 10, 10, 9, 11, 10, 10, 11, 12, 10, 10, 10, 20])
S.row_dimensions[5].height = 42
S['A3'] = 'J provisorio (Pa/m):'; S['A3'].font = fB; out(S['D3'], f'=IFERROR({DPMAX}/MAX($AC${T0}:$AC${T0+NT-1}),0)', '0.00', True)
S['F3'] = 'J definitivo (Pa/m):'; S['F3'].font = fB; out(S['I3'], f'=IFERROR({DPMAX}/MAX($AD${T0}:$AD${T0+NT-1}),0)', '0.00', True)
S['K3'] = 'Ruta crítica (m):'; S['K3'].font = fB; out(S['M3'], f'=MAX($AD${T0}:$AD${T0+NT-1})', '0.00', True)
S['O3'] = 'Volumen red (L):'; S['O3'].font = fB; out(S['Q3'], f'=SUM($AE${T0}:$AE${T0+NT-1})*1000', '0.00', True)
vd = DataValidation(type='list', formula1='TABLAS!$F$5:$F$15', allow_blank=True); S.add_data_validation(vd)
X0 = 33
rng = lambda col: f'${col}${T0}:${col}${T0+NT-1}'
SUGE = lambda Pcell, Jcell: f'INDEX(TABLAS!{TUB},MIN(10,COUNTIF(TABLAS!{TUB_KD},"<"&{Pcell}/({GAS_C}*SQRT({Jcell})))+1))'
for i in range(NT):
    r = T0 + i
    for c in range(1, 12): inp(S.cell(r, c))
    vd.add(f'E{r}')
    if i < len(ej['tramos']):
        t = ej['tramos'][i]
        S.cell(r, 1, t['id']); S.cell(r, 2, int(t['desde'])); S.cell(r, 3, int(t['hasta'])); S.cell(r, 4, t['L']); S.cell(r, 5, t['diam'] + '"')
    e = f'$C{r}=""'; auto = f'OR(E{r}="",E{r}="AUTO")'
    S.cell(r, 12, f'=IF({e},0,SUMPRODUCT({ART_KW}*ISNUMBER(SEARCH("/"&C{r}&"/",{ART_RUTA})))*{FS})')
    S.cell(r, 13, f'=L{r}*TABLAS!$H$5')
    S.cell(r, 14, f'=IF({e},"",{SUGE(f"M{r}", "$D$3")})')
    S.cell(r, 15, f'=IF({e},0,(G{r}*30+H{r}*14+I{r}*20+J{r}*60+K{r}*100)*INDEX(TABLAS!{TUB_D},MATCH(IF({auto},N{r},E{r}&""),TABLAS!{TUB},0))/100)')
    S.cell(r, 16, f'=IF({e},0,D{r}*(1+{ACC})+O{r})')
    S.cell(r, 17, f'=IF({e},"",{SUGE(f"M{r}", "$I$3")})')
    S.cell(r, 18, f'=IF({e},"",IF({auto},Q{r},E{r}&""))')
    S.cell(r, 19, f'=IF({e},0,INDEX(TABLAS!{TUB_D},MATCH(R{r},TABLAS!{TUB},0)))')
    S.cell(r, 20, f'=IF({e},0,INDEX(TABLAS!{TUB_K},MATCH(R{r},TABLAS!{TUB},0)))')
    S.cell(r, 21, f'=IF({e},0,P{r}*(M{r}/({GAS_C}*T{r}*S{r}^2.5))^2)')
    S.cell(r, 22, f'=IF({e},0,{DREL}*P{r}*(L{r}/(TABLAS!$H$7*T{r}*{PCS_MJ}))^2/(S{r}*10)^5)')
    S.cell(r, 23, f'=IF(OR({e},F{r}=""),0,12*({DREL}-1)*F{r})')
    S.cell(r, 32, f'=IF({e},"","/"&' + '&"/"&'.join(f'{CL(X0+k)}{r}' for k in range(ANC)) + '&"/")')
    mask = f'({rng("C")}<>"")*ISNUMBER(SEARCH("/"&{rng("C")}&"/",AF{r}))'
    S.cell(r, 24, f'=IF({e},0,SUMPRODUCT(({rng("U")}+{rng("W")})*{mask}))')
    S.cell(r, 25, f'=IF({e},0,M{r}/{PCS})')
    S.cell(r, 26, f'=IF({e},0,Y{r}/(PI()*(S{r}/100)^2/4)/3600)')
    S.cell(r, 27, f'=IF({e},0,{P_KPA}*1000-X{r})')
    S.cell(r, 28, f'=IF({e},"",IF(X{r}<={DPMAX}+1E-9,"CUMPLE","NO CUMPLE"))')
    S.cell(r, 29, f'=IF({e},0,SUMPRODUCT({rng("D")}*(1+{ACC})*{mask}))')
    S.cell(r, 30, f'=IF({e},0,SUMPRODUCT({rng("P")}*{mask}))')
    S.cell(r, 31, f'=IF({e},0,PI()*(S{r}/100)^2/4*D{r})')
    S.cell(r, X0, f'=IF({e},"",C{r})')
    for k in range(1, ANC):
        prev = CL(X0 + k - 1)
        S.cell(r, X0 + k, f'=IF({prev}{r}="","",IFERROR(INDEX($B${T0}:$B${T0+NT-1},MATCH({prev}{r},$C${T0}:$C${T0+NT-1},0)),""))')
    for c in range(12, 33):
        cell = S.cell(r, c); cell.fill = fillOut; cell.border = BOX; cell.font = fN
        cell.number_format = '@' if c in (14, 17, 18, 28, 32) else NUM
    S.cell(r, 20).number_format = '0;-0;;@'; S.cell(r, 27).number_format = '#,##0.0;-#,##0.0;;@'
    S.cell(r, 25).number_format = '0.000;-0.000;;@'; S.cell(r, 19).number_format = '0.000;-0.000;;@'; S.cell(r, 31).number_format = '0.00000;-0.00000;;@'
for c in range(X0, X0 + ANC): S.column_dimensions[CL(c)].width = 4
S.conditional_formatting.add(f'AB{T0}:AB{T0+NT-1}', CellIsRule(operator='equal', formula=['"NO CUMPLE"'], font=Font(name=F, bold=True, color='C00000'), fill=PatternFill('solid', fgColor='F8CBAD')))
S.conditional_formatting.add(f'AB{T0}:AB{T0+NT-1}', CellIsRule(operator='equal', formula=['"CUMPLE"'], font=Font(name=F, bold=True, color='006100')))
S.freeze_panes = 'D6'

# ======================= RECINTOS =======================
RC = wb.create_sheet('RECINTOS', 3)
titulo(RC, 'RECINTOS DE INSTALACIÓN — VOLUMEN Y VENTILACIÓN (D.S. 66 art. 70, Tablas XX, XXI y XXII)', 'Volumen con altura máx. 2,4 m. Ventilación según Pt de artefactos de circuito abierto (A y B). Conducto de ventilación > 3 m: +50 %.', 18)
hdrR = ['ID', 'Ubicación', 'Largo (m)', 'Ancho (m)', 'Alto (m)', 'Ventilación', 'Ventilación superior (cm²)', 'Ventilación inferior (cm²)', 'Conducto > 3 m (SI/NO)',
        'Volumen real (m³)', 'Pt estufas A (kW)', 'Pt otros A (kW)', 'Pt A + B (kW)', 'Volumen mínimo (m³)', 'Verif. volumen', 'S requerida (cm²)', 'S disponible (cm²)', 'Verif. ventilación']
head(RC, 5, 1, hdrR, [7, 18, 9, 9, 9, 11, 12, 12, 11, 11, 11, 11, 11, 12, 12, 12, 12, 13])
RC.row_dimensions[5].height = 42
NR, R0 = 10, 6
ARTK, ARTR, ARTT, ARTN = ART('C'), ART('I'), ART('G'), ART('B')
for i in range(NR):
    r = R0 + i
    for c in range(1, 10): inp(RC.cell(r, c))
    if i < len(ej['recintos']):
        x = ej['recintos'][i]
        for c, v in enumerate([x['id'], x['nombre'], x['largo'], x['ancho'], x['alto'], x['ventilacion'], x['sup_cm2'], x['inf_cm2'], 'SI' if x['conductoLargo'] else 'NO'], 1): RC.cell(r, c, v)
    e = f'$A{r}=""'
    fml = {10: f'=IF({e},"",C{r}*D{r}*MIN(E{r},2.4))',
           11: f'=IF({e},0,SUMPRODUCT({ARTK}*({ARTR}=A{r})*({ARTT}="A")*ISNUMBER(SEARCH("estufa",{ARTN}))))',
           12: f'=IF({e},0,SUMPRODUCT({ARTK}*({ARTR}=A{r})*({ARTT}="A"))-K{r})',
           13: f'=IF({e},0,SUMPRODUCT({ARTK}*({ARTR}=A{r})*(({ARTT}="A")+({ARTT}="B"))))',
           14: f'=IF({e},"",MAX(IF(K{r}>0,MAX(15,K{r}/0.093),0),IF(L{r}>0,IF(L{r}<=16,8,L{r}-8),0)))',
           15: f'=IF({e},"",IF(J{r}>=N{r}-1E-9,"CUMPLE","NO CUMPLE"))',
           16: f'=IF({e},"",IF(M{r}=0,0,IF(F{r}="Indirecta",IF(M{r}<=25,125,5*M{r}),IF(M{r}<=25,100,4*M{r}))*IF(I{r}="SI",1.5,1)))',
           17: f'=IF({e},"",G{r}+H{r})',
           18: f'=IF({e},"",IF(OR(P{r}=0,AND(Q{r}>=P{r},MIN(G{r},H{r})>=P{r}/2)),"CUMPLE","NO CUMPLE"))'}
    for c, f_ in fml.items():
        cell = RC.cell(r, c, f_); cell.fill = fillOut; cell.border = BOX; cell.font = fN; cell.number_format = NUM if c not in (15, 18) else '@'
for fml, rr_ in [('"Directa,Indirecta"', f'F{R0}:F{R0+NR-1}'), ('"SI,NO"', f'I{R0}:I{R0+NR-1}')]:
    v = dv(fml); RC.add_data_validation(v); v.add(rr_)
for col in ('O', 'R'):
    RC.conditional_formatting.add(f'{col}{R0}:{col}{R0+NR-1}', CellIsRule(operator='equal', formula=['"NO CUMPLE"'], font=Font(name=F, bold=True, color='C00000'), fill=PatternFill('solid', fgColor='F8CBAD')))
    RC.conditional_formatting.add(f'{col}{R0}:{col}{R0+NR-1}', CellIsRule(operator='equal', formula=['"CUMPLE"'], font=Font(name=F, bold=True, color='006100')))
RC.cell(R0 + NR + 1, 1, '=IF(DATOS!$B$17="LICUADO","Tabla XXII (GLP, más denso que el aire): dos aberturas de al menos la mitad de la Tabla XXI cada una; inferior hasta 15 cm del suelo; superior a ≥ 1,80 m del suelo o hasta 40 cm del techo.","Tabla XXII (gas menos denso que el aire): hasta 16 kW ventilación directa a ≥ 1,80 m del suelo; sobre 16 kW dos aberturas, inferior hasta 50 cm del suelo y superior a ≥ 1,80 m.")').font = fSmall
RCcol = lambda col: f'RECINTOS!${col}${R0}:${col}${R0+NR-1}'

# ======================= CILINDROS =======================
C = wb.create_sheet('CILINDROS', 4)
titulo(C, 'CÁLCULO DE CILINDROS DE GLP — D.S. 66 ARTÍCULO 63 (hoja de cálculo)', 'El informe en formato de la memoria original está en la hoja "CÁLCULO DE CILINDROS".', 5)
C.column_dimensions['A'].width = 52; C.column_dimensions['B'].width = 18; C.column_dimensions['C'].width = 60
rows = [
    ('Potencia instalada total PIT (kW)', f'=ARTEFACTOS!C{A0+NA}', '0.00', 'Suma de potencias nominales (art. 63.3.1)'),
    ('Temperatura de cálculo (°C)', '=DATOS!C30', '0', 'Por comuna o ingresada'),
    ('Tipo de cilindro', '=DATOS!C31', '@', ''),
    ('Régimen de consumo', '=DATOS!C33', '@', ''),
    ('a) Razón de vaporización Rv (kW) — Tabla XVIII', f'=INDEX(TABLAS!{XVIII_VAL},MATCH(B6&"|"&B7,TABLAS!{XVIII_KEYS},0),MATCH(B5,TABLAS!{XVIII_TROW},0))', '0', 'D.S. 66 Tabla XVIII'),
    ('N = PIT / Rv (exacto) — f.6', '=B4/B8', '0.000', ''),
    ('N por vaporización (entero superior)', '=ROUNDUP(B9-1E-9,0)', '0', 'Art. 63.3.1'),
    ('Nivel de consumo según superficie — Tabla XVI', '=IF(DATOS!C29<50,"Bajo",IF(DATOS!C29<=75,"Medio","Alto"))', '@', '< 50 m² Bajo · 50–75 Medio · > 75 Alto'),
    ('Nivel usado en Tabla XVII', f'=IF(INDEX(TABLAS!{XVII_VAL},MATCH(DATOS!C34&"|"&B11,TABLAS!{XVII_KEYS},0),1)="","Medio",B11)', '@', 'Si la combinación no tabula "Bajo" se usa "Medio"'),
    ('b) Consumo diario Cd (kW/día) — Tabla XVII', f'=INDEX(TABLAS!{XVII_VAL},MATCH(DATOS!C34&"|"&B12,TABLAS!{XVII_KEYS},0),MATCH(MIN(B5,10),TABLAS!{XVII_TROW},0))', '0.0', 'Tabla XVII'),
    ('Contenido del cilindro p (kg)', '=DATOS!C32', '0', ''),
    ('N = Cd × 20 / (13,96 × p) (exacto) — f.7', '=B13*TABLAS!H11/(TABLAS!H9*B14)', '0.000', 'Art. 63.3.2'),
    ('N por consumo (entero superior)', '=ROUNDUP(B15-1E-9,0)', '0', ''),
    ('N seleccionado = máximo de a) y b)', '=MAX(B10,B16)', '0', 'Art. 63.3.4'),
    ('CANTIDAD TOTAL DE CILINDROS (en uso + reposición)', '=2*B17', '0', 'Art. 63.3.5: se duplica el valor seleccionado'),
    ('Verificación cilindros tipo 15', '=IF(B6="15",IF(B17>2,"NO CUMPLE: máx. 2 cilindros tipo 15 en descarga (art. 62.5)","CUMPLE art. 62.5"),"No aplica")', '@', ''),
]
head(C, 3, 1, ['Concepto', 'Valor', 'Referencia'])
for i, (l, f_, fmt, ref) in enumerate(rows):
    r = 4 + i
    C.cell(r, 1, l).font = fN; out(C.cell(r, 2), f_, fmt, bold=(r == 18)); C.cell(r, 3, ref).font = fSmall; C.cell(r, 1).border = BOX
C['B18'].fill = PatternFill('solid', fgColor='FCEBDD')

# ======================= HERMETICIDAD =======================
Hm = wb.create_sheet('HERMETICIDAD', 5)
titulo(Hm, 'PRUEBA DE HERMETICIDAD', 'Instalación nueva: D.S. 66 art. 78.3.5 · Instalación en uso: protocolo de inspección periódica Res. Ex. SEC 1250/2009 (6.1.5) · Criterio del curso: Módulo 4', 4)
Hm.column_dimensions['A'].width = 50; Hm.column_dimensions['B'].width = 18; Hm.column_dimensions['C'].width = 18; Hm.column_dimensions['D'].width = 50
head(Hm, 3, 1, ['Concepto', 'Instalación nueva', 'Instalación en uso', 'Referencia'])
hrows = [('Volumen interior de la red (L)', '=TRAMOS!Q3', '=TRAMOS!Q3', 'Σ π·D²/4·L de cada tramo', '0.00'),
         ('Presión de servicio (kPa)', f'={P_KPA}', f'={P_KPA}', 'D.S. 67', '0.00'),
         ('Presión de prueba (kPa)', f'=1.5*{P_KPA}', f'={P_KPA}', 'Nueva: 1,5 × servicio · En uso: servicio', '0.000'),
         ('Estabilización (min)', 15, '"hasta estabilizar"', 'Art. 78.3.5 d)', '0'),
         ('Duración de la prueba (min)', '=MIN(60,MAX(15,B4/1000*214))', '=5+5*ROUNDUP(MAX(0,C4-30)/30,0)', 'Nueva: V(m³)·214, entre 15 y 60 min (f.11) · En uso: 5 min hasta 30 L + 5 min por cada 30 L', '0.0'),
         ('Caída máxima admisible (Pa)', 1000, 70, 'Nueva: ≤ 1 kPa · En uso: ≤ 70 Pa', '0')]
for i, (l, b, c_, ref, fmt) in enumerate(hrows):
    r = 4 + i
    Hm.cell(r, 1, l).font = fN
    out(Hm.cell(r, 2), b, fmt); out(Hm.cell(r, 3), c_ if not str(c_).startswith('"') else c_.strip('"'), fmt)
    Hm.cell(r, 4, ref).font = fSmall; Hm.cell(r, 4).alignment = WRAP
Hm['A11'] = 'REGISTRO DE LA PRUEBA'; Hm['A11'].font = fB
for i, l in enumerate(['Presión inicial (kPa)', 'Presión final (kPa)']):
    Hm.cell(12 + i, 1, l); inp(Hm.cell(12 + i, 2)); inp(Hm.cell(12 + i, 3))
Hm['A14'] = 'Caída medida (Pa)'; out(Hm['B14'], '=IF(OR(B12="",B13=""),"",(B12-B13)*1000)', '0'); out(Hm['C14'], '=IF(OR(C12="",C13=""),"",(C12-C13)*1000)', '0')
Hm['A15'] = 'Resultado'; out(Hm['B15'], '=IF(B14="","Ingrese lecturas",IF(B14<=B9,"APROBADA","RECHAZADA"))', None, True); out(Hm['C15'], '=IF(C14="","Ingrese lecturas",IF(C14<=C9,"APROBADA","RECHAZADA"))', None, True)
Hm['A17'] = '=TEXT(3,"0")&" × presión de servicio = "&FIXED(3*' + P_KPA + ',2,TRUE)&" kPa sin caída: criterio práctico del Módulo 4 del curso, más exigente que el reglamento."'
Hm['A17'].font = fSmall

# ======================= INFORME: estilo GeoIAN =======================
PALX = dict(osc='1B2A4A', cian='21A9D8', cian2='E7F5FB', nar='E8772A', nar2='FCEBDD', gris='5A6478', borde='9FB3BD')
bdx = Side(style='thin', color=PALX['borde']); BX = Border(left=bdx, right=bdx, top=bdx, bottom=bdx)
SX = {
    'title': dict(font=Font(name=F, size=13, bold=True, color='FFFFFF'), fill=PatternFill('solid', fgColor=PALX['osc']), alignment=Alignment(horizontal='center', vertical='center')),
    'band': dict(font=Font(name=F, size=9, bold=True, color=PALX['osc']), fill=PatternFill('solid', fgColor=PALX['cian']), alignment=Alignment(horizontal='center')),
    'sub': dict(font=Font(name=F, size=10, bold=True, color=PALX['osc'])),
    'lbl': dict(font=Font(name=F, size=9, bold=True, color=PALX['osc']), fill=PatternFill('solid', fgColor=PALX['cian2']), border=BX),
    'lblh': dict(font=Font(name=F, size=9, bold=True, color='FFFFFF'), fill=PatternFill('solid', fgColor=PALX['osc']), border=BX),
    'val': dict(font=Font(name=F, size=9), border=BX), 'valc': dict(font=Font(name=F, size=9), border=BX, alignment=Alignment(horizontal='center')),
    'num': dict(font=Font(name=F, size=9), border=BX, alignment=Alignment(horizontal='right')),
    'numb': dict(font=Font(name=F, size=9, bold=True), border=BX, alignment=Alignment(horizontal='right')),
    'hdr': dict(font=Font(name=F, size=9, bold=True, color=PALX['osc']), fill=PatternFill('solid', fgColor=PALX['cian']), border=BX, alignment=Alignment(horizontal='center', vertical='center', wrap_text=True)),
    'hdr2': dict(font=Font(name=F, size=9, bold=True), fill=PatternFill('solid', fgColor=PALX['cian2']), border=BX, alignment=Alignment(horizontal='center')),
    'tot': dict(font=Font(name=F, size=9, bold=True, color='FFFFFF'), fill=PatternFill('solid', fgColor=PALX['osc']), border=BX),
    'totn': dict(font=Font(name=F, size=9, bold=True), fill=PatternFill('solid', fgColor=PALX['nar2']), border=BX, alignment=Alignment(horizontal='right')),
    'ver': dict(font=Font(name=F, size=9, bold=True), border=BX, alignment=Alignment(horizontal='center')),
    'txt': dict(font=Font(name=F, size=9), alignment=Alignment(wrap_text=True, vertical='top')),
    'small': dict(font=Font(name=F, size=8, color=PALX['gris']), alignment=Alignment(wrap_text=True, vertical='top')),
    'b': dict(font=Font(name=F, size=9, bold=True), alignment=Alignment(wrap_text=True, vertical='top')),
    'unit': dict(font=Font(name=F, size=9, color=PALX['gris'])),
    'signline': dict(border=Border(bottom=Side(style='medium', color=PALX['osc']))),
    'signc': dict(font=Font(name=F, size=9, bold=True), fill=PatternFill('solid', fgColor=PALX['nar2']), alignment=Alignment(horizontal='center')),
}
def hoja_informe(nombre, pos):
    ws = wb.create_sheet(nombre, pos)
    ws.sheet_view.showGridLines = False
    for i in range(1, 13): ws.column_dimensions[CL(i)].width = 10.5
    ws.page_setup.orientation = 'portrait'; ws.page_setup.paperSize = 9; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    return ws
def put(ws, r, c1, span, v, st='val', fmt=None):
    cell = ws.cell(r, c1, v)
    s = SX[st]
    for k, val in s.items(): setattr(cell, k, val)
    if fmt: cell.number_format = fmt
    if span > 1:
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c1 + span - 1)
        for k in range(1, span):
            cc = ws.cell(r, c1 + k)
            if 'border' in s: cc.border = s['border']
            if 'fill' in s: cc.fill = s['fill']
    return cell
VER_RULES = lambda ws, ref: (ws.conditional_formatting.add(ref, CellIsRule(operator='equal', formula=['"NO CUMPLE"'], font=Font(name=F, bold=True, color='C0392B'))),
                             ws.conditional_formatting.add(ref, CellIsRule(operator='equal', formula=['"CUMPLE"'], font=Font(name=F, bold=True, color='1B7F3B'))))
def encab(ws, r):
    put(ws, r, 1, 3, 'Nombre del Proyecto:', 'lbl'); put(ws, r, 4, 9, '=DATOS!B4')
    put(ws, r + 1, 1, 3, 'Propietario:', 'lbl'); put(ws, r + 1, 4, 9, '=DATOS!B5')
    put(ws, r + 2, 1, 3, 'Dirección:', 'lbl'); put(ws, r + 2, 4, 5, '=DATOS!B6'); put(ws, r + 2, 9, 1, 'Comuna:', 'lbl'); put(ws, r + 2, 10, 3, '=DATOS!B7')
    put(ws, r + 3, 1, 3, 'Teléfonos:', 'lbl'); put(ws, r + 3, 4, 5, '=IF(DATOS!B8="","",DATOS!B8)'); put(ws, r + 3, 9, 1, 'E-mail:', 'lbl'); put(ws, r + 3, 10, 3, '=IF(DATOS!B9="","",DATOS!B9)')
    return r + 4
def firma_x(ws, r):
    r += 2
    put(ws, r, 5, 4, '', 'signline'); ws.row_dimensions[r].height = 30
    put(ws, r + 1, 5, 4, '=DATOS!B10', 'signc'); put(ws, r + 2, 5, 4, '="Reg. SEC.: "&DATOS!B11', 'signc'); put(ws, r + 3, 5, 4, '=DATOS!B12', 'signc')
    return r + 4

# ---- Hoja 1: MEMORIA DE CÁLCULO ----
M = hoja_informe('MEMORIA DE CÁLCULO', 0)
put(M, 1, 1, 12, 'MEMORIA DE CÁLCULO BAJA PRESIÓN', 'title'); M.row_dimensions[1].height = 24
r = encab(M, 2) + 1
put(M, r, 1, 12, 'DESCRIPCIÓN DEL PROYECTO', 'band'); r += 2
put(M, r, 1, 4, 'Parámetro', 'hdr'); put(M, r, 5, 2, 'Valor', 'hdr')
put(M, r, 8, 2, 'Artefacto', 'hdr'); put(M, r, 10, 1, 'Cantidad', 'hdr'); put(M, r, 11, 1, 'Pot. (kW)', 'hdr'); put(M, r, 12, 1, 'Pot. (Mcal/h)', 'hdr')
pars = [('Tipo de Gas', '=DATOS!C17', None), ('Presión de entrada (kPa)', '=DATOS!C18', '0.00'), ('Pérdida de carga admisible (Pa)', '=DATOS!C19', '0'),
        ('Poder calorífico superior (Mcal/m³)', '=DATOS!C20', '0.00'), ('Tipo de tubería', 'Cobre tipo L', None), ('Densidad relativa del gas', '=DATOS!C21', '0.00')]
NAI = 10
for i in range(NAI + 1):
    rr_ = r + 1 + i
    if i < len(pars): put(M, rr_, 1, 4, pars[i][0], 'lbl'); put(M, rr_, 5, 2, pars[i][1], 'valc', pars[i][2])
    if i < NAI:
        a = A0 + i
        put(M, rr_, 8, 2, f'=IF(ARTEFACTOS!B{a}="","",ARTEFACTOS!B{a})')
        put(M, rr_, 10, 1, f'=IF(ARTEFACTOS!C{a}="","",1)', 'num', '0'); put(M, rr_, 11, 1, f'=IF(ARTEFACTOS!C{a}="","",ARTEFACTOS!C{a})', 'num', '0.0')
        put(M, rr_, 12, 1, f'=IF(ARTEFACTOS!C{a}="","",ARTEFACTOS!E{a})', 'num', '0.00')
    else:
        put(M, rr_, 8, 2, 'TOTAL', 'tot'); put(M, rr_, 10, 1, f'=COUNT(ARTEFACTOS!C{A0}:C{A0+NA-1})', 'totn', '0')
        put(M, rr_, 11, 1, f'=ARTEFACTOS!C{A0+NA}', 'totn', '0.0'); put(M, rr_, 12, 1, f'=ARTEFACTOS!E{A0+NA}', 'totn', '0.00')
r = r + NAI + 3
th = ['Desde', 'Hasta', 'Largo (m)', 'Potencia (Mcal/h)', 'Diámetro (pulg)', 'Diámetro efectivo (cm)', 'Pérdida tramo (Pa)', 'Pérdida acumulada (Pa)', 'Caudal tramo (m³/h)', 'Presión final (Pa)', 'Velocidad tramo (m/s)', 'Verificación']
put(M, r, 1, 2, 'Tramo', 'hdr')
for j, h in enumerate(th[2:]): put(M, r, 3 + j, 1, h, 'hdr')
M.row_dimensions[r].height = 36
first = r + 1
for i in range(NT):
    rr_ = r + 1 + i; s = T0 + i; e = f'TRAMOS!$C{s}=""'
    vals = [(f'=IF({e},"",TRAMOS!B{s})', 'valc', None), (f'=IF({e},"",TRAMOS!C{s})', 'valc', None), (f'=IF({e},"",TRAMOS!P{s})', 'num', '0.00'),
            (f'=IF({e},"",TRAMOS!M{s})', 'num', '0.00'), (f'=IF({e},"",TRAMOS!R{s})', 'valc', None), (f'=IF({e},"",TRAMOS!S{s})', 'num', '0.000'),
            (f'=IF({e},"",TRAMOS!U{s}+TRAMOS!W{s})', 'numb', '0.00'), (f'=IF({e},"",TRAMOS!X{s})', 'num', '0.00'), (f'=IF({e},"",TRAMOS!Y{s})', 'num', '0.000'),
            (f'=IF({e},"",TRAMOS!AA{s})', 'num', '0.0'), (f'=IF({e},"",TRAMOS!Z{s})', 'num', '0.00'), (f'=IF({e},"",TRAMOS!AB{s})', 'ver', None)]
    for j, (v, st, fm) in enumerate(vals): put(M, rr_, 1 + j, 1, v, st, fm)
VER_RULES(M, f'L{first}:L{first+NT-1}')
r = first + NT + 1
put(M, r, 1, 4, 'Pérdida máxima de la red (Pa):', 'lbl'); put(M, r, 5, 2, f'=MAX(TRAMOS!X{T0}:X{T0+NT-1})', 'numb', '0.00')
put(M, r, 7, 2, 'Admisible (Pa):', 'lbl'); put(M, r, 9, 1, '=DATOS!C19', 'num', '0')
put(M, r, 10, 3, f'=IF(COUNTIF(TRAMOS!AB{T0}:AB{T0+NT-1},"NO CUMPLE")=0,"CUMPLE","NO CUMPLE")', 'ver'); VER_RULES(M, f'J{r}')
put(M, r + 1, 1, 4, 'Clasificación:', 'lbl'); put(M, r + 1, 5, 8, f'=IF(ARTEFACTOS!C{A0+NA}<=60,"Tipo 3 (≤ 60 kW, baja presión) — Instalador Clase 3 (D.S. 191)","Tipo 2 (> 60 kW) — Instalador Clase 2 o 1 (D.S. 191)")')
put(M, r + 3, 1, 12, '="Fórmula de Pole modificada: Δp = L · [ P / (C · K · D^2,5) ]²  (P en Mcal/h, D en cm, L en m, Δp en Pa; C = "&DATOS!C22&"; K según D.S. 66 Tabla IX)."', 'small')
put(M, r + 4, 1, 12, 'Largo = longitud de cálculo (real + accesorios). La potencia de cada tramo es la suma de los artefactos aguas abajo. Pérdida máxima según D.S. 66 Tabla VIII.', 'small')
M.row_dimensions[r + 3].height = 24; M.row_dimensions[r + 4].height = 24
firma_x(M, r + 5)
M.page_setup.fitToHeight = 1

# ---- Hoja 2: CÁLCULO DE CILINDROS ----
K2 = hoja_informe('CÁLCULO DE CILINDROS', 1)
put(K2, 1, 1, 12, 'CÁLCULO DE CILINDROS', 'title'); K2.row_dimensions[1].height = 24
r = encab(K2, 2) + 1
put(K2, r, 1, 12, '', 'band'); r += 2
put(K2, r, 1, 3, 'RESUMEN', 'hdr'); put(K2, r, 4, 2, 'CONSUMO', 'hdr'); put(K2, r, 7, 6, 'TABLA XVIII · RAZÓN DE VAPORIZACIÓN (kW)', 'hdr')
izq = [('Nivel de consumo', '=CILINDROS!B7&" · "&CILINDROS!B11', None), ('T° de cálculo (°C)', '=CILINDROS!B5', '0'), ('Potencia total instalada (kW)', '=CILINDROS!B4', '0.00'),
       ('Razón de vaporización (N cilindros)', '=CILINDROS!B10', '0'), ('Consumo diario (N cilindros)', '=CILINDROS!B16', '0')]
tab = [['T (°C)', '45 Int.', '45 Cont.', '15 Int.', '15 Cont.']] + [[t, XVIII[('45', 'Intermitente')][i], XVIII[('45', 'Continuo')][i], XVIII[('15', 'Intermitente')][i], XVIII[('15', 'Continuo')][i]] for i, t in enumerate(XVIII_T)]
for i in range(len(tab)):
    rr_ = r + 1 + i
    if i < len(izq): put(K2, rr_, 1, 3, izq[i][0], 'lbl'); put(K2, rr_, 4, 2, izq[i][1], 'numb' if i else 'valc', izq[i][2])
    for j, v in enumerate(tab[i]):
        put(K2, rr_, 7 + (0 if j == 0 else j + 1), 2 if j == 0 else 1, v, 'hdr2' if i == 0 else 'valc')
K2.conditional_formatting.add(f'I{r+2}:L{r+9}', FormulaRule(formula=[f'AND($G{r+2}=CILINDROS!$B$5,I${r+1}=CILINDROS!$B$6&IF(CILINDROS!$B$7="Intermitente"," Int."," Cont."))'], fill=PatternFill('solid', fgColor=PALX['nar']), font=Font(name=F, bold=True, color='FFFFFF')))
r = r + len(tab) + 2
put(K2, r, 1, 1, 'a)', 'b'); put(K2, r, 2, 4, 'Razón de Vaporización', 'hdr'); put(K2, r, 7, 6, 'TABLA RAZÓN DE VAPORIZACIÓN', 'hdr')
ra = [('N = P.T.I. / R.V.', None, None, '="N = Cantidad de cilindros tipo "&CILINDROS!B6'), ('P.T.I.', '=CILINDROS!B4', '0.00', 'P.T.I. = Potencia total instalada (kW)'),
      ('R.V.', '=CILINDROS!B8', '0', 'R.V. = Razón de vaporización según Tabla XVIII'), ('Resultado', '=CILINDROS!B9', '0.000', '="Se aproxima al entero superior: "&CILINDROS!B10')]
for i, (l, v, fm, leg) in enumerate(ra):
    rr_ = r + 1 + i
    if v is None: put(K2, rr_, 2, 4, l, 'lbl')
    else: put(K2, rr_, 2, 2, l, 'lbl'); put(K2, rr_, 4, 2, v, 'numb' if l == 'Resultado' else 'num', fm)
    put(K2, rr_, 7, 6, leg, 'small')
r = r + len(ra) + 2
put(K2, r, 1, 1, 'b)', 'b'); put(K2, r, 2, 4, 'Consumo Diario', 'hdr'); put(K2, r, 7, 6, 'TABLA CONSUMO DIARIO', 'hdr')
put(K2, r + 1, 2, 4, 'N = Cd × 20 / (13,96 × P)', 'lbl'); put(K2, r + 1, 7, 6, '="N = Cantidad de cilindros tipo "&CILINDROS!B6', 'small')
put(K2, r + 2, 2, 1, 'Cd', 'hdr2'); put(K2, r + 2, 3, 1, 'días', 'hdr2'); put(K2, r + 2, 4, 2, 'Resultado', 'hdr2'); put(K2, r + 2, 7, 6, '="Cd = Consumo diario Tabla XVII ("&DATOS!C34&", nivel "&CILINDROS!B12&")"', 'small')
put(K2, r + 3, 2, 1, '=CILINDROS!B13', 'num', '0.0'); put(K2, r + 3, 3, 1, '=TABLAS!H11', 'num', '0'); put(K2, r + 3, 4, 2, f'=B{r+3}*C{r+3}', 'num', '0.0'); put(K2, r + 3, 7, 6, '20 = Período estimado para el reemplazo de cilindros (días)', 'small')
put(K2, r + 4, 2, 1, 'Cilindro (kg)', 'hdr2'); put(K2, r + 4, 3, 1, 'Propano', 'hdr2'); put(K2, r + 4, 4, 2, 'Resultado', 'hdr2'); put(K2, r + 4, 7, 6, '13,96 = Poder calorífico del propano (kWh/kg)', 'small')
put(K2, r + 5, 2, 1, '=CILINDROS!B14', 'num', '0'); put(K2, r + 5, 3, 1, '=TABLAS!H9', 'num', '0.00'); put(K2, r + 5, 4, 2, f'=B{r+5}*C{r+5}', 'num', '0.0'); put(K2, r + 5, 7, 6, 'P = Contenido del cilindro de gas (kg)', 'small')
put(K2, r + 6, 2, 2, 'Resultado cilindros', 'lbl'); put(K2, r + 6, 4, 2, '=CILINDROS!B15', 'numb', '0.000'); put(K2, r + 6, 7, 6, '="Se aproxima al entero superior: "&CILINDROS!B16', 'small')
r = r + 8
put(K2, r, 1, 12, 'De los valores encontrados en las letras (a) y (b) se tomará el mayor, aproximándolo a un entero superior para determinar la cantidad de cilindros que se necesitarán (D.S. 66 art. 63.3.4).', 'txt'); K2.row_dimensions[r].height = 24
put(K2, r + 1, 1, 12, 'Este valor se debe multiplicar por dos: los cilindros en uso y los de respaldo o reposición (D.S. 66 art. 63.3.5).', 'txt')
put(K2, r + 3, 2, 2, 'Por lo tanto', 'txt'); put(K2, r + 3, 4, 1, '=CILINDROS!B17', 'numb', '0'); put(K2, r + 3, 5, 4, '="Cilindro(s) tipo "&CILINDROS!B6&" en uso"', 'txt')
put(K2, r + 4, 4, 1, '=CILINDROS!B17', 'numb', '0'); put(K2, r + 4, 5, 4, 'Cilindro(s) de respaldo', 'txt')
put(K2, r + 5, 2, 2, 'Total', 'b'); put(K2, r + 5, 4, 1, '=CILINDROS!B18', 'totn', '0'); put(K2, r + 5, 5, 4, 'Cilindros instalados', 'b')
put(K2, r + 6, 1, 12, '=IF(CILINDROS!B19="No aplica","",CILINDROS!B19)', 'b')
firma_x(K2, r + 7)
K2.page_setup.fitToHeight = 1

# ---- Hoja 3: INFORME O.C. 496 ----
O = hoja_informe('INFORME O.C. 496', 2)
put(O, 1, 1, 12, 'INFORME TÉCNICO DE LA INSTALACIÓN DE ARTEFACTOS A GAS O.C. N° 496/08', 'title'); O.row_dimensions[1].height = 24
r = encab(O, 2) + 1
NAO = 8
for i in range(NAO):
    a = A0 + i
    rec = f'IFERROR(MATCH(ARTEFACTOS!$I${a},RECINTOS!$A${R0}:$A${R0+NR-1},0),0)'
    rget = lambda col, fmt=None: f'=IF({rec}=0,"",INDEX({RCcol(col)},{rec}))'
    put(O, r, 1, 12, f'=IF(ARTEFACTOS!B{a}="","{i+1}.- Artefacto N° {i+1} (no declarado)","{i+1}.- Artefacto N° {i+1}")', 'sub'); r += 1
    datos_a = [('Artefacto', f'=IF(ARTEFACTOS!B{a}="","",ARTEFACTOS!B{a})', None), ('Marca', f'=IF(ARTEFACTOS!K{a}="","",ARTEFACTOS!K{a})', None),
               ('Serie', f'=IF(ARTEFACTOS!M{a}="","",ARTEFACTOS!M{a})', None), ('Tipo', f'=IF(ARTEFACTOS!G{a}="","",ARTEFACTOS!G{a}&" · "&ARTEFACTOS!H{a})', None),
               ('Modelo', f'=IF(ARTEFACTOS!L{a}="","",ARTEFACTOS!L{a})', None), ('Pot. nominal (kW)', f'=IF(ARTEFACTOS!C{a}="","",ARTEFACTOS!C{a})', '0.0'),
               ('Cert. aprobación', f'=IF(ARTEFACTOS!N{a}="","",ARTEFACTOS!N{a})', None), ('Tipo de gas', '=IF(DATOS!B17="LICUADO","GLP",IF(DATOS!B17="NATURAL","GN","GC"))', None)]
    for l, v, fm in datos_a: put(O, r, 1, 3, l, 'lblh'); put(O, r, 4, 4, v, 'valc' if fm else 'val', fm); r += 1
    r += 1
    put(O, r, 1, 12, f'{i+1}.1.- Recinto de instalación', 'sub'); r += 1
    put(O, r, 1, 3, 'Ubicación', 'lblh'); put(O, r, 4, 4, rget('B')); r += 1
    put(O, r, 1, 3, 'Volumen recinto', 'lblh'); put(O, r, 4, 1, rget('J'), 'num', '0.00'); put(O, r, 5, 1, 'm³', 'unit'); r += 1
    put(O, r, 1, 3, 'Volumen mínimo (artefacto)', 'lblh'); put(O, r, 4, 1, rget('N'), 'num', '0.00'); put(O, r, 5, 1, 'm³', 'unit'); put(O, r, 7, 2, rget('O'), 'ver'); put(O, r, 9, 2, 'Tabla XX / f.8', 'small'); VER_RULES(O, f'G{r}'); r += 1
    put(O, r, 1, 3, 'Ventilación', 'lblh'); put(O, r, 4, 4, f'=IF({rec}=0,"",INDEX({RCcol("F")},{rec})&" · requerida "&FIXED(INDEX({RCcol("P")},{rec}),0)&" cm²")'); put(O, r, 9, 2, rget('R'), 'ver'); put(O, r, 11, 2, 'Tabla XXI', 'small'); VER_RULES(O, f'I{r}'); r += 1
    put(O, r, 1, 3, 'Ventilación superior', 'lblh'); put(O, r, 4, 1, rget('G'), 'num', '0'); put(O, r, 5, 1, 'cm²', 'unit'); r += 1
    put(O, r, 1, 3, 'Ventilación inferior', 'lblh'); put(O, r, 4, 1, rget('H'), 'num', '0'); put(O, r, 5, 1, 'cm²', 'unit'); r += 1
    put(O, r, 1, 3, 'Protección del artefacto', 'b')
    put(O, r, 4, 9, f'=IF(ARTEFACTOS!B{a}="","",IF(ARTEFACTOS!G{a}="B","El artefacto se encuentra al exterior y cuenta con caseta para resguardarlo de las inclemencias del tiempo.","El artefacto se encuentra al interior del recinto; para este efecto no aplica."))', 'txt')
    O.row_dimensions[r].height = 24; r += 2
put(O, r, 1, 12, f'{NAO+1}.- Sistema de evacuación de gases producto de la combustión individual (evacuación individual y conductos de enlace)', 'sub'); r += 1
evl = [('Material del conducto:', 0, 3), ('Sección del conducto (ventilación a los 4 vientos):', 1, 5)]
for l, k, sp in evl: put(O, r, 1, sp, l, 'b'); put(O, r, 1 + sp, 12 - sp, f'={EV(k)}', 'txt'); r += 1
put(O, r, 1, 12, 'Diámetro interior mínimo según Tabla XXXIII (evacuación directa a fachada):', 'b'); r += 1
for i in range(NAO):
    a = A0 + i
    put(O, r, 1, 12, f'=IF(ARTEFACTOS!G{a}<>"B","",ARTEFACTOS!B{a}&": "&IF(ISNUMBER(ARTEFACTOS!O{a}),ARTEFACTOS!O{a}&" mm","no permitido descargar directo a fachada (potencia útil > 24,4 kW, art. 81.4.1)")&IF(ARTEFACTOS!J{a}="","  (calculado con potencia nominal; confirme la útil del fabricante)",""))', 'txt'); r += 1
put(O, r, 1, 12, 'Diseño del conducto:', 'sub'); r += 1
put(O, r, 1, 2, 'Sección:', 'b'); put(O, r, 3, 10, f'={EV(2)}', 'txt'); r += 1
put(O, r, 1, 4, 'Altura de la chimenea (tiro natural):', 'b'); put(O, r, 5, 8, f'={EV(3)}', 'txt'); O.row_dimensions[r].height = 24; r += 1
put(O, r, 1, 12, 'Distancias mínimas de seguridad:', 'sub'); r += 1
put(O, r, 1, 4, 'Ubicación de los terminales de conductos:', 'b'); put(O, r, 5, 8, f'={EV(4)}', 'txt'); r += 1
put(O, r, 1, 4, 'Distancia entre conductos (si corresponde):', 'b'); put(O, r, 5, 8, f'={EV(5)}', 'txt'); r += 1
put(O, r, 1, 12, 'Salida de gases a 40 cm de ventanas, aberturas de ventilación y paredes laterales; 40 cm de cornisas y aleros; 2,20 m del nivel de suelo exterior (D.S. 66 art. 81.4.1 g).', 'small'); r += 1
put(O, r, 1, 5, 'Especificaciones del sombrerete y justificación de su diseño:', 'b'); put(O, r, 6, 7, f'={EV(6)}', 'txt'); O.row_dimensions[r].height = 24; r += 1
put(O, r, 1, 4, 'Condiciones específicas del fabricante:', 'b'); put(O, r, 5, 8, f'={EV(7)}', 'txt'); O.row_dimensions[r].height = 24; r += 1
firma_x(O, r)

# ======================= VERIFICACIÓN =======================
V = wb.create_sheet('VERIFICACIÓN')
titulo(V, 'VERIFICACIÓN CONTRA FUENTES OFICIALES Y ABIERTAS', 'Cada fila recalcula con fórmulas de esta planilla un valor publicado. Tolerancia en la columna F.', 8)
head(V, 4, 1, ['Caso', 'Fuente', 'Cálculo', 'Valor publicado', 'Diferencia %', 'Tolerancia %', 'Estado'], [46, 34, 14, 14, 12, 12, 12])
casos = [
    ('GLP 3/4" Δp/L = 1 Pa/m → P (Mcal/h)', 'PROCOBRE Tabla 1', '=0.0017621*TABLAS!C7*SQRT(1)*TABLAS!B7^2.5', 18, 3),
    ('GLP 1" Δp/L = 25 Pa/m → P', 'PROCOBRE Tabla 1', '=0.0017621*TABLAS!C8*SQRT(25)*TABLAS!B8^2.5', 173, 3),
    ('GLP 2" Δp/L = 4 Pa/m → P', 'PROCOBRE Tabla 1', '=0.0017621*TABLAS!C11*SQRT(4)*TABLAS!B11^2.5', 434, 3),
    ('GLP 4" Δp/L = 25 Pa/m → P', 'PROCOBRE Tabla 1', '=0.0017621*TABLAS!C14*SQRT(25)*TABLAS!B14^2.5', 6608, 3),
    ('GN 3/4" Δp/L = 25 Pa/m → P', 'PROCOBRE Tabla 5 (RM)', '=0.0011916*TABLAS!C7*SQRT(25)*TABLAS!B7^2.5', 60, 3),
    ('GN 3" Δp/L = 4 Pa/m → P', 'PROCOBRE Tabla 5 (RM)', '=0.0011916*TABLAS!C13*SQRT(4)*TABLAS!B13^2.5', 853, 3),
    ('Ej.1: Δp 1 1/2", 360 Mcal/h, 10 m (Pa)', 'PROCOBRE p.62', '=10*(360/(0.0017621*TABLAS!C10*TABLAS!B10^2.5))^2', 130.207, 0.5),
    ('Ej.2: L máx 3", 1.093 Mcal/h, 150 Pa (m)', 'PROCOBRE p.63', '=150*(0.0017621*TABLAS!C13*TABLAS!B13^2.5/1093)^2', 49.98, 0.5),
    ('Ej.4: P 1 1/4", 20 m, 140 Pa (Mcal/h)', 'PROCOBRE p.63', '=0.0017621*TABLAS!C9*SQRT(140/20)*TABLAS!B9^2.5', 171, 1),
    ('Memoria original tramo 1-2 (Pa)', 'Excel base (C. Silva)', '=5*(27.52/(0.0017621*TABLAS!C7*TABLAS!B7^2.5))^2', 11.9408, 0.01),
    ('Memoria original tramo 2-3 (Pa)', 'Excel base (C. Silva)', '=3*(25.8/(0.0017621*TABLAS!C6*TABLAS!B6^2.5))^2', 39.0908, 0.01),
    ('Pole vs D.S.66 f.2 (GLP 1", 15 m, 50 kW) Δp f.2', 'D.S. 66 art. 45.2.9 e.1', '=1.5*15*(50/(TABLAS!H7*1800*93.78))^2/(26.04)^5', '=15*(50*0.86/(0.0017621*1800*2.604^2.5))^2', 1),
    ('Razón vaporización cil. 45, 0 °C, intermitente (kW)', 'D.S. 66 Tabla XVIII', f'=INDEX(TABLAS!{XVIII_VAL},1,4)', 34, 0),
    ('Problema 3 hotel: 66 Mcal/h / 24 → N', 'PROCOBRE p.47', '=ROUNDUP(66/24,0)', 3, 0),
    ('Tabla XXI directa, Pt = 32 kW (cm²)', 'D.S. 66 Tabla XXI', '=IF(32<=25,100,4*32)', 128, 0),
    ('Estufa 2 kW: volumen mínimo (m³)', 'D.S. 66 f.8', '=MAX(15,2/0.093)', 21.505, 0.01),
    ('Hermeticidad nueva GLP: presión de prueba (kPa)', 'D.S. 66 art. 78.3.5', '=1.5*2.75', 4.125, 0),
    ('Longitud equivalente: 2 codos 90° + 1 llave en 3/4" (m)', 'Relaciones L/D (tabla N°18)', '=(2*30+100)*TABLAS!B7/100', 3.1904, 0.01),
]
for i, (n, fu, f_, ex, tol) in enumerate(casos):
    r = 5 + i
    V.cell(r, 1, n); V.cell(r, 2, fu); V.cell(r, 3, f_).number_format = '0.000'; V.cell(r, 4, ex).number_format = '0.000'
    V.cell(r, 5, f'=ABS(C{r}-D{r})/ABS(D{r})*100').number_format = '0.00'
    V.cell(r, 6, tol); V.cell(r, 7, f'=IF(E{r}<=F{r},"OK","REVISAR")')
    for c in range(1, 8): V.cell(r, c).font = fN; V.cell(r, c).border = BOX
rlast = 5 + len(casos)
V.cell(rlast + 1, 1, 'Casos verificados OK').font = fB
out(V.cell(rlast + 1, 3), f'=COUNTIF(G5:G{rlast-1},"OK")&" / {len(casos)}"', None, True)
V.conditional_formatting.add(f'G5:G{rlast}', CellIsRule(operator='equal', formula=['"OK"'], font=Font(name=F, bold=True, color='006100'), fill=PatternFill('solid', fgColor='C6EFCE')))
V.cell(rlast + 3, 1, 'Las tablas PROCOBRE están redondeadas a enteros (tolerancia 3 %). La diferencia Pole vs f.2 (≈0,3 %) viene del redondeo de la constante 0,0017621.').font = fSmall

# ======================= AUDITORÍA =======================
U = wb.create_sheet('AUDITORÍA EXCEL BASE')
titulo(U, 'HALLAZGOS SOBRE LA MEMORIA DE CÁLCULO ORIGINAL', 'Revisión de "MEMORIA DE CALCULO REDES DE GAS BAJA PRESIÓN CARLOS SILVA.xlsx" contra el D.S. 66 y fuentes técnicas', 4)
head(U, 4, 1, ['N°', 'Hallazgo', 'Efecto', 'Corrección en esta planilla'], [5, 55, 45, 50])
hall = json.load(open(os.path.join(ROOT, 'data', 'auditoria.json'), encoding='utf-8'))
for i, h in enumerate(hall):
    r = 5 + i
    for j, v in enumerate([i + 1, h['hallazgo'], h['efecto'], h['correccion']]):
        c = U.cell(r, 1 + j, v); c.font = fN; c.alignment = WRAP; c.border = BOX
    U.row_dimensions[r].height = 62


# ======================= GRÁFICOS =======================
GR = wb.create_sheet('GRÁFICOS')
titulo(GR, 'GRÁFICOS DE LA RED', 'Pérdida de presión acumulada por tramo frente al admisible (D.S. 66 Tabla VIII) y velocidad por tramo.', 6)
head(GR, 4, 1, ['Tramo', 'Δp acumulada (Pa)', 'Δp admisible (Pa)', 'Velocidad (m/s)'], [10, 18, 18, 16])
for i in range(NT):
    r = 5 + i; s_ = T0 + i
    GR.cell(r, 1, f'=IF(TRAMOS!C{s_}="","",TRAMOS!A{s_}&"")')
    GR.cell(r, 2, f'=IF(TRAMOS!C{s_}="","",TRAMOS!X{s_})').number_format = '0.00'
    GR.cell(r, 3, f'=IF(TRAMOS!C{s_}="","",{DPMAX})').number_format = '0'
    GR.cell(r, 4, f'=IF(TRAMOS!C{s_}="","",TRAMOS!Z{s_})').number_format = '0.00'
nr = f'=COUNTIF(TRAMOS!C{T0}:C{T0+NT-1},"<>")'
bc = BarChart(); bc.type = 'col'; bc.title = 'Pérdida acumulada por tramo vs. admisible'; bc.y_axis.title = 'Pa'; bc.x_axis.title = 'Tramo'
bc.add_data(Reference(GR, min_col=2, min_row=4, max_row=4 + 12), titles_from_data=True)
bc.set_categories(Reference(GR, min_col=1, min_row=5, max_row=4 + 12))
bc.series[0].graphicalProperties.solidFill = '21A9D8'
lc = LineChart(); lc.add_data(Reference(GR, min_col=3, min_row=4, max_row=4 + 12), titles_from_data=True)
lc.series[0].graphicalProperties.line.solidFill = 'E8772A'; lc.series[0].graphicalProperties.line.width = 28000
bc += lc
for ch in (bc,):
    ch.height = 9; ch.width = 18; ch.roundedCorners = False; ch.legend.position = 'b'; ch.legend.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
GR.add_chart(bc, 'F4')
vc = BarChart(); vc.type = 'col'; vc.title = 'Velocidad por tramo (m/s)'; vc.y_axis.title = 'm/s'
vc.add_data(Reference(GR, min_col=4, min_row=4, max_row=4 + 12), titles_from_data=True); vc.set_categories(Reference(GR, min_col=1, min_row=5, max_row=4 + 12))
vc.series[0].graphicalProperties.solidFill = '1B2A4A'; vc.height = 7; vc.width = 18; vc.roundedCorners = False; vc.legend = None; vc.x_axis.delete = False; vc.y_axis.delete = False
GR.add_chart(vc, 'F23')
GR.page_setup.orientation = 'landscape'; GR.sheet_properties.pageSetUpPr.fitToPage = True; GR.page_setup.fitToWidth = 1; GR.page_setup.fitToHeight = 1
GR['A36'] = 'Los gráficos muestran los primeros 12 tramos de la hoja TRAMOS.'; GR['A36'].font = fSmall

# ======================= EJERCICIOS =======================
EJ = json.load(open(os.path.join(ROOT, 'data', 'ejercicios.json'), encoding='utf-8'))
EX = wb.create_sheet('EJERCICIOS')
titulo(EX, 'EJERCICIOS RESUELTOS — INSTALADOR CLASE 3', 'Resueltos con el mismo motor de cálculo y verificados con pruebas automáticas. Para recalcular, copie los datos en DATOS, ARTEFACTOS, TRAMOS y RECINTOS, o use "Cargar ejercicio" en la web.', 3)
EX.column_dimensions['A'].width = 8; EX.column_dimensions['B'].width = 26; EX.column_dimensions['C'].width = 110
r = 4
for e in EJ:
    EX.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = EX.cell(r, 1, f"{e['id']} · {e['titulo']}  ({e['tema']})"); c.font = Font(name=F, size=11, bold=True, color='FFFFFF'); c.fill = fillH; r += 1
    for lab, val in [('Enunciado', e['enunciado'])] + [(f'Paso {i+1}', x) for i, x in enumerate(e['pasos'])] + [('Respuesta', e['respuesta']), ('Ojo', e['ojo'])]:
        EX.cell(r, 2, lab).font = fB
        cc = EX.cell(r, 3, val); cc.alignment = WRAP; cc.font = fB if lab == 'Respuesta' else fN
        if lab == 'Respuesta': cc.fill = PatternFill('solid', fgColor='FCEBDD')
        if lab == 'Ojo': cc.fill = PatternFill('solid', fgColor='FDECEA')
        EX.row_dimensions[r].height = max(15, 15 * (len(val) // 120 + 1)); r += 1
    r += 1

# ======================= AUTOEVALUACIÓN y GLOSARIO =======================
APR = json.load(open(os.path.join(ROOT, 'data', 'aprendizaje.json'), encoding='utf-8'))
AQ = wb.create_sheet('AUTOEVALUACIÓN')
titulo(AQ, 'AUTOEVALUACIÓN', 'Elija su respuesta en la columna amarilla (lista desplegable). La planilla corrige y explica.', 5)
head(AQ, 4, 1, ['N°', 'Pregunta', 'Su respuesta', 'Resultado', 'Explicación'], [5, 60, 26, 14, 70])
for i, (q, ops, ok, ex) in enumerate(APR['quiz']):
    r = 5 + i
    AQ.cell(r, 1, i + 1); AQ.cell(r, 2, q).alignment = WRAP; inp(AQ.cell(r, 3))
    v = DataValidation(type='list', formula1='"' + ','.join(o.replace(',', '.') for o in ops) + '"', allow_blank=True); AQ.add_data_validation(v); v.add(f'C{r}')
    AQ.cell(r, 7, ops[ok].replace(',', '.'))
    AQ.cell(r, 4, f'=IF(C{r}="","",IF(C{r}=G{r},"CORRECTO","REVISAR"))').font = fB
    AQ.cell(r, 5, f'=IF(C{r}="","",IF(C{r}=G{r},"","Respuesta: "&G{r}&". ")&"{ex}")').alignment = WRAP
    AQ.row_dimensions[r].height = 30
AQ.column_dimensions['G'].hidden = True
n = len(APR['quiz'])
AQ.cell(6 + n, 2, 'Puntaje').font = fB; out(AQ.cell(6 + n, 3), f'=COUNTIF(D5:D{4+n},"CORRECTO")&" / {n}"', None, True)
AQ.conditional_formatting.add(f'D5:D{4+n}', CellIsRule(operator='equal', formula=['"CORRECTO"'], font=Font(name=F, bold=True, color='1B7F3B')))
AQ.conditional_formatting.add(f'D5:D{4+n}', CellIsRule(operator='equal', formula=['"REVISAR"'], font=Font(name=F, bold=True, color='C0392B')))
GL = wb.create_sheet('GLOSARIO')
titulo(GL, 'GLOSARIO D.S. 66 — INSTALACIONES INTERIORES DE GAS', 'Términos usados en la memoria de cálculo y en el curso de Instalador Clase 3.', 2)
head(GL, 4, 1, ['Término', 'Definición'], [32, 110])
for i, (t, d) in enumerate(APR['glosario']):
    GL.cell(5 + i, 1, t).font = fB; c = GL.cell(5 + i, 2, d); c.alignment = WRAP; c.font = fN

# ======================= INSTRUCCIONES =======================
H = wb.create_sheet('INSTRUCCIONES', 0)
titulo(H, 'GasBP Chile · GeoIAN — CÓMO USAR ESTA PLANILLA', 'Calculadora web equivalente y código verificable: github.com/ayam-arias/gasbp-chile', 2)
H.column_dimensions['A'].width = 6; H.column_dimensions['B'].width = 110
pasos = ['DATOS: complete antecedentes, tipo de gas, datos de cilindros y textos del sistema de evacuación. Deje vacía una entrada para usar el valor normativo.',
         'ARTEFACTOS: cada artefacto con su potencia nominal (kW), nodo, tipo A/B/C, recinto y datos de placa (marca, modelo, serie, certificado).',
         'TRAMOS: red "desde nodo → hasta nodo" (nodo 1 = medidor/regulador), largo real, diámetro o "AUTO" y cantidad de accesorios.',
         'RECINTOS: dimensiones y ventilaciones de cada recinto; se verifica el volumen (Tabla XX, f.8) y la ventilación (Tablas XXI y XXII).',
         'CILINDROS y HERMETICIDAD: hojas de cálculo según el D.S. 66 art. 63 y 78.3.5 y el protocolo de la Res. 1250.',
         'INFORME (formato de la memoria original): hojas "MEMORIA DE CÁLCULO", "CÁLCULO DE CILINDROS" e "INFORME O.C. 496", listas para imprimir y firmar.',
         'GRÁFICOS: pérdida acumulada y velocidad por tramo. EJERCICIOS, AUTOEVALUACIÓN y GLOSARIO: material de estudio.',
         'VERIFICACIÓN: contraste automático con tablas oficiales y ejemplos publicados. AUDITORÍA: diferencias con la memoria original.',
         'Celdas amarillas con texto azul = entrada · celestes = cálculo. No sobrescriba las celdas celestes.']
for i, p_ in enumerate(pasos):
    H.cell(4 + i, 1, i + 1).font = fB; c = H.cell(4 + i, 2, p_); c.font = fN; c.alignment = WRAP
    H.row_dimensions[4 + i].height = 30
H.cell(14, 2, 'Herramienta de apoyo para estudio y diseño. El proyecto debe ser firmado por un instalador autorizado SEC y certificado por una entidad autorizada (Res. Ex. SEC 1250/2009).').font = fSmall

order = ['INSTRUCCIONES', 'DATOS', 'ARTEFACTOS', 'TRAMOS', 'RECINTOS', 'CILINDROS', 'HERMETICIDAD', 'MEMORIA DE CÁLCULO', 'CÁLCULO DE CILINDROS', 'INFORME O.C. 496', 'GRÁFICOS', 'EJERCICIOS', 'AUTOEVALUACIÓN', 'GLOSARIO', 'VERIFICACIÓN', 'AUDITORÍA EXCEL BASE', 'TABLAS']
wb._sheets = [wb[n] for n in order]
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name != F:
                c.font = Font(name=F, size=c.font.size if c.font else 10, bold=c.font.bold if c.font else False,
                              italic=c.font.italic if c.font else False, color=c.font.color if c.font else None)
wb.active = 0
out_path = os.path.join(HERE, 'Memoria_Calculo_Gas_BP.xlsx')
wb.save(out_path)
print('OK', out_path)
