# Genera la planilla "Memoria de Cálculo Inteligente — Red de gas baja presión"
# Uso: python excel/build_excel.py  (salida: excel/Memoria_Calculo_Gas_BP.xlsx)
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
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
fT = Font(name=F, size=14, bold=True, color='FFFFFF'); fH = Font(name=F, size=10, bold=True, color='FFFFFF')
fIn = Font(name=F, size=10, color='0000FF'); fLink = Font(name=F, size=10, color='008000')
fSmall = Font(name=F, size=8, italic=True, color='555555')
fillT = PatternFill('solid', fgColor='0B3954'); fillH = PatternFill('solid', fgColor='1F6F8B')
fillIn = PatternFill('solid', fgColor='FFF2CC'); fillOut = PatternFill('solid', fgColor='E2F0D9')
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
       'Celdas amarillas con texto azul = datos de entrada. Celdas verdes = calculadas. Base: D.S. N°66/2007 SEC · Verificable con hoja VERIFICACIÓN', 6)
D.column_dimensions['A'].width = 42; D.column_dimensions['B'].width = 30; D.column_dimensions['C'].width = 18
D.column_dimensions['D'].width = 60
D['A3'] = 'I.- ANTECEDENTES DEL PROYECTO'; D['A3'].font = fB
labels = ['Nombre del proyecto', 'Propietario', 'Dirección', 'Comuna', 'Instalador responsable', 'N° Registro SEC / Clase', 'Fecha']
vals = [ej['proyecto'], 'Propietario de ejemplo', 'Dirección de ejemplo', ej['comuna'], 'Nombre instalador', 'Clase 3', '2026-12-20']
for i, (l, v) in enumerate(zip(labels, vals)):
    D.cell(4 + i, 1, l).font = fN; inp(D.cell(4 + i, 2), v)
D['A12'] = 'II.- GAS Y PARÁMETROS DE DISEÑO'; D['A12'].font = fB
head(D, 13, 1, ['Parámetro', 'Entrada (vacío = norma)', 'Valor usado', 'Origen'])
inp(D['B14'], ej['gas']); D['A14'] = 'Tipo de gas (LICUADO / NATURAL / CIUDAD)'
out(D['C14'], f'=INDEX(TABLAS!$B$19:$B$21,MATCH(B14,TABLAS!{GAS_KEYS},0))')
D['D14'] = f'=INDEX(TABLAS!$I$19:$I$21,MATCH(B14,TABLAS!{GAS_KEYS},0))'
params = [('Presión de entrada (kPa)', 4, '0.00'), ('Pérdida de presión admisible (Pa)', 5, '0'),
          ('Poder calorífico superior (Mcal/m³)', 6, '0.00'), ('Densidad relativa d (aire = 1)', 7, '0.00')]
for i, (l, col, fmt) in enumerate(params):
    r = 15 + i
    D.cell(r, 1, l); inp(D.cell(r, 2))
    out(D.cell(r, 3), f'=IF(B{r}="",INDEX(TABLAS!${CL(col)}$19:${CL(col)}$21,MATCH($B$14,TABLAS!{GAS_KEYS},0)),B{r})', fmt)
D['D15'] = 'D.S. 67: presiones de servicio en baja presión'
D['D16'] = 'D.S. 66 Tabla VIII (GLP 150 Pa · GN y GC 120 Pa)'
D['D17'] = 'Ingresar el PCS del gas a distribuir (D.S. 20/2008) si difiere'
D['D18'] = 'Solo afecta f.2 D.S.66, caudal y altura'
D['A19'] = 'Constante fórmula de Pole modificada'
out(D['C19'], f'=INDEX(TABLAS!$C$19:$C$21,MATCH($B$14,TABLAS!{GAS_KEYS},0))', '0.0000000'); D['D19'] = 'PROCOBRE p.61'
D['A20'] = 'PCS (MJ/m³) para f.2 D.S. 66'
out(D['C20'], '=IF(B17="",INDEX(TABLAS!$H$19:$H$21,MATCH($B$14,TABLAS!$A$19:$A$21,0)),B17*4.1868)', '0.00')
D['A21'] = 'Incremento por accesorios (% de longitud)'; inp(D['B21'], 0); out(D['C21'], '=B21/100', '0%')
D['D21'] = 'D.S.66 45.2.9 c.2: considerar longitud y accesorios. 0 % reproduce la memoria original'
D['A22'] = 'Factor de simultaneidad'; inp(D['B22'], 1); out(D['C22'], '=IF(B22="",1,B22)', '0.00')
D['D22'] = 'D.S.66 b.2: vivienda = 1,0 · Tabla VII solo para matrices de varias viviendas'

D['A24'] = 'III.- DATOS PARA CÁLCULO DE CILINDROS (D.S. 66 art. 63)'; D['A24'].font = fB
head(D, 25, 1, ['Parámetro', 'Entrada', 'Valor usado', 'Origen'])
D['A26'] = 'Superficie construida (m²)'; inp(D['B26'], 45); out(D['C26'], '=B26', '0')
D['A27'] = 'Temperatura de cálculo (°C) — vacío = por comuna'; inp(D['B27'])
out(D['C27'], f'=IF(B27="",IFERROR(INDEX(TABLAS!{COMT},MATCH(B7,TABLAS!{COM},0)),5),B27)', '0')
D['D27'] = 'Tabla de comunas (NCh1079 + 5 °C). Valores admitidos: 15 a -20 en pasos de 5'
D['A28'] = 'Tipo de cilindro (45 ó 15)'; inp(D['B28'], 45); out(D['C28'], '=B28&""')
D['A29'] = 'Contenido del cilindro (kg) — vacío = tipo'; inp(D['B29']); out(D['C29'], '=IF(B29="",VALUE(C28),B29)', '0')
D['A30'] = 'Régimen de consumo'; inp(D['B30'], 'Intermitente'); out(D['C30'], '=B30')
D['D30'] = 'Doméstico: intermitente · Comercial/industrial: continuo'
D['A31'] = 'Combinación de artefactos (Tabla XVII)'; inp(D['B31'], 'Calefón y Cocina'); out(D['C31'], '=B31')
D['D31'] = 'La memoria original usó "Calefón y Cocina" (8,1 kW/día) aunque declara calefón + estufa'

dv = lambda f: DataValidation(type='list', formula1=f, allow_blank=True)
v1 = dv('"LICUADO,NATURAL,CIUDAD"'); D.add_data_validation(v1); v1.add('B14')
v2 = dv(f'TABLAS!{COM}'); D.add_data_validation(v2); v2.add('B7')
v3 = dv('"45,15"'); D.add_data_validation(v3); v3.add('B28')
v4 = dv('"Intermitente,Continuo"'); D.add_data_validation(v4); v4.add('B30')
v5 = dv(f'TABLAS!{COMBOS}'); D.add_data_validation(v5); v5.add('B31')
v6 = dv('"15,10,5,0,-5,-10,-15,-20"'); D.add_data_validation(v6); v6.add('B27')
for row in D.iter_rows(min_row=3, max_col=4):
    for c in row:
        if c.font.name != F: c.font = fN
for r in range(14, 32):
    D.cell(r, 4).font = fSmall; D.cell(r, 4).alignment = WRAP

# named references (as plain cell refs)
GAS_C, P_KPA, DPMAX, PCS, DREL, PCS_MJ, ACC, FS = ('DATOS!$C$19', 'DATOS!$C$15', 'DATOS!$C$16', 'DATOS!$C$17',
                                                     'DATOS!$C$18', 'DATOS!$C$20', 'DATOS!$C$21', 'DATOS!$C$22')

# ======================= ARTEFACTOS =======================
A = wb.create_sheet('ARTEFACTOS', 1)
titulo(A, 'ARTEFACTOS A GAS', 'Ingrese cada artefacto con su potencia nominal (placa del fabricante, D.S.66 b.1) y el nodo de la red donde se conecta. Use números para los nodos.', 8)
head(A, 5, 1, ['ID', 'Artefacto', 'Potencia (kW)', 'Nodo', 'Potencia (Mcal/h)', 'Ruta al abastecimiento'], [8, 26, 14, 9, 16, 34])
NA, A0 = 20, 6
NT, T0 = 30, 6
TR_B = f'TRAMOS!$B${T0}:$B${T0+NT-1}'; TR_C = f'TRAMOS!$C${T0}:$C${T0+NT-1}'
ANC = 15
for i in range(NA):
    r = A0 + i
    for c in range(1, 5): inp(A.cell(r, c))
    if i < len(ej['artefactos']):
        a = ej['artefactos'][i]
        A.cell(r, 1, a['id']); A.cell(r, 2, a['nombre']); A.cell(r, 3, a['kW']); A.cell(r, 4, int(a['nodo']))
    out(A.cell(r, 5), f'=IF(C{r}="","",C{r}*TABLAS!$H$5)', NUM)
    # ancestros en columnas H..V
    A.cell(r, 8, f'=IF(D{r}="","",D{r})')
    for k in range(1, ANC):
        prev = CL(8 + k - 1)
        A.cell(r, 8 + k, f'=IF({prev}{r}="","",IFERROR(INDEX({TR_B},MATCH({prev}{r},{TR_C},0)),""))')
    parts = '&"/"&'.join(f'{CL(8+k)}{r}' for k in range(ANC))
    out(A.cell(r, 6), f'=IF(D{r}="","","/"&{parts}&"/")')
A.cell(5, 8, 'Ancestros (auxiliar) →').font = fSmall
A.cell(A0 + NA, 2, 'TOTAL').font = fB
out(A.cell(A0 + NA, 3), f'=SUM(C{A0}:C{A0+NA-1})', '0.00', True)
out(A.cell(A0 + NA, 5), f'=SUM(E{A0}:E{A0+NA-1})', '0.00', True)
A['A3'] = 'Tipos usuales: Calefón, Cocina, Estufa, Horno, Freidora, Anafe, Caldera. Potencia en kW (1 kW = 0,86 Mcal/h).'; A['A3'].font = fSmall
for c in range(8, 8 + ANC): A.column_dimensions[CL(c)].width = 5
ART_KW = f'ARTEFACTOS!$C${A0}:$C${A0+NA-1}'; ART_RUTA = f'ARTEFACTOS!$F${A0}:$F${A0+NA-1}'

# ======================= TRAMOS =======================
S = wb.create_sheet('TRAMOS', 2)
titulo(S, 'CÁLCULO DE TUBERÍAS POR TRAMO — FÓRMULA DE POLE MODIFICADA + VERIFICACIÓN D.S. 66 f.2',
       'Δp = L·[P/(C·K·D^2,5)]² (P Mcal/h, D cm, L m). La potencia de cada tramo se suma automáticamente aguas abajo. Diámetro "AUTO" = menor diámetro comercial que cumple la pérdida unitaria de diseño.', 22)
hdr = ['Tramo', 'Desde nodo', 'Hasta nodo', 'Longitud (m)', 'Diámetro (selección)', 'Desnivel h (m)',
       'Long. cálculo (m)', 'Potencia (kW)', 'Potencia (Mcal/h)', 'Diámetro sugerido', 'Diámetro usado',
       'D int (cm)', 'K', 'Δp Pole (Pa)', 'Δp D.S.66 f.2 (Pa)', 'Δp altura (Pa)', 'Δp acumulada (Pa)',
       'Caudal (m³/h)', 'Velocidad (m/s)', 'Presión final (Pa)', 'Verificación', 'Long. acumulada (m)', 'Ruta']
head(S, 5, 1, hdr, [8, 9, 9, 10, 12, 10, 10, 10, 11, 11, 11, 9, 8, 11, 11, 10, 12, 10, 10, 11, 13, 11, 22])
S.row_dimensions[5].height = 42
S['A3'] = 'Pérdida unitaria de diseño (Pa/m) = Δp admisible / longitud de la ruta más larga:'; S['A3'].font = fB
out(S['J3'], f'=IFERROR({DPMAX}/MAX($V${T0}:$V${T0+NT-1}),0)', '0.00', True)
S['K3'] = 'Ruta crítica (m):'; S['K3'].font = fB
out(S['M3'], f'=MAX($V${T0}:$V${T0+NT-1})', '0.00', True)
vd = DataValidation(type='list', formula1=f'TABLAS!$F$5:$F$15', allow_blank=True); S.add_data_validation(vd)
X0 = 25  # columna inicial ancestros (Y)
rng = lambda col: f'${col}${T0}:${col}${T0+NT-1}'
for i in range(NT):
    r = T0 + i
    for c in range(1, 7): inp(S.cell(r, c))
    vd.add(f'E{r}')
    if i < len(ej['tramos']):
        t = ej['tramos'][i]
        S.cell(r, 1, t['id']); S.cell(r, 2, int(t['desde'])); S.cell(r, 3, int(t['hasta'])); S.cell(r, 4, t['L'])
        S.cell(r, 5, t['diam'] + '"')
    e = f'$C{r}=""'
    S.cell(r, 7, f'=IF({e},0,D{r}*(1+{ACC}))')
    S.cell(r, 8, f'=IF({e},0,SUMPRODUCT({ART_KW}*ISNUMBER(SEARCH("/"&C{r}&"/",{ART_RUTA})))*{FS})')
    S.cell(r, 9, f'=H{r}*TABLAS!$H$5')
    S.cell(r, 10, f'=IF({e},"",INDEX(TABLAS!{TUB},MIN(10,COUNTIF(TABLAS!{TUB_KD},"<"&I{r}/({GAS_C}*SQRT($J$3)))+1)))')
    S.cell(r, 11, f'=IF({e},"",IF(OR(E{r}="",E{r}="AUTO"),J{r},E{r}&""))')
    S.cell(r, 12, f'=IF({e},0,INDEX(TABLAS!{TUB_D},MATCH(K{r},TABLAS!{TUB},0)))')
    S.cell(r, 13, f'=IF({e},0,INDEX(TABLAS!{TUB_K},MATCH(K{r},TABLAS!{TUB},0)))')
    S.cell(r, 14, f'=IF({e},0,G{r}*(I{r}/({GAS_C}*M{r}*L{r}^2.5))^2)')
    S.cell(r, 15, f'=IF({e},0,{DREL}*G{r}*(H{r}/(TABLAS!$H$7*M{r}*{PCS_MJ}))^2/(L{r}*10)^5)')
    S.cell(r, 16, f'=IF(OR({e},F{r}=""),0,12*(1-{DREL})*F{r})')
    S.cell(r, 23, f'=IF({e},"","/"&' + '&"/"&'.join(f'{CL(X0+k)}{r}' for k in range(ANC)) + '&"/")')
    S.cell(r, 17, f'=IF({e},0,SUMPRODUCT(({rng("N")}+{rng("P")})*({rng("C")}<>"")*ISNUMBER(SEARCH("/"&{rng("C")}&"/",W{r}))))')
    S.cell(r, 22, f'=IF({e},0,SUMPRODUCT({rng("G")}*({rng("C")}<>"")*ISNUMBER(SEARCH("/"&{rng("C")}&"/",W{r}))))')
    S.cell(r, 18, f'=IF({e},0,I{r}/{PCS})')
    S.cell(r, 19, f'=IF({e},0,R{r}/(PI()*(L{r}/100)^2/4)/3600)')
    S.cell(r, 20, f'=IF({e},0,{P_KPA}*1000-Q{r})')
    S.cell(r, 21, f'=IF({e},"",IF(Q{r}<={DPMAX},"CUMPLE","NO CUMPLE"))')
    S.cell(r, X0, f'=IF({e},"",C{r})')
    for k in range(1, ANC):
        prev = CL(X0 + k - 1)
        S.cell(r, X0 + k, f'=IF({prev}{r}="","",IFERROR(INDEX($B${T0}:$B${T0+NT-1},MATCH({prev}{r},$C${T0}:$C${T0+NT-1},0)),""))')
    for c in range(7, 24):
        cell = S.cell(r, c); cell.fill = fillOut; cell.border = BOX; cell.font = fN
        cell.number_format = NUM if c not in (10, 11, 21, 23) else '@'
    S.cell(r, 13).number_format = '0;-0;;@'; S.cell(r, 20).number_format = '#,##0.0;-#,##0.0;;@'
    S.cell(r, 18).number_format = '0.000;-0.000;;@'; S.cell(r, 12).number_format = '0.000;-0.000;;@'
for c in range(X0, X0 + ANC): S.column_dimensions[CL(c)].width = 4
S.cell(4, X0, 'Ancestros (auxiliar)').font = fSmall
S.conditional_formatting.add(f'U{T0}:U{T0+NT-1}', CellIsRule(operator='equal', formula=['"NO CUMPLE"'], font=Font(name=F, bold=True, color='C00000'), fill=PatternFill('solid', fgColor='F8CBAD')))
S.conditional_formatting.add(f'U{T0}:U{T0+NT-1}', CellIsRule(operator='equal', formula=['"CUMPLE"'], font=Font(name=F, bold=True, color='006100')))
S.freeze_panes = 'D6'

# ======================= CILINDROS =======================
C = wb.create_sheet('CILINDROS', 3)
titulo(C, 'CÁLCULO DE CILINDROS DE GLP — D.S. 66 ARTÍCULO 63', 'Aplica solo a abastecimiento con cilindros portátiles de GLP (tipo 15 ó 45).', 5)
C.column_dimensions['A'].width = 52; C.column_dimensions['B'].width = 18; C.column_dimensions['C'].width = 60
rows = [
    ('Potencia instalada total PIT (kW)', f'=ARTEFACTOS!C{A0+NA}', '0.00', 'Suma de potencias nominales (art. 63.3.1)'),
    ('Temperatura de cálculo (°C)', '=DATOS!C27', '0', 'Por comuna o ingresada'),
    ('Tipo de cilindro', '=DATOS!C28', '@', ''),
    ('Régimen de consumo', '=DATOS!C30', '@', ''),
    ('a) Razón de vaporización Rv (kW) — Tabla XVIII', f'=INDEX(TABLAS!{XVIII_VAL},MATCH(B6&"|"&B7,TABLAS!{XVIII_KEYS},0),MATCH(B5,TABLAS!{XVIII_TROW},0))', '0', 'D.S. 66 Tabla XVIII'),
    ('N = PIT / Rv (exacto)  — f.6', '=B4/B8', '0.000', ''),
    ('N por vaporización (entero superior)', '=ROUNDUP(B9-1E-9,0)', '0', 'Art. 63.3.1'),
    ('Nivel de consumo según superficie — Tabla XVI', '=IF(DATOS!C26<50,"Bajo",IF(DATOS!C26<=75,"Medio","Alto"))', '@', '< 50 m² Bajo · 50–75 Medio · > 75 Alto'),
    ('Nivel usado en Tabla XVII', f'=IF(INDEX(TABLAS!{XVII_VAL},MATCH(DATOS!C31&"|"&B11,TABLAS!{XVII_KEYS},0),1)="","Medio",B11)', '@', 'Si la combinación no tabula "Bajo" se usa "Medio"'),
    ('b) Consumo diario Cd (kW/día) — Tabla XVII', f'=INDEX(TABLAS!{XVII_VAL},MATCH(DATOS!C31&"|"&B12,TABLAS!{XVII_KEYS},0),MATCH(MIN(B5,10),TABLAS!{XVII_TROW},0))', '0.0', 'Tabla XVII (máx. columna 10 °C)'),
    ('Contenido del cilindro p (kg)', '=DATOS!C29', '0', ''),
    ('N = Cd × 20 / (13,96 × p) (exacto) — f.7', '=B13*TABLAS!H11/(TABLAS!H9*B14)', '0.000', 'Art. 63.3.2'),
    ('N por consumo (entero superior)', '=ROUNDUP(B15-1E-9,0)', '0', ''),
    ('N seleccionado = máximo de a) y b)', '=MAX(B10,B16)', '0', 'Art. 63.3.4'),
    ('CANTIDAD TOTAL DE CILINDROS (en uso + reposición)', '=2*B17', '0', 'Art. 63.3.5: se duplica el valor seleccionado'),
    ('Verificación cilindros tipo 15', '=IF(B6="15",IF(B17>2,"NO CUMPLE: máx. 2 cilindros tipo 15 en descarga (art. 62.5)","CUMPLE art. 62.5"),"No aplica")', '@', ''),
]
head(C, 3, 1, ['Concepto', 'Valor', 'Referencia'])
for i, (l, f, fmt, ref) in enumerate(rows):
    r = 4 + i
    C.cell(r, 1, l).font = fN; out(C.cell(r, 2), f, fmt, bold=(r == 18)); C.cell(r, 3, ref).font = fSmall
    C.cell(r, 1).border = BOX
C['B18'].fill = PatternFill('solid', fgColor='C6E0B4')

# ======================= INFORME =======================
I = wb.create_sheet('INFORME', 4)
titulo(I, 'INFORME DE RESULTADOS — MEMORIA DE CÁLCULO DE GAS EN BAJA PRESIÓN', 'Resumen automático. Imprimible (Archivo → Imprimir → Ajustar a una página de ancho).', 8)
widths = [16, 12, 12, 12, 14, 14, 14, 16]
for i, w in enumerate(widths): I.column_dimensions[CL(i + 1)].width = w
info = [('Proyecto', '=DATOS!B4'), ('Propietario', '=DATOS!B5'), ('Dirección', '=DATOS!B6&", "&DATOS!B7'),
        ('Instalador', '=DATOS!B8&" · "&DATOS!B9'), ('Fecha', '=DATOS!B10'), ('Gas', '=DATOS!C14'),
        ('Presión entrada', '=FIXED(DATOS!C15,2,TRUE)&" kPa"'), ('Δp admisible', '=DATOS!C16&" Pa (D.S. 66 Tabla VIII)"'),
        ('Potencia total', f'=FIXED(ARTEFACTOS!C{A0+NA},2,TRUE)&" kW = "&FIXED(ARTEFACTOS!E{A0+NA},2,TRUE)&" Mcal/h"'),
        ('Tipo instalación', f'=IF(ARTEFACTOS!C{A0+NA}<=60,"Tipo 3 (≤ 60 kW) — Instalador Clase 3 (D.S. 191)","Tipo 2 (> 60 kW) — Instalador Clase 2 o 1 (D.S. 191)")'),
        ('Δp máx. de la red', f'=FIXED(MAX(TRAMOS!Q{T0}:Q{T0+NT-1}),2,TRUE)&" Pa  ("&FIXED(100*MAX(TRAMOS!Q{T0}:Q{T0+NT-1})/DATOS!C16,0,TRUE)&" %"&" del admisible)"'),
        ('Velocidad máxima', f'=FIXED(MAX(TRAMOS!S{T0}:S{T0+NT-1}),2,TRUE)&" m/s"'),
        ('Cilindros GLP', '=IF(DATOS!B14="LICUADO",CILINDROS!B18&" cilindros tipo "&CILINDROS!B6&" ("&CILINDROS!B17&" en uso + "&CILINDROS!B17&" de reposición)","No aplica (gas de red)")'),
        ('RESULTADO', f'=IF(COUNTIF(TRAMOS!U{T0}:U{T0+NT-1},"NO CUMPLE")=0,"LA RED CUMPLE LA PÉRDIDA DE PRESIÓN ADMISIBLE","LA RED NO CUMPLE: aumente diámetros en los tramos marcados")')]
for i, (l, f) in enumerate(info):
    r = 4 + i
    I.cell(r, 1, l).font = fB
    I.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
    out(I.cell(r, 2), f, None, bold=(l == 'RESULTADO'))
I.conditional_formatting.add('B17', FormulaRule(formula=['ISNUMBER(SEARCH("NO CUMPLE",B17))'], fill=PatternFill('solid', fgColor='F8CBAD'), font=Font(name=F, bold=True, color='C00000')))
r = 20
I.cell(r - 1, 1, 'DETALLE POR TRAMO').font = fB
head(I, r, 1, ['Tramo', 'Nodos', 'L (m)', 'Diámetro', 'P (Mcal/h)', 'Δp tramo (Pa)', 'Δp acum. (Pa)', 'Verificación'])
for i in range(NT):
    rr_ = r + 1 + i; s = T0 + i
    f = [f'=IF(TRAMOS!C{s}="","",TRAMOS!A{s})', f'=IF(TRAMOS!C{s}="","",TRAMOS!B{s}&" → "&TRAMOS!C{s})',
         f'=IF(TRAMOS!C{s}="","",TRAMOS!G{s})', f'=IF(TRAMOS!C{s}="","",TRAMOS!K{s})', f'=IF(TRAMOS!C{s}="","",TRAMOS!I{s})',
         f'=IF(TRAMOS!C{s}="","",TRAMOS!N{s}+TRAMOS!P{s})', f'=IF(TRAMOS!C{s}="","",TRAMOS!Q{s})', f'=IF(TRAMOS!C{s}="","",TRAMOS!U{s})']
    for j, ff in enumerate(f):
        c = I.cell(rr_, 1 + j, ff); c.font = fN; c.border = BOX; c.number_format = '0.00'
I.cell(r + NT + 2, 1, 'Cálculo según fórmula de Pole modificada (SEC/PROCOBRE), verificado con D.S. 66 art. 45.2.9 f.2. Cilindros según D.S. 66 art. 63. Esta planilla es una herramienta de apoyo: la responsabilidad del diseño corresponde al instalador autorizado SEC.').font = fSmall
I.cell(r + NT + 4, 1, 'Firma instalador: ______________________    Nombre: ____________________    Reg. SEC: ____________').font = fN
I.page_setup.orientation = 'portrait'; I.page_setup.fitToWidth = 1; I.sheet_properties.pageSetUpPr.fitToPage = True; I.page_setup.fitToHeight = 0

# ======================= VERIFICACIÓN =======================
V = wb.create_sheet('VERIFICACIÓN', 5)
titulo(V, 'VERIFICACIÓN CONTRA FUENTES OFICIALES Y ABIERTAS', 'Cada fila recalcula con las fórmulas de esta planilla un valor publicado. Tolerancia indicada en la columna F.', 8)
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
]
for i, (n, fu, f, ex, tol) in enumerate(casos):
    r = 5 + i
    V.cell(r, 1, n); V.cell(r, 2, fu); V.cell(r, 3, f).number_format = '0.000'; V.cell(r, 4, ex).number_format = '0.000'
    V.cell(r, 5, f'=ABS(C{r}-D{r})/ABS(D{r})*100').number_format = '0.00'
    V.cell(r, 6, tol); V.cell(r, 7, f'=IF(E{r}<=F{r},"OK","REVISAR")')
    for c in range(1, 8): V.cell(r, c).font = fN; V.cell(r, c).border = BOX
rlast = 5 + len(casos)
V.cell(rlast + 1, 1, 'Casos verificados OK').font = fB
out(V.cell(rlast + 1, 3), f'=COUNTIF(G5:G{rlast-1},"OK")&" / {len(casos)}"', None, True)
V.conditional_formatting.add(f'G5:G{rlast}', CellIsRule(operator='equal', formula=['"OK"'], font=Font(name=F, bold=True, color='006100'), fill=PatternFill('solid', fgColor='C6EFCE')))
V.cell(rlast + 3, 1, 'Nota: las tablas PROCOBRE están redondeadas a enteros; por eso la tolerancia es 3 %. La diferencia Pole vs f.2 (≈0,3 %) proviene del redondeo de la constante 0,0017621.').font = fSmall

# ======================= AUDITORÍA =======================
U = wb.create_sheet('AUDITORÍA EXCEL BASE', 6)
titulo(U, 'HALLAZGOS SOBRE LA MEMORIA DE CÁLCULO ORIGINAL', 'Revisión de "MEMORIA DE CALCULO REDES DE GAS BAJA PRESIÓN CARLOS SILVA.xlsx" contra D.S. 66 y fuentes técnicas', 4)
head(U, 4, 1, ['N°', 'Hallazgo', 'Efecto', 'Corrección en esta planilla'], [5, 55, 45, 50])
hall = json.load(open(os.path.join(ROOT, 'data', 'auditoria.json'), encoding='utf-8'))
for i, h in enumerate(hall):
    r = 5 + i
    for j, v in enumerate([i + 1, h['hallazgo'], h['efecto'], h['correccion']]):
        c = U.cell(r, 1 + j, v); c.font = fN; c.alignment = WRAP; c.border = BOX
    U.row_dimensions[r].height = 62

# ======================= INSTRUCCIONES =======================
H = wb.create_sheet('INSTRUCCIONES', 0)
titulo(H, 'CÓMO USAR ESTA PLANILLA', 'Proyecto abierto GeoIAN · Calculadora web equivalente y código verificable en el repositorio GitHub', 2)
H.column_dimensions['A'].width = 6; H.column_dimensions['B'].width = 110
pasos = ['Hoja DATOS: complete antecedentes, tipo de gas y (si aplica) los datos para cilindros. Deje vacía una entrada para usar el valor normativo.',
         'Hoja ARTEFACTOS: ingrese cada artefacto con su potencia nominal en kW y el número de nodo donde se conecta.',
         'Hoja TRAMOS: describa la red como tramos "desde nodo → hasta nodo" (el nodo 1 es el medidor/regulador). Indique largo y diámetro, o "AUTO" para que la planilla proponga el mínimo.',
         'La potencia de cada tramo se calcula sola sumando los artefactos aguas abajo; la Δp se acumula por la ruta hasta cada artefacto.',
         'Hoja CILINDROS: cantidad de cilindros de GLP según D.S. 66 art. 63 (vaporización y consumo; el mayor, multiplicado por 2).',
         'Hoja INFORME: resumen listo para imprimir. Hoja VERIFICACIÓN: contraste automático con tablas oficiales y ejemplos publicados.',
         'Hoja AUDITORÍA EXCEL BASE: diferencias detectadas respecto de la memoria original y cómo se corrigieron.',
         'Celdas amarillas/azules = entrada · verdes = cálculo. No sobrescriba celdas verdes.']
for i, p in enumerate(pasos):
    H.cell(4 + i, 1, i + 1).font = fB; c = H.cell(4 + i, 2, p); c.font = fN; c.alignment = WRAP
    H.row_dimensions[4 + i].height = 30
H.cell(14, 2, 'Responsabilidad: herramienta de apoyo para estudio y diseño. El proyecto debe ser firmado por un instalador autorizado SEC y la instalación certificada por una entidad autorizada (Res. Ex. SEC 1250/2009).').font = fSmall

for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name != F:
                c.font = Font(name=F, size=c.font.size if c.font else 10, bold=c.font.bold if c.font else False,
                              italic=c.font.italic if c.font else False, color=c.font.color if c.font else None)

out_path = os.path.join(HERE, 'Memoria_Calculo_Gas_BP.xlsx')
wb.save(out_path)
print('OK', out_path)
