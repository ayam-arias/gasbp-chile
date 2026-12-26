# GasBP Chile — Memoria de cálculo de gas en baja presión (D.S. 66)

[![Verificación](https://github.com/ayam-arias/gasbp-chile/actions/workflows/verificacion.yml/badge.svg)](https://github.com/ayam-arias/gasbp-chile/actions)

Herramienta **abierta y verificable** para dimensionar instalaciones interiores de gas en baja presión con cobre tipo L y calcular cilindros de GLP según la normativa chilena (SEC).

🔗 **Calculadora en línea:** https://ayam-arias.github.io/gasbp-chile/

## Qué hace
- **Red de tuberías.** Usa la fórmula de Pole modificada (SEC/PROCOBRE) y la contrasta con la fórmula f.2 del D.S. 66, art. 45.2.9.
- **Potencias por tramo.** Las suma de forma automática aguas abajo; usted solo describe la red con nodos.
- **Pérdida de presión.** La acumula por la ruta real y verifica la Tabla VIII (GLP 150 Pa; GN y GC 120 Pa).
- **Diámetro sugerido.** Propone el menor diámetro comercial que cumple la pérdida unitaria de diseño.
- **Ajustes de diseño.** Incluye % por accesorios, desnivel (pérdida 12·(d−1)·h al subir: el GLP pierde y el GN gana), caudal, velocidad y presión final.
- **Cilindros de GLP (art. 63).** Toma la razón de vaporización de la Tabla XVIII y el consumo de la Tabla XVII según la comuna, la superficie y el régimen. Elige el mayor de ambos y lo duplica.
- **Longitud equivalente de accesorios.** Codos, tees y llaves por tramo, con un diámetro provisorio y uno definitivo.
- **Recintos y ventilación (O.C. 496).** Volumen mínimo (Tabla XX y f.8), ventilación (Tablas XXI y XXII) y diámetro del conducto de evacuación (Tabla XXXIII).
- **Prueba de hermeticidad.** Instalación nueva (art. 78.3.5) e instalación en uso (protocolo de la Res. 1250).
- **Informe en el formato de la memoria original.** Tres hojas: memoria de cálculo, cálculo de cilindros e informe técnico O.C. 496/08, con el bloque de firma (hasta 8 artefactos). Se imprime a PDF y se descarga en Excel desde la web, junto con el esquema isométrico.
- **Esquema isométrico.** Dirección por tramo (E, N, O, S, arriba, abajo) o automática.
- **Material de estudio.** 6 ejercicios resueltos tipo examen (cargables en la calculadora), autoevaluación de 12 preguntas con corrección automática y glosario de 22 términos, en la web, el Excel y el informe.
- **Gráficos en el Excel.** Pérdida acumulada por tramo frente al admisible y velocidad por tramo.

## Contenido
| Ruta | Descripción |
|---|---|
| `index.html` | Calculadora web (GitHub Pages), sin dependencias |
| `js/normativa.js` | Tablas y constantes normativas con su fuente |
| `js/gascalc.js` | Motor de cálculo (navegador y Node) |
| `js/informe.js` | Informe en el formato de la memoria (HTML, PDF y XLSX con ExcelJS) |
| `tests/verificacion.test.js` | 83 pruebas contra valores publicados y ejercicios resueltos |
| `excel/Memoria_Calculo_Gas_BP.xlsx` | Planilla "inteligente" para uso local (fórmulas nativas, sin macros) |
| `excel/build_excel.py` | Script que genera la planilla |
| `data/ejemplo.json` | Proyecto de ejemplo (memoria original) |
| `data/auditoria.json` | Hallazgos sobre la memoria de cálculo original |
| `data/ejercicios.json` | Ejercicios resueltos E1–E6 |
| `data/aprendizaje.json` | Glosario y autoevaluación |
| `docs/` | Informe de estudio (Word), PPT GeoIAN y versiones AIEP, Santo Tomás e IPLACEX (colores aproximados, reemplazables por la plantilla oficial) |
| `docs/FUENTES.md` | Trazabilidad de cada dato a su norma |

## Verificar usted mismo
```bash
node tests/verificacion.test.js        # 83 / 83 OK
python excel/build_excel.py            # regenera la planilla
```
La planilla y la web usan las mismas fórmulas. En los escenarios de prueba ambas dan valores idénticos hasta el cuarto decimal.

## Hallazgos sobre la memoria original
Se encontraron 9 observaciones (ver `data/auditoria.json` y la hoja *AUDITORÍA EXCEL BASE*). Las principales:
1. La cantidad de cilindros no se redondea ni se duplica, como exige el art. 63.3.5. La memoria informa 1,86; lo correcto es 2.
2. La pérdida de presión se acumula entre ramales independientes.
3. Para el GLP, el PCS usado en caudal y velocidad (28,6 Mcal/m³) no es coherente con la constante de Pole (≈ 22,4 Mcal/m³).
4. La razón de vaporización y el consumo diario se escriben a mano, sin relación con la comuna ni con los artefactos.

## Marco normativo
D.S. 66/2007 (mod. D.S. 20/2008 y D.S. 13/2026) · D.S. 67 · D.S. 191/1995 · Res. Ex. SEC 1250/2009 · NCh 951 · PROCOBRE.

> Herramienta de apoyo para estudio y diseño. El proyecto debe ser firmado por un instalador autorizado SEC y la instalación certificada por una entidad autorizada.

Autor: Ian Arias Carrasco · **GeoIAN** · Licencia MIT

## Cómo citar

Arias-Carrasco, I. (2026). *GasBP Chile: memoria de cálculo de gas en baja presión* [Software]. GitHub. https://github.com/ayam-arias/gasbp-chile

GitHub también entrega la cita en APA y BibTeX con el botón "Cite this repository".
