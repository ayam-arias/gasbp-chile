# Fuentes y trazabilidad de cada dato

| Dato usado en el cálculo | Valor | Fuente |
|---|---|---|
| Fórmula de Pole modificada y constantes C | GLP 0,0017621 · GN 0,0011916 · GC RM 0,00053417 | PROCOBRE, *Guía de instalaciones de gas GLP en baja presión*, p. 61 |
| Fórmula f.1 / f.2 (SI) | P = 2,68·10⁻⁷·⁵·K·[D⁵·Δp/(d·L)]⁰·⁵·PCS | D.S. 66/2007, art. 45.2.9 e.1 |
| Equivalencia Pole ↔ f.2 | C = 0,0017621 ≈ f.2 con PCS 93,78 MJ/m³ y d = 1,5 | PROCOBRE p. 64 (ejemplo SI); comprobado en `tests/` |
| Factor de fricción K | 1.800 (3/8"–1") · 1.980 (1¼"–1½") · 2.160 (2"–2½") · 2.340 (3") · 2.420 (4") | D.S. 66 Tabla IX |
| Diámetro interior cobre tipo L | 3/8" 1,092 cm … 4" 9,920 cm | NCh 951 / ASTM B88 (los mismos valores de la memoria original y de PROCOBRE) |
| Pérdida máxima de presión | GLP 150 Pa · GN y GC 120 Pa | D.S. 66 Tabla VIII; PROCOBRE p. 55 |
| Presión de servicio | GLP 2,7 kPa nominal (2,75 de diseño) · GN 1,8 kPa · GC 1,8 kPa | D.S. 67 (presiones de servicio en baja presión) |
| Propiedades del gas | Tabla VI (2007), reemplazada por valores **referenciales** | D.S. 66 Tabla VI; D.S. 20/2008, art. 1° N° 9 y 10 |
| Factor de simultaneidad | 1,0 vivienda; Tabla VII para matrices | D.S. 66 45.2.9 b.2–b.4 |
| Variación por altura | Δpₕ = 12·(1 − d)·h | D.S. 66 45.2.9 e.2 |
| Velocidad máxima | < 40 m/s (tuberías a presión superior a la de abastecimiento) | D.S. 66 45.2.9 d |
| Nivel de consumo | < 50 m² bajo · 50–75 medio · > 75 alto | D.S. 66 Tabla XVI |
| Consumo diario Cd | Tabla por combinación, nivel y temperatura | D.S. 66 Tabla XVII |
| Razón de vaporización Rv | Cilindros 15 y 45, intermitente y continuo | D.S. 66 Tabla XVIII |
| Cilindros | N₁ = PIT/Rv; N₂ = Cd·20/(13,96·p); máx; ×2 | D.S. 66 art. 63.3.1 a 63.3.5 |
| Límite tipo 15 | Máx. 2 cilindros tipo 15 en descarga | D.S. 66 art. 62.5 |
| Temperatura de cálculo | Por comuna, NCh1079 + 5 °C | D.S. 66 art. 63.3.3; tabla del material del curso |
| Volumen de recintos | Tipo A: 8 m³ (≤ 16 kW) o Pt − 8; estufas V = Pt/0,093 ≥ 15 m³ | D.S. 66 art. 70.2.1, Tabla XX y f.8 |
| Ventilación | Directa 100 cm² (≤ 25 kW) o 4·Pt; indirecta 125 cm² o 5·Pt; conducto > 3 m +50 % | D.S. 66 Tabla XXI |
| Posición de aberturas | GLP: inferior ≤ 15 cm del suelo, superior ≥ 1,80 m | D.S. 66 Tabla XXII |
| Conducto de evacuación a fachada | 83 a 139 mm según potencia útil; máximo 24,4 kW | D.S. 66 art. 81.4.1 y Tabla XXXIII |
| Hermeticidad (nueva) | 1,5 × servicio; t = V·214 (15–60 min); caída ≤ 1 kPa | D.S. 66 art. 78.3.5 (f.11) |
| Hermeticidad (en uso) | A presión de servicio; ≤ 70 Pa en 5 min hasta 30 L (+5 min por cada 30 L) | Protocolo de inspección periódica, Res. Ex. SEC 1250/2009, 6.1.5 |
| Longitud equivalente | Codo 90° 30 D · codo 45° 14 D · tee directa 20 D · tee 90° 60 D · llave 100 D | Práctica técnica (tabla N°18 de longitudes equivalentes); el D.S. 66 exige considerar accesorios (45.2.9 c.2) sin tabularlos |
| Formato del informe | Memoria de cálculo, cálculo de cilindros e informe técnico de artefactos | Memoria base del curso y O.C. SEC 496/2008 |
| Clasificación de instalación | Tipo 3 ≤ 60 kW (Clase 3) | D.S. 191/1995; Manual TC6 SEC |
| Tuberías multicapa | Nuevos art. 45.4, 45.4.1 y 45.4.2 | D.S. 13/2026 (D.O. 10-08-2026) |
| Certificación e inspección | Sello verde, inspección periódica | Res. Ex. SEC 1250/2009 |

## Enlaces oficiales
- D.S. 66/2007 — https://www.bcn.cl/leychile/navegar?idNorma=263058
- D.S. 20/2008 (modifica el D.S. 66) — https://www.bcn.cl/leychile/navegar?idNorma=275296
- D.S. 13/2026 (multicapa) — https://www.bcn.cl/leychile/navegar?idNorma=1226878 · https://www.diariooficial.interior.gob.cl/publicaciones/2026/08/10/44521/01/2851196.pdf
- Res. Ex. SEC 1250/2009 — https://www.bcn.cl/leychile/navegar?idNorma=1004657

## Cómo verificar
1. `node tests/verificacion.test.js` reproduce 73 valores publicados (tablas PROCOBRE 1 y 5, ejemplos resueltos, memoria original y Tabla XVIII).
2. La hoja **VERIFICACIÓN** del Excel hace lo mismo con fórmulas nativas.
3. La pestaña **Verificación** de la web corre las pruebas en el navegador.
4. GitHub Actions ejecuta las pruebas en cada cambio (insignia en el README).
