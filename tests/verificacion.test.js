// Pruebas de verificación — ejecutar: node tests/verificacion.test.js
const N = require('../js/normativa.js');
const G = require('../js/gascalc.js');

let ok = 0, fail = 0;
function check(nombre, obtenido, esperado, tolRel) {
  const err = Math.abs(obtenido - esperado) / Math.max(Math.abs(esperado), 1e-9);
  const pasa = err <= tolRel;
  pasa ? ok++ : fail++;
  console.log(`${pasa ? 'OK  ' : 'FALLA'} ${nombre}: obtenido=${obtenido.toFixed(4)} esperado=${esperado} (error ${(err * 100).toFixed(2)} %)`);
}

console.log('\n1) Reproducción de la Tabla 1 PROCOBRE (GLP, cobre tipo L) — potencia en Mcal/h para Δp/L = 1, 4, 25 Pa/m');
const T1 = { '3/8': [4, 8, 20], '1/2': [7, 14, 36], '3/4': [18, 36, 89], '1': [35, 69, 173], '1 1/4': [65, 129, 323], '1 1/2': [100, 199, 499], '2': [217, 434, 1086], '3': [631, 1262, 3154], '4': [1322, 2643, 6608] };
Object.entries(T1).forEach(([nom, vals]) => {
  [1, 4, 25].forEach((r, i) => check(`GLP ${nom}" Δp/L=${r}`, G.potPole(1, r, G.tubo(nom), N.GASES.LICUADO.polC), vals[i], 0.03));
});

console.log('\n2) Reproducción de la Tabla 5 PROCOBRE (GN Región Metropolitana)');
const T5 = { '1/2': [5, 10, 24], '3/4': [12, 24, 60], '1': [23, 47, 117], '2': [147, 294, 734], '3': [427, 853, 2133] };
Object.entries(T5).forEach(([nom, vals]) => {
  [1, 4, 25].forEach((r, i) => check(`GN ${nom}" Δp/L=${r}`, G.potPole(1, r, G.tubo(nom), N.GASES.NATURAL.polC), vals[i], 0.05));
});

console.log('\n3) Ejemplos resueltos PROCOBRE (pp. 62-63)');
check('Ej.1 Δp 1 1/2" 360 Mcal/h 10 m', G.dpPole(10, 360, G.tubo('1 1/2'), 0.0017621), 130.207, 0.002);
check('Ej.4 P 1 1/4" 20 m 140 Pa', G.potPole(20, 140, G.tubo('1 1/4'), 0.0017621), 171, 0.01);
const Lmax = 150 * Math.pow(0.0017621 * 2340 * Math.pow(7.48, 2.5) / 1093, 2);
check('Ej.2 L máx 3" 1093 Mcal/h 150 Pa', Lmax, 49.98, 0.002);

console.log('\n4) Reproducción de la memoria de cálculo original (hoja "CÁLCULO TUBERÍA")');
check('Tramo 1-2 (5 m, 27,52 Mcal/h, 3/4")', G.dpPole(5, 27.52, G.tubo('3/4'), 0.0017621), 11.9408428, 1e-6);
check('Tramo 2-3 (3 m, 25,8 Mcal/h, 1/2")', G.dpPole(3, 25.8, G.tubo('1/2'), 0.0017621), 39.0907590, 1e-6);
check('Tramo 3-4 (2 m, 1,72 Mcal/h, 1/2")', G.dpPole(2, 1.72, G.tubo('1/2'), 0.0017621), 0.1158245, 1e-6);

console.log('\n5) Coherencia Pole modificada vs D.S. 66 f.2 (GLP: PCS 93,78 MJ/m³, d = 1,5)');
[['3/4', 10, 30], ['1', 15, 50], ['2', 22, 150]].forEach(([nom, L, kW]) => {
  const t = G.tubo(nom);
  check(`${nom}" L=${L} m P=${kW} kW`, G.dpDS66(L, kW, t, N.GASES.LICUADO), G.dpPole(L, kW * 0.86, t, 0.0017621), 0.01);
});

console.log('\n6) Cilindros D.S. 66 art. 63 — caso de la memoria original (32 kW, 5 °C, intermitente, cil. 45)');
const c = G.calcularCilindros({ potTotal_kW: 32, tempC: 5, cilindro: 45, regimen: 'Intermitente', combinacion: 'Calefón y Cocina', nivel: 'Bajo' });
check('Razón de vaporización Tabla XVIII', c.Rv, 37, 0);
check('N por vaporización (redondeado)', c.nVap, 1, 0);
check('Cd Tabla XVII', c.Cd, 8.1, 0);
check('N por consumo (redondeado)', c.nCon, 1, 0);
check('Total cilindros (×2, art. 63.3.5)', c.nTotal, 2, 0);

console.log('\n7) Ejemplo PROCOBRE problema 3 (Hotel, Puente Alto, 0 °C, continuo): 66 Mcal/h / 24 Mcal/h = 2,75 → 3');
check('N vaporización', Math.ceil(66 / 24), 3, 0);

console.log('\n8) Longitud equivalente de accesorios (L/D: codo 90° = 30 D, tee 90° = 60 D, llave = 100 D)');
const pa = JSON.parse(JSON.stringify(require('../data/ejemplo.json')));
pa.tramos[0].codo90 = 2; pa.tramos[0].llave = 1; pa.tramos[1].tee90 = 1;
const ra = G.calcularRed(pa);
check('T1: Lacc 2 codos + 1 llave en 3/4"', ra.tramos[0].Lacc, (2 * 30 + 100) * 1.994 / 100, 1e-9);
check('T1: Δp con L equivalente', ra.tramos[0].dp, G.dpPole(5 + 3.1904, 27.52, G.tubo('3/4'), 0.0017621), 1e-9);
check('T2: Lacc 1 tee 90° en 1/2"', ra.tramos[1].Lacc, 60 * 1.384 / 100, 1e-9);

console.log('\n9) Recintos y ventilación (D.S. 66 Tablas XX, XXI, f.8 y XXXIII)');
check('Tabla XX: tipo A 12 kW → 8 m³', N.volMinTipoA(12), 8, 0);
check('Tabla XX: tipo A 20 kW → 12 m³', N.volMinTipoA(20), 12, 0);
check('f.8: estufa 2 kW → mínimo 15 m³ ó Pt/0,093', N.volMinEstufa(2), 2 / 0.093, 1e-9);
check('f.8: estufa 1 kW → 15 m³ (mínimo)', N.volMinEstufa(1), 15, 0);
check('Tabla XXI directa 20 kW → 100 cm²', N.ventilacionMin(20, 'Directa'), 100, 0);
check('Tabla XXI directa 32 kW → 128 cm²', N.ventilacionMin(32, 'Directa'), 128, 0);
check('Tabla XXI indirecta 32 kW → 160 cm²', N.ventilacionMin(32, 'Indirecta'), 160, 0);
check('Tabla XXXIII 17,5 kW → 115 mm', N.diamConductoFachada(17.5), 115, 0);
check('Tabla XXXIII 24,2 kW → 139 mm', N.diamConductoFachada(24.2), 139, 0);

console.log('\n10) Hermeticidad (D.S. 66 art. 78.3.5 y protocolo Res. Ex. 1250)');
const h = G.calcularHermeticidad(0.0005, 2.75);
check('Instalación nueva: presión 1,5 × 2,75 kPa', h.nueva.p_kPa, 4.125, 1e-9);
check('Instalación nueva: tiempo mínimo 15 min', h.nueva.t_min, 15, 0);
check('Tiempo f.11 con 0,2 m³ → 42,8 min', G.calcularHermeticidad(0.2, 2.75).nueva.t_min, 42.8, 1e-9);
check('En uso: 45 L → 10 min', G.calcularHermeticidad(0.045, 2.75).enUso.t_min, 10, 0);

console.log('\n11) Variación de presión por altura (D.S. 66 e.2): sube 12 m');
const pz = JSON.parse(JSON.stringify(require('../data/ejemplo.json'))); pz.tramos[0].altura_m = 12;
check('GLP (d = 1,5): pérdida de 72 Pa al subir', G.calcularRed(pz).tramos[0].dph, 72, 1e-9);
pz.gas = 'NATURAL';
check('GN (d = 0,59): ganancia de 59,04 Pa al subir', -G.calcularRed(pz).tramos[0].dph, 59.04, 1e-9);

console.log('\n12) Ejercicios resueltos (data/ejercicios.json)');
const EJ = require('../data/ejercicios.json'); const ej = id => EJ.find(e => e.id === id).proyecto;
const cil = (p, c) => G.calcularCilindros({ potTotal_kW: p.artefactos.reduce((a, x) => a + x.kW, 0), tempC: N.TEMP_COMUNAS[p.comuna], cilindro: c, regimen: p.regimen, combinacion: p.combinacion, superficie_m2: p.superficie });
check('E1: 4 cilindros tipo 45', cil(ej('E1'), 45).nTotal, 4, 0);
check('E1: tipo 15 requiere 3 en descarga (> 2)', cil(ej('E1'), 15).nSeleccion, 3, 0);
check('E2: 2 cilindros tipo 45', cil(ej('E2'), 45).nTotal, 2, 0);
check('E2: 4 cilindros tipo 15', cil(ej('E2'), 15).nTotal, 4, 0);
check('E3: pérdida máxima 60,29 Pa', G.calcularRed(ej('E3')).dpMaxRed, 60.29, 0.001);
const r4 = G.calcularRecintos(ej('E4').recintos, ej('E4').artefactos, 'LICUADO');
check('E4: ventilación requerida 116 cm²', r4.recintos[0].Sreq, 116, 0);
check('E4: conducto 115 mm', r4.conductos[0].dMin_mm, 115, 0);
check('E5: volumen de la red E3 = 7,82 L', G.calcularRed(ej('E3')).volumenRed_m3 * 1000, 7.82, 0.001);

console.log(`\nResultado: ${ok} correctas, ${fail} fallidas`);
process.exit(fail ? 1 : 0);
