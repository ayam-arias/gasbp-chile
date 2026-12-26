/*
 * Informe en el formato de la memoria de cálculo original (3 hojas):
 *   1) MEMORIA DE CÁLCULO BAJA PRESIÓN  2) CÁLCULO DE CILINDROS  3) INFORME TÉCNICO O.C. 496/08
 * Mantiene la distribución de datos, los textos explicativos y el bloque de firma.
 * Un único modelo de celdas se dibuja como HTML (vista e impresión a PDF) y como XLSX (ExcelJS).
 */
(function (root) {
  const N = (typeof require !== 'undefined') ? require('./normativa.js') : root.NORMATIVA;
  const COLS = 12;
  const PAL = { oscuro: '1B2A4A', cian: '21A9D8', cianClaro: 'E3F6FA', naranja: 'F7931E', naranjaClaro: 'FEF0DC', gris: '5C677D', borde: '9FB3BD', ok: '1B7F3B', bad: 'C0392B' };

  // ---------- utilidades del modelo ----------
  const c = (v, s = 'val', span = 1, fmt) => ({ v, s, span, fmt });
  const fill = (cells) => { const n = cells.reduce((a, x) => a + x.span, 0); if (n < COLS) cells.push(c('', 'none', COLS - n)); return cells; };
  const fila = (...cells) => fill(cells);
  const vacia = () => [c('', 'none', COLS)];
  const titulo = t => [c(t, 'title', COLS)];
  const banda = t => [c(t, 'band', COLS)];
  const sub = t => [c(t, 'sub', COLS)];
  const texto = (t, s = 'txt') => [c(t, s, COLS)];
  const r1 = (x, d = 1) => x == null || x === '' || isNaN(x) ? '' : Math.round(x * Math.pow(10, d)) / Math.pow(10, d);

  function encabezado(p) {
    return [
      fila(c('Nombre del Proyecto:', 'lbl', 3), c(p.proyecto || '', 'val', 9)),
      fila(c('Propietario:', 'lbl', 3), c(p.propietario || '', 'val', 9)),
      fila(c('Dirección:', 'lbl', 3), c(p.direccion || '', 'val', 5), c('Comuna:', 'lbl', 1), c(p.comuna || '', 'val', 3)),
      fila(c('Teléfonos:', 'lbl', 3), c(p.telefono || '', 'val', 5), c('E-mail:', 'lbl', 1), c(p.email || '', 'val', 3))
    ];
  }
  function firma(p) {
    return [vacia(), vacia(),
      fila(c('', 'none', 4), c('', 'signline', 4)),
      fila(c('', 'none', 4), c(p.instalador || 'Nombre del instalador', 'signc', 4)),
      fila(c('', 'none', 4), c('Reg. SEC.: ' + (p.registro || ''), 'signc', 4)),
      fila(c('', 'none', 4), c(p.clase || 'Clase 3', 'signc', 4))];
  }

  // ---------- Hoja 1: memoria de cálculo ----------
  function hojaMemoria(p, red) {
    const g = red.gas, rows = [titulo('MEMORIA DE CÁLCULO BAJA PRESIÓN'), ...encabezado(p), vacia(), banda('DESCRIPCIÓN DEL PROYECTO'), vacia()];
    const params = [['Tipo de Gas', g.nombre], ['Presión de entrada (kPa)', g.presion_kPa], ['Pérdida de carga admisible (Pa)', g.dpMax_Pa],
      ['Poder calorífico superior (Mcal/m³)', g.pcs_Mcal], ['Tipo de tubería', 'Cobre tipo L'], ['Densidad relativa del gas', g.d]];
    // artefactos agrupados por nombre
    const grupos = {}; (p.artefactos || []).forEach(a => { const k = a.nombre || 'Artefacto'; grupos[k] = grupos[k] || { n: 0, kW: 0 }; grupos[k].n++; grupos[k].kW += +a.kW; });
    const arts = Object.entries(grupos);
    const nFilas = Math.max(params.length, arts.length) + 1;
    rows.push(fila(c('Parámetro', 'hdr', 4), c('Valor', 'hdr', 2), c('', 'none', 1), c('Artefacto', 'hdr', 2), c('Cantidad', 'hdr', 1), c('Pot. (kW)', 'hdr', 1), c('Pot. (Mcal/h)', 'hdr', 1)));
    for (let i = 0; i < nFilas; i++) {
      const L = params[i] ? [c(params[i][0], 'lbl', 4), c(params[i][1], 'valc', 2)] : [c('', 'none', 6)];
      let R;
      if (i < arts.length) R = [c(arts[i][0], 'val', 2), c(arts[i][1].n, 'num', 1, '0'), c(arts[i][1].kW, 'num', 1, '0.0'), c(arts[i][1].kW * N.KW_A_MCALH, 'num', 1, '0.00')];
      else if (i === nFilas - 1) R = [c('TOTAL', 'tot', 2), c((p.artefactos || []).length, 'totn', 1, '0'), c(red.potTotal_kW, 'totn', 1, '0.0'), c(red.potTotal_Mcal, 'totn', 1, '0.00')];
      else R = [c('', 'val', 2), c('', 'num'), c('', 'num'), c('', 'num')];
      rows.push(fila(...L, c('', 'none', 1), ...R));
    }
    rows.push(vacia());
    rows.push(fila(c('Tramo', 'hdr', 2), c('Largo (m)', 'hdr'), c('Potencia (Mcal/h)', 'hdr'), c('Diámetro (pulg)', 'hdr'), c('Diámetro efectivo (cm)', 'hdr'),
      c('Pérdida tramo (Pa)', 'hdr'), c('Pérdida acumulada (Pa)', 'hdr'), c('Caudal tramo (m³/h)', 'hdr'), c('Presión final (Pa)', 'hdr'), c('Velocidad tramo (m/s)', 'hdr'), c('Verificación', 'hdr')));
    red.tramos.forEach(t => rows.push(fila(c(t.desde, 'valc'), c(t.hasta, 'valc'), c(t.Le, 'num', 1, '0.00'), c(t.Pm, 'num', 1, '0.00'), c(t.diam + '"', 'valc'),
      c(t.d_cm, 'num', 1, '0.000'), c(t.dp + t.dph, 'numb', 1, '0.00'), c(t.dpAcum, 'num', 1, '0.00'), c(t.Q, 'num', 1, '0.000'), c(t.pFinal, 'num', 1, '0.0'), c(t.v, 'num', 1, '0.00'),
      c(t.cumple ? 'CUMPLE' : 'NO CUMPLE', t.cumple ? 'ok' : 'bad'))));
    rows.push(vacia());
    rows.push(fila(c('Pérdida máxima de la red:', 'lbl', 4), c(red.dpMaxRed, 'numb', 2, '0.00'), c('Pa de', 'txt', 1), c(g.dpMax_Pa, 'num', 1, '0'), c('Pa admisibles →', 'txt', 2), c(red.cumple ? 'CUMPLE' : 'NO CUMPLE', red.cumple ? 'ok' : 'bad', 2)));
    rows.push(fila(c('Clasificación:', 'lbl', 4), c(red.tipoInstalacion, 'val', 8)));
    rows.push(vacia());
    rows.push(texto('Fórmula de Pole modificada: Δp = L · [ P / (C · K · D^2,5) ]²   (P en Mcal/h, D en cm, L en m, Δp en Pa; C = ' + g.polC + '; K según D.S. 66 Tabla IX).', 'small'));
    rows.push(texto('Largo = longitud de cálculo (real + accesorios). La potencia de cada tramo es la suma de los artefactos aguas abajo (factor de simultaneidad ' + (p.simultaneidad ?? 1) + '). Pérdida máxima según D.S. 66 Tabla VIII.', 'small'));
    rows.push(...firma(p));
    return { nombre: 'MEMORIA DE CÁLCULO', rows };
  }

  // ---------- Hoja 2: cilindros ----------
  function hojaCilindros(p, red, cil, T) {
    const rows = [titulo('CÁLCULO DE CILINDROS'), ...encabezado(p), vacia(), banda(''), vacia()];
    if (!cil) { rows.push(texto('No aplica: la instalación se abastece con gas de red.', 'txt')); rows.push(...firma(p)); return { nombre: 'CÁLCULO DE CILINDROS', rows }; }
    const tv = N.XVIII_TEMPS;
    const tabla = [['T (°C)', '45 Int.', '45 Cont.', '15 Int.', '15 Cont.'], ...tv.map((t, i) => [t, N.TABLA_XVIII[45].Intermitente[i], N.TABLA_XVIII[45].Continuo[i], N.TABLA_XVIII[15].Intermitente[i], N.TABLA_XVIII[15].Continuo[i]])];
    const izq = [
      [c('RESUMEN', 'hdr', 3), c('CONSUMO', 'hdr', 2)],
      [c('Nivel de consumo', 'lbl', 3), c(cil.regimen + ' · ' + cil.nivel, 'valc', 2)],
      [c('T° de cálculo (°C)', 'lbl', 3), c(T, 'valc', 2, '0')],
      [c('Potencia total instalada (kW)', 'lbl', 3), c(red.potTotal_kW, 'numb', 2, '0.00')],
      [c('Razón de vaporización (N cilindros)', 'lbl', 3), c(cil.nVap, 'numb', 2, '0')],
      [c('Consumo diario (N cilindros)', 'lbl', 3), c(cil.nCon, 'numb', 2, '0')]];
    rows.push(fila(...izq[0], c('', 'none', 1), c('TABLA XVIII · RAZÓN DE VAPORIZACIÓN (kW)', 'hdr', 6)));
    for (let i = 1; i < Math.max(izq.length, tabla.length + 1); i++) {
      const L = izq[i] || [c('', 'none', 5)];
      const t = tabla[i - 1];
      const R = t ? t.map((x, j) => c(x, i === 1 ? 'hdr2' : (j === 0 ? 'valc' : ((tv[i - 2] === cil.tempTablaXVIII && ((j === 1 && cil.cilindro === 45 && cil.regimen === 'Intermitente') || (j === 2 && cil.cilindro === 45 && cil.regimen === 'Continuo') || (j === 3 && cil.cilindro === 15 && cil.regimen === 'Intermitente') || (j === 4 && cil.cilindro === 15 && cil.regimen === 'Continuo'))) ? 'hl' : 'valc')), j === 0 ? 2 : 1)) : [c('', 'none', 6)];
      rows.push(fila(...L, c('', 'none', 1), ...R));
    }
    rows.push(vacia());
    rows.push(fila(c('a)', 'b', 1), c('Razón de Vaporización', 'hdr', 4), c('', 'none', 1), c('TABLA RAZÓN DE VAPORIZACIÓN', 'hdr', 6)));
    rows.push(fila(c('', 'none', 1), c('N = P.T.I. / R.V.', 'lbl', 2), c('', 'none', 3), c('N = Cantidad de cilindros tipo ' + cil.cilindro, 'small', 6)));
    rows.push(fila(c('', 'none', 1), c('P.T.I.', 'lbl', 2), c(red.potTotal_kW, 'num', 2, '0.00'), c('', 'none', 1), c('P.T.I. = Potencia total instalada (kW)', 'small', 6)));
    rows.push(fila(c('', 'none', 1), c('R.V.', 'lbl', 2), c(cil.Rv, 'num', 2, '0'), c('', 'none', 1), c('R.V. = Razón de vaporización según Tabla XVIII', 'small', 6)));
    rows.push(fila(c('', 'none', 1), c('Resultado', 'lbl', 2), c(cil.nVapExacto, 'numb', 2, '0.000'), c('', 'none', 1), c('Se aproxima al entero superior: ' + cil.nVap, 'small', 6)));
    rows.push(vacia());
    rows.push(fila(c('b)', 'b', 1), c('Consumo Diario', 'hdr', 4), c('', 'none', 1), c('TABLA CONSUMO DIARIO', 'hdr', 6)));
    rows.push(fila(c('', 'none', 1), c('N = Cd × 20 / (13,96 × P)', 'lbl', 4), c('', 'none', 1), c('N = Cantidad de cilindros tipo ' + cil.cilindro, 'small', 6)));
    rows.push(fila(c('', 'none', 1), c('Cd', 'hdr2'), c('días', 'hdr2'), c('Resultado', 'hdr2', 2), c('', 'none', 1), c('Cd = Consumo diario Tabla XVII (' + (p.combinacion || '') + ', nivel ' + cil.nivelUsado + ', ' + cil.tempTablaXVII + ' °C)', 'small', 6)));
    rows.push(fila(c('', 'none', 1), c(cil.Cd, 'num', 1, '0.0'), c(N.DIAS_REPOSICION, 'num', 1, '0'), c(cil.Cd * N.DIAS_REPOSICION, 'num', 2, '0.0'), c('', 'none', 1), c('20 = Período estimado para el reemplazo de cilindros (días)', 'small', 6)));
    rows.push(fila(c('', 'none', 1), c('Cilindro (kg)', 'hdr2'), c('Propano', 'hdr2'), c('Resultado', 'hdr2', 2), c('', 'none', 1), c('13,96 = Poder calorífico del propano (kWh/kg)', 'small', 6)));
    rows.push(fila(c('', 'none', 1), c(cil.kg, 'num', 1, '0'), c(N.PCS_PROPANO_KWH_KG, 'num', 1, '0.00'), c(cil.kg * N.PCS_PROPANO_KWH_KG, 'num', 2, '0.0'), c('', 'none', 1), c('P = Contenido del cilindro de gas (kg)', 'small', 6)));
    rows.push(fila(c('', 'none', 1), c('Resultado cilindros', 'lbl', 2), c(cil.nConExacto, 'numb', 2, '0.000'), c('', 'none', 1), c('Se aproxima al entero superior: ' + cil.nCon, 'small', 6)));
    rows.push(vacia());
    rows.push(texto('De los valores encontrados en las letras (a) y (b) se tomará el mayor, aproximándolo a un entero superior para determinar la cantidad de cilindros que se necesitarán (D.S. 66 art. 63.3.4).'));
    rows.push(texto('Este valor se debe multiplicar por dos: los cilindros en uso y los de respaldo o reposición (D.S. 66 art. 63.3.5).'));
    rows.push(vacia());
    rows.push(fila(c('', 'none', 1), c('Por lo tanto', 'txt', 2), c(cil.nSeleccion, 'numb', 1, '0'), c('Cilindro(s) tipo ' + cil.cilindro + ' en uso', 'txt', 4)));
    rows.push(fila(c('', 'none', 3), c(cil.nSeleccion, 'numb', 1, '0'), c('Cilindro(s) de respaldo', 'txt', 4)));
    rows.push(fila(c('', 'none', 1), c('Total', 'b', 2), c(cil.nTotal, 'totn', 1, '0'), c('Cilindros instalados', 'b', 4)));
    if (cil.cilindro === 15 && cil.nSeleccion > 2) rows.push(texto('ATENCIÓN: máximo 2 cilindros tipo 15 en descarga simultánea (art. 62.5). Use cilindros tipo 45.', 'badt'));
    rows.push(...firma(p));
    return { nombre: 'CÁLCULO DE CILINDROS', rows };
  }

  // ---------- Hoja 3: informe técnico O.C. 496 ----------
  const EVAC_DEF = {
    material: 'Latón galvanizado (espesor 0,8 mm)',
    seccion4v: 'Aplica según diseño del conducto',
    diseno: '5" de diámetro',
    altura: 'La salida de los gases producto de la combustión se deberá situar a una altura mínima de 2,20 m respecto del nivel de piso exterior (art. 81.4.1 g.5).',
    terminales: 'Se encuentra en el extremo superior del conducto.',
    entreConductos: 'No aplica, por ser un solo conducto.',
    sombrerete: 'Sombrerete plano de acero inoxidable; impide la entrada de aguas lluvia y viento.',
    fabricante: 'Acero inoxidable, espesor 0,8 mm, forma cilíndrica para evacuar gases hacia el exterior por fachada.'
  };
  function hojaOC496(p, red, rec) {
    const rows = [titulo('INFORME TÉCNICO DE LA INSTALACIÓN DE ARTEFACTOS A GAS O.C. N° 496/08'), ...encabezado(p), vacia()];
    const recs = {}; (rec?.recintos || []).forEach(r => recs[r.id] = r);
    const gasCorto = { LICUADO: 'GLP', NATURAL: 'GN', CIUDAD: 'GC' }[p.gas] || p.gas;
    (p.artefactos || []).forEach((a, i) => {
      const r = recs[a.recinto] || {};
      rows.push(sub(`${i + 1}.- Artefacto N° ${i + 1}`));
      [['Artefacto', a.nombre], ['Marca', a.marca], ['Serie', a.serie], ['Tipo', a.tipoArt ? `${a.tipoArt} · ${a.evacuacion || ''}` : ''], ['Modelo', a.modelo],
        ['Pot. nominal (kW)', a.kW], ['Cert. aprobación', a.cert], ['Tipo de gas', gasCorto]].forEach(([l, v]) =>
        rows.push(fila(c(l, 'lblh', 3), c(v ?? '', typeof v === 'number' ? 'valc' : 'val', 4, typeof v === 'number' ? '0.0' : undefined))));
      rows.push(vacia());
      rows.push(sub(`${i + 1}.1.- Recinto de instalación`));
      rows.push(fila(c('Ubicación', 'lblh', 3), c(r.nombre || '', 'val', 4)));
      rows.push(fila(c('Volumen recinto', 'lblh', 3), c(r.vol ?? '', 'num', 1, '0.00'), c('m³', 'unit', 1), c('', 'none', 1), c(r.nombre ? `${r.largo} × ${r.ancho} × ${Math.min(+r.alto, 2.4)} m (altura máx. 2,4 m)` : '', 'small', 4)));
      rows.push(fila(c('Volumen mínimo (artefacto)', 'lblh', 3), c(r.volMin ?? '', 'num', 1, '0.00'), c('m³', 'unit', 1), c('', 'none', 1), c(r.nombre ? (r.cumpleVol ? 'CUMPLE' : 'NO CUMPLE') : '', r.cumpleVol ? 'ok' : 'bad', 2), c('Tabla XX / f.8', 'small', 2)));
      rows.push(fila(c('Ventilación', 'lblh', 3), c(r.ventilacion ? `${r.ventilacion} · requerida ${r1(r.Sreq, 0)} cm²` : '', 'val', 4), c('', 'none', 1), c(r.nombre ? (r.cumpleVent ? 'CUMPLE' : 'NO CUMPLE') : '', r.cumpleVent ? 'ok' : 'bad', 2), c('Tabla XXI', 'small', 2)));
      rows.push(fila(c('Ventilación superior', 'lblh', 3), c(r.sup_cm2 ?? '', 'num', 1, '0'), c('cm²', 'unit', 1)));
      rows.push(fila(c('Ventilación inferior', 'lblh', 3), c(r.inf_cm2 ?? '', 'num', 1, '0'), c('cm²', 'unit', 1)));
      rows.push(fila(c('Protección del artefacto', 'b', 3), c(a.proteccion || (a.tipoArt === 'B' ? 'El artefacto se encuentra al exterior y cuenta con caseta para resguardarlo de las inclemencias del tiempo.' : 'El artefacto se encuentra al interior del recinto; para este efecto no aplica.'), 'txt', 9)));
      rows.push(vacia());
    });
    const ev = Object.assign({}, EVAC_DEF, p.evacuacion || {});
    const conds = (rec?.conductos || []);
    const dTxt = conds.length ? conds.map(k => `${k.nombre}: ${k.dMin_mm ? k.dMin_mm + ' mm' : 'no permitido descarga directa (> 24,4 kW útil)'}${k.estimado ? ' (con potencia nominal; confirme la útil del fabricante)' : ''}`).join(' · ') : 'No aplica (sin artefactos tipo B).';
    rows.push(sub(`${(p.artefactos || []).length + 1}.- Sistema de evacuación de gases producto de la combustión individual (evacuación individual y conductos de enlace)`));
    rows.push(fila(c('Material del conducto:', 'b', 3), c(ev.material, 'txt', 9)));
    rows.push(fila(c('Sección del conducto (ventilación a los 4 vientos):', 'b', 5), c(ev.seccion4v, 'txt', 7)));
    rows.push(fila(c('Diámetro interior mínimo según Tabla XXXIII (evacuación directa a fachada):', 'b', 7), c('', 'none', 5)));
    rows.push(texto(dTxt));
    rows.push(sub('Diseño del conducto:'));
    rows.push(fila(c('Sección:', 'b', 2), c(ev.diseno, 'txt', 10)));
    rows.push(fila(c('Altura de la chimenea (tiro natural):', 'b', 4), c(ev.altura, 'txt', 8)));
    rows.push(sub('Distancias mínimas de seguridad:'));
    rows.push(fila(c('Ubicación de los terminales de conductos:', 'b', 4), c(ev.terminales, 'txt', 8)));
    rows.push(fila(c('Distancia entre conductos (si corresponde):', 'b', 4), c(ev.entreConductos, 'txt', 8)));
    rows.push(texto('Salida de gases a 40 cm de ventanas, aberturas de ventilación y paredes laterales; 40 cm de cornisas y aleros; 2,20 m del nivel de suelo exterior (D.S. 66 art. 81.4.1 g).', 'small'));
    rows.push(fila(c('Especificaciones del sombrerete y justificación de su diseño:', 'b', 5), c(ev.sombrerete, 'txt', 7)));
    rows.push(fila(c('Condiciones específicas del fabricante:', 'b', 4), c(ev.fabricante, 'txt', 8)));
    rows.push(...firma(p));
    return { nombre: 'INFORME O.C. 496', rows };
  }


  // ---------- Esquema isométrico (SVG) ----------
  const DIRV = { E: [0.866, 0.5], N: [0.866, -0.5], O: [-0.866, -0.5], S: [-0.866, 0.5], Arriba: [0, -1], Abajo: [0, 1] };
  function isoSVG(red, p, opts = {}) {
    const hijos = {}; red.tramos.forEach(t => (hijos[t.desde] = hijos[t.desde] || []).push(t));
    const dirDe = {}; (p.tramos || []).forEach(t => { if (t.dir) dirDe[t.id] = t.dir; });
    const pos = { [red.raiz]: [0, 0] }, segs = [];
        (function walk(n, dPadre) {
      (hijos[n] || []).forEach((t, i) => {
        let d = dirDe[t.id];
        if (!d) { const b = dPadre || 'E', h = (b === 'E' || b === 'O'); d = i === 0 ? b : (i === 1 ? (h ? 'N' : 'E') : (h ? 'S' : 'O')); }
        const v = DIRV[d] || DIRV.E, L = Math.max(1, Math.min(+t.L, 12));
        pos[t.hasta] = [pos[n][0] + v[0] * L, pos[n][1] + v[1] * L];
        segs.push({ t, a: pos[n], b: pos[t.hasta] });
        walk(t.hasta, d === 'Arriba' || d === 'Abajo' ? dPadre || 'E' : d);
      });
    })(red.raiz, null);
    const xs = Object.values(pos).map(q => q[0]), ys = Object.values(pos).map(q => q[1]);
    const W = opts.w || 900, H = opts.h || 520, pad = 60, padR = 170;
    const sx = (W - pad - padR) / Math.max(1e-6, Math.max(...xs) - Math.min(...xs)), sy = (H - 2 * pad) / Math.max(1e-6, Math.max(...ys) - Math.min(...ys));
    const k = Math.min(sx, sy, 60), ox = pad - Math.min(...xs) * k + ((W - pad - padR) - (Math.max(...xs) - Math.min(...xs)) * k) / 2, oy = pad - Math.min(...ys) * k + ((H - 2 * pad) - (Math.max(...ys) - Math.min(...ys)) * k) / 2;
    const P = q => [ox + q[0] * k, oy + q[1] * k];
    let s = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" width="100%" style="background:#fff;font-family:Arial">`;
    // trama isométrica
    for (let i = -20; i <= 40; i++) { const x = i * 40; s += `<line x1="${x}" y1="0" x2="${x + H * 1.732}" y2="${H}" stroke="#EEF5F8"/><line x1="${x}" y1="0" x2="${x - H * 1.732}" y2="${H}" stroke="#EEF5F8"/>`; }
    segs.forEach(({ t, a, b }) => { const [x1, y1] = P(a), [x2, y2] = P(b); const r = red.tramos.find(z => z.id === t.id) || {};
      s += `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${r.cumple === false ? '#C0392B' : '#21A9D8'}" stroke-width="${3 + (r.d_cm || 1)}" stroke-linecap="round"/>`;
      const mx = (x1 + x2) / 2, my = (y1 + y2) / 2, len = Math.hypot(x2 - x1, y2 - y1) || 1, nx = -(y2 - y1) / len * 16, ny = (x2 - x1) / len * 16;
      const lx = mx + (ny > 0 ? -nx : nx), ly = my + (ny > 0 ? -ny : ny);
      s += `<text x="${lx}" y="${ly - 4}" text-anchor="middle" font-size="12" fill="#1B2A4A" font-weight="700" stroke="#fff" stroke-width="4" paint-order="stroke">${t.id} · ${r.diam || ''}"</text><text x="${lx}" y="${ly + 10}" text-anchor="middle" font-size="11" fill="#5A6478" stroke="#fff" stroke-width="4" paint-order="stroke">${String(t.L).replace('.', ',')} m</text>`; });
    Object.entries(pos).forEach(([n, q]) => { const [x, y] = P(q); s += `<circle cx="${x}" cy="${y}" r="10" fill="${n === red.raiz ? '#E8772A' : '#1B2A4A'}"/><text x="${x}" y="${y + 4}" text-anchor="middle" font-size="10" fill="#fff">${n}</text>`;
      const a = (p.artefactos || []).filter(z => String(z.nodo) === String(n)); if (a.length) s += `<text x="${x + 14}" y="${y + 22}" font-size="12" fill="#1B2A4A" font-weight="700" stroke="#fff" stroke-width="4" paint-order="stroke">${a.map(z => z.nombre + ' ' + z.kW + ' kW').join(', ')}</text>`; });
    s += `<g transform="translate(40,${H - 30})"><line x1="0" y1="0" x2="26" y2="15" stroke="#5A6478"/><text x="30" y="20" font-size="10" fill="#5A6478">E</text><line x1="0" y1="0" x2="26" y2="-15" stroke="#5A6478"/><text x="30" y="-14" font-size="10" fill="#5A6478">N</text><line x1="0" y1="0" x2="0" y2="-28" stroke="#5A6478"/><text x="4" y="-30" font-size="10" fill="#5A6478">Arriba</text></g>`;
    return s + '</svg>';
  }
  function hojaIso(p, red) {
    const rows = [titulo('ESQUEMA ISOMÉTRICO DE LA RED'), ...encabezado(p), vacia()];
    const fin = [vacia(), texto('Esquema referencial sin escala (largos limitados a 12 m por tramo para la legibilidad). Nodo naranjo = medidor o regulador. Las direcciones se definen por tramo (E, N, O, S, Arriba, Abajo).', 'small'), ...firma(p)];
    return { nombre: 'ESQUEMA ISOMÉTRICO', rows, svg: isoSVG(red, p), fin };
  }

  function construir(p, res) {
    return [hojaMemoria(p, res.red), hojaCilindros(p, res.red, res.cil, res.T), hojaOC496(p, res.red, res.rec), hojaIso(p, res.red)];
  }

  // ---------- render HTML ----------
  const CSS = `
  .gi-hoja{background:#fff;width:100%;max-width:980px;margin:0 auto 24px;padding:18px 22px;border:1px solid #DCE3EA;font-family:Arial,Helvetica,sans-serif;color:#1B2A4A;page-break-after:always}
  .gi-hoja table{border-collapse:collapse;width:100%;table-layout:fixed;font-size:11px}
  .gi-hoja td{padding:3px 4px;vertical-align:middle;overflow-wrap:anywhere}
  .gi-title{background:#1B2A4A;color:#fff;font-weight:700;font-size:15px;text-align:center;padding:8px!important}
  .gi-band{background:#21A9D8;color:#1B2A4A;font-weight:700;text-align:center}
  .gi-sub{font-weight:700;color:#1B2A4A;padding-top:8px!important}
  .gi-lbl{border:1px solid #9FB3BD;background:#E7F5FB;font-weight:600}
  .gi-lblh{border:1px solid #9FB3BD;background:#1B2A4A;color:#fff;font-weight:600}
  .gi-val,.gi-valc,.gi-num,.gi-numb{border:1px solid #9FB3BD}
  .gi-valc{text-align:center}.gi-num,.gi-numb{text-align:right;font-variant-numeric:tabular-nums}.gi-numb{font-weight:700;color:#1B2A4A}
  .gi-hdr{background:#21A9D8;color:#1B2A4A;font-weight:700;text-align:center;border:1px solid #21A9D8}
  .gi-hdr2{background:#E7F5FB;font-weight:700;text-align:center;border:1px solid #9FB3BD}
  .gi-hl{background:#E8772A;color:#1B2A4A;font-weight:700;text-align:center;border:1px solid #E8772A}
  .gi-tot{border:1px solid #1B2A4A;background:#1B2A4A;color:#fff;font-weight:700}
  .gi-totn{border:1px solid #1B2A4A;background:#FCEBDD;font-weight:700;text-align:right}
  .gi-ok{color:#1B7F3B;font-weight:700;text-align:center;border:1px solid #9FB3BD}.gi-bad{color:#C0392B;font-weight:700;text-align:center;border:1px solid #9FB3BD}
  .gi-txt{}.gi-small{font-size:10px;color:#5A6478}.gi-b{font-weight:700}.gi-unit{text-align:left;color:#5A6478}.gi-badt{color:#C0392B;font-weight:700}
  .gi-signline{border-bottom:1.5px solid #1B2A4A;height:34px}
  .gi-signc{text-align:center;background:#FCEBDD;font-weight:600}
  @media print{.gi-hoja{border:0;max-width:none;padding:0}}`;
  function fmtNum(v, fmt) {
    if (typeof v !== 'number' || !fmt) return v;
    const d = (fmt.split('.')[1] || '').length;
    return v.toLocaleString('es-CL', { minimumFractionDigits: d, maximumFractionDigits: d });
  }
  function aHTML(hojas) {
    const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const tab = rows => `<table><colgroup>${'<col>'.repeat(COLS)}</colgroup>${rows.map(r =>
      `<tr>${r.map(x => x.s === 'none' ? `<td colspan="${x.span}"></td>` : `<td colspan="${x.span}" class="gi-${x.s}">${esc(fmtNum(x.v, x.fmt))}</td>`).join('')}</tr>`).join('')}</table>`;
    return `<style>${CSS}</style>` + hojas.map(h => `<div class="gi-hoja">${tab(h.rows)}${h.svg ? `<div style="margin:8px 0;border:1px solid #DCE3EA">${h.svg}</div>` + tab(h.fin) : ''}</div>`).join('');
  }

  // ---------- XLSX (ExcelJS) ----------
  function aXLSX(hojas, ExcelJS) {
    const wb = new ExcelJS.Workbook(); wb.creator = 'GasBP Chile · GeoIAN';
    const F = (o = {}) => Object.assign({ name: 'Arial', size: 9, color: { argb: 'FF' + PAL.oscuro } }, o);
    const solid = hex => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + hex } });
    const bd = hex => { const s = { style: 'thin', color: { argb: 'FF' + hex } }; return { top: s, left: s, bottom: s, right: s }; };
    const ST = {
      title: { font: F({ size: 13, bold: true, color: { argb: 'FFFFFFFF' } }), fill: solid(PAL.oscuro), alignment: { horizontal: 'center', vertical: 'middle' } },
      band: { font: F({ bold: true, color: { argb: 'FFFFFFFF' } }), fill: solid(PAL.cian), alignment: { horizontal: 'center' } },
      sub: { font: F({ bold: true, size: 10 }) },
      lbl: { font: F({ bold: true }), fill: solid(PAL.cianClaro), border: bd(PAL.borde) },
      lblh: { font: F({ bold: true, color: { argb: 'FFFFFFFF' } }), fill: solid(PAL.oscuro), border: bd(PAL.borde) },
      val: { font: F(), border: bd(PAL.borde) }, valc: { font: F(), border: bd(PAL.borde), alignment: { horizontal: 'center' } },
      num: { font: F(), border: bd(PAL.borde), alignment: { horizontal: 'right' } }, numb: { font: F({ bold: true }), border: bd(PAL.borde), alignment: { horizontal: 'right' } },
      hdr: { font: F({ bold: true, color: { argb: 'FFFFFFFF' } }), fill: solid(PAL.cian), border: bd(PAL.cian), alignment: { horizontal: 'center', vertical: 'middle', wrapText: true } },
      hdr2: { font: F({ bold: true }), fill: solid(PAL.cianClaro), border: bd(PAL.borde), alignment: { horizontal: 'center' } },
      hl: { font: F({ bold: true, color: { argb: 'FFFFFFFF' } }), fill: solid(PAL.naranja), border: bd(PAL.naranja), alignment: { horizontal: 'center' } },
      tot: { font: F({ bold: true, color: { argb: 'FFFFFFFF' } }), fill: solid(PAL.oscuro), border: bd(PAL.oscuro) },
      totn: { font: F({ bold: true }), fill: solid(PAL.naranjaClaro), border: bd(PAL.oscuro), alignment: { horizontal: 'right' } },
      ok: { font: F({ bold: true, color: { argb: 'FF' + PAL.ok } }), border: bd(PAL.borde), alignment: { horizontal: 'center' } },
      bad: { font: F({ bold: true, color: { argb: 'FF' + PAL.bad } }), border: bd(PAL.borde), alignment: { horizontal: 'center' } },
      txt: { font: F(), alignment: { wrapText: true, vertical: 'top' } }, small: { font: F({ size: 8, color: { argb: 'FF' + PAL.gris } }), alignment: { wrapText: true, vertical: 'top' } },
      b: { font: F({ bold: true }), alignment: { wrapText: true, vertical: 'top' } }, unit: { font: F({ color: { argb: 'FF' + PAL.gris } }) },
      badt: { font: F({ bold: true, color: { argb: 'FF' + PAL.bad } }) },
      signline: { border: { bottom: { style: 'medium', color: { argb: 'FF' + PAL.oscuro } } } },
      signc: { font: F({ bold: true }), fill: solid(PAL.naranjaClaro), alignment: { horizontal: 'center' } }
    };
    hojas.filter(h => !h.svg).forEach(h => {
      const ws = wb.addWorksheet(h.nombre, { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } }, views: [{ showGridLines: false }] });
      ws.columns = Array.from({ length: COLS }, () => ({ width: 10.5 }));
      h.rows.forEach((r, i) => {
        const rn = i + 1; let col = 1; let maxLen = 0;
        r.forEach(x => {
          const cell = ws.getCell(rn, col);
          if (x.s !== 'none') {
            cell.value = x.v === '' ? null : x.v;
            const st = ST[x.s] || ST.val; Object.assign(cell, JSON.parse(JSON.stringify(st)));
            if (x.fmt && typeof x.v === 'number') cell.numFmt = x.fmt;
            if (x.span > 1) { ws.mergeCells(rn, col, rn, col + x.span - 1); for (let k = 1; k < x.span; k++) { const cc = ws.getCell(rn, col + k); if (st.border) cc.border = st.border; if (st.fill) cc.fill = st.fill; } }
            if (typeof x.v === 'string') maxLen = Math.max(maxLen, x.v.length / Math.max(1, x.span * 11));
          }
          col += x.span;
        });
        if (h.rows[i][0].s === 'title') ws.getRow(rn).height = 24;
        else if (maxLen > 1) ws.getRow(rn).height = 13 * Math.ceil(maxLen);
        else if (r.some(x => x.s === 'hdr')) ws.getRow(rn).height = 26;
      });
    });
    return wb;
  }

  const API = { construir, aHTML, aXLSX, isoSVG, EVAC_DEF, PAL };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.INFORME = API;
})(this);
