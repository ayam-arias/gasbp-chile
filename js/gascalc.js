/*
 * Motor de cálculo — red de gas en baja presión (cobre tipo L) y cilindros de GLP.
 * Implementa: Pole modificada (SEC/PROCOBRE), D.S. 66 f.2 (verificación), velocidad,
 * variación por altura (D.S. 66 e.2) y cantidad de cilindros (D.S. 66 art. 63).
 */
(function (root) {
  const N = (typeof require !== 'undefined') ? require('./normativa.js') : root.NORMATIVA;

  const tubo = (nom) => {
    const t = N.TUBOS_COBRE_L.find(x => String(x.nom) === String(nom).trim());
    if (!t) throw new Error('Diámetro no tabulado: ' + nom);
    return t;
  };

  // Pole modificada: Δp = L · (P / (C·K·D^2,5))²   [Pa]   (P Mcal/h, D cm, L m)
  function dpPole(L, P_Mcal, t, C) { return L * Math.pow(P_Mcal / (C * t.K * Math.pow(t.d_cm, 2.5)), 2); }
  // Potencia admisible Pole: P = C·K·(Δp/L)^0,5·D^2,5
  function potPole(L, dp, t, C) { return C * t.K * Math.sqrt(dp / L) * Math.pow(t.d_cm, 2.5); }
  // D.S. 66 f.2: P[kW] = 2,68·10^-7,5 · K · [D⁵·Δp/(d·L)]^0,5 · PCS  →  Δp = d·L·(P/(c·K·PCS))² / D⁵
  function dpDS66(L, P_kW, t, gas) {
    const Dmm = t.d_cm * 10;
    return gas.d * L * Math.pow(P_kW / (N.F2_COEF * t.K * gas.pcs_MJ), 2) / Math.pow(Dmm, 5);
  }
  // Velocidad media [m/s]
  function velocidad(P_Mcal, pcs_Mcal, t) {
    const Q = P_Mcal / pcs_Mcal;               // m³/h
    const A = Math.PI * Math.pow(t.d_cm / 100, 2) / 4; // m²
    return Q / A / 3600;
  }

  /**
   * proyecto = {
   *   gas: 'LICUADO'|'NATURAL'|'CIUDAD', presion_kPa?, dpMax_Pa?, pcs_Mcal?, d?,
   *   artefactos: [{ id, nombre, tipo, kW, nodo }],
   *   tramos: [{ id, desde, hasta, L, diam ('auto' o nominal), altura_m? }],
   *   accesorios_pct?: 0, simultaneidad?: 1
   * }
   */
  function calcularRed(p) {
    const base = N.GASES[p.gas];
    if (!base) throw new Error('Tipo de gas no válido');
    const gas = Object.assign({}, base);
    ['presion_kPa', 'dpMax_Pa', 'pcs_Mcal', 'd'].forEach(k => { if (p[k] != null && p[k] !== '') gas[k] = +p[k]; });
    const fs = p.simultaneidad != null ? +p.simultaneidad : 1;
    const fAcc = 1 + (+p.accesorios_pct || 0) / 100;
    const tramos = p.tramos.map(t => Object.assign({}, t, { L: +t.L }));
    const arts = (p.artefactos || []).map(a => Object.assign({}, a, { kW: +a.kW }));

    // Topología: hijos de cada nodo
    const porDesde = {};
    tramos.forEach(t => { (porDesde[t.desde] = porDesde[t.desde] || []).push(t); });
    const nodosDestino = new Set(tramos.map(t => String(t.hasta)));
    const raices = [...new Set(tramos.map(t => String(t.desde)))].filter(n => !nodosDestino.has(n));
    if (raices.length !== 1) throw new Error('La red debe tener un único nodo de abastecimiento (encontrados: ' + raices.join(', ') + ')');
    const raiz = raices[0];

    // Potencia aguas abajo de cada nodo
    const potNodo = {};
    arts.forEach(a => { potNodo[a.nodo] = (potNodo[a.nodo] || 0) + a.kW; });
    const memo = {};
    function potAbajo(nodo) {
      if (memo[nodo] != null) return memo[nodo];
      let s = potNodo[nodo] || 0;
      (porDesde[nodo] || []).forEach(t => { s += potAbajo(t.hasta); });
      return (memo[nodo] = s);
    }

    const LD = N.ACCESORIOS_LD;
    const sumLD = t => ['codo90', 'codo45', 'teeDirecta', 'tee90', 'llave'].reduce((s, k) => s + (+t[k] || 0) * LD[k], 0);
    const elegir = (Le, Pm, j) => N.TUBOS_COBRE_L.find(tb => dpPole(Le, Pm, tb, gas.polC) / Le <= j) || N.TUBOS_COBRE_L[N.TUBOS_COBRE_L.length - 1];
    const fijo = t => (!t.diam || t.diam === 'auto') ? null : tubo(t.diam);

    // Longitud de la ruta crítica para una función de longitud por tramo
    function largoMax(nodo, fL) {
      const h = porDesde[nodo] || [];
      return h.length ? Math.max(...h.map(t => fL(t) + largoMax(t.hasta, fL))) : 0;
    }
    // Paso 1: diámetro provisorio con longitudes reales (+ % accesorios)
    const j0 = gas.dpMax_Pa / largoMax(raiz, t => t.L * fAcc);
    tramos.forEach(t => {
      t._Pm = potAbajo(t.hasta) * fs * N.KW_A_MCALH;
      t._prov = fijo(t) || elegir(t.L * fAcc, t._Pm, j0);
      t._Lacc = sumLD(t) * t._prov.d_cm / 100;   // m
      t._Le = t.L * fAcc + t._Lacc;
    });
    // Paso 2: pérdida unitaria definitiva con longitudes equivalentes
    const Lcrit = largoMax(raiz, t => t._Le);
    const jDiseno = gas.dpMax_Pa / Lcrit; // Pa/m

    const res = [];
    function recorrer(nodo, acum) {
      (porDesde[nodo] || []).forEach(t => {
        const kW = potAbajo(t.hasta) * fs;
        const Pm = kW * N.KW_A_MCALH;
        const Le = t._Le;
        const sugerido = elegir(Le, Pm, jDiseno);
        const usado = fijo(t) || sugerido;
        const dp = dpPole(Le, Pm, usado, gas.polC);
        const dp66 = dpDS66(Le, kW, usado, gas);
        const dph = t.altura_m ? 12 * (gas.d - 1) * (+t.altura_m) : 0; // D.S. 66 e.2: variación 12·(1−d)·h; como pérdida al subir = 12·(d−1)·h (GLP pierde, GN gana)
        const ac = acum + dp + dph;
        const r = {
          id: t.id, desde: t.desde, hasta: t.hasta, L: t.L, Lacc: t._Lacc, Le, kW, Pm,
          diam: usado.nom, d_cm: usado.d_cm, K: usado.K, sugerido: sugerido.nom, provisorio: t._prov.nom,
          dp, dp66, dph, dpAcum: ac,
          Q: Pm / gas.pcs_Mcal, v: velocidad(Pm, gas.pcs_Mcal, usado),
          pFinal: gas.presion_kPa * 1000 - ac,
          volumen_m3: Math.PI * Math.pow(usado.d_cm / 100, 2) / 4 * t.L,
          cumple: ac <= gas.dpMax_Pa + 1e-9
        };
        res.push(r);
        recorrer(t.hasta, ac);
      });
    }
    recorrer(raiz, 0);

    const potTotal = arts.reduce((s, a) => s + a.kW, 0);
    const dpMaxRed = Math.max(...res.map(r => r.dpAcum));
    return {
      gas, raiz, Lcrit, jDiseno, j0, tramos: res, volumenRed_m3: res.reduce((a, r) => a + r.volumen_m3, 0),
      potTotal_kW: potTotal, potTotal_Mcal: potTotal * N.KW_A_MCALH,
      dpMaxRed, cumple: res.every(r => r.cumple),
      tipoInstalacion: potTotal <= 60 ? 'Tipo 3 (≤ 60 kW, baja presión) — Instalador Clase 3' : 'Tipo 2 (> 60 kW) — requiere Instalador Clase 2 o 1'
    };
  }

  function idxTemp(lista, T) {
    // Se usa la columna igual o inmediatamente más fría (criterio conservador)
    const cand = lista.map((t, i) => [t, i]).filter(([t]) => t <= T);
    if (!cand.length) return lista.length - 1;
    return cand.reduce((a, b) => (b[0] > a[0] ? b : a))[1];
  }

  /**
   * c = { potTotal_kW, tempC, cilindro: 45|15, regimen: 'Intermitente'|'Continuo',
   *       combinacion (clave Tabla XVII), superficie_m2 | nivel, contenido_kg? }
   */
  function calcularCilindros(c) {
    const cil = +c.cilindro || 45;
    const kg = +c.contenido_kg || cil;
    const reg = c.regimen || 'Intermitente';
    const iV = idxTemp(N.XVIII_TEMPS, +c.tempC);
    const Rv = N.TABLA_XVIII[cil][reg][iV];
    const nVapExacto = c.potTotal_kW / Rv;
    const nVap = Math.ceil(nVapExacto - 1e-9);

    const nivel = c.nivel || N.nivelPorSuperficie(+c.superficie_m2);
    const fila = N.TABLA_XVII[c.combinacion];
    if (!fila) throw new Error('Combinación de artefactos no tabulada');
    const nivelUsado = fila[nivel] ? nivel : (nivel === 'Bajo' ? 'Medio' : nivel);
    const iC = idxTemp(N.XVII_TEMPS, +c.tempC);
    const Cd = fila[nivelUsado][iC];
    const nConExacto = Cd * N.DIAS_REPOSICION / (N.PCS_PROPANO_KWH_KG * kg);
    const nCon = Math.ceil(nConExacto - 1e-9);

    const nSel = Math.max(nVap, nCon);
    return {
      Rv, tempTablaXVIII: N.XVIII_TEMPS[iV], nVapExacto, nVap,
      nivel, nivelUsado, Cd, tempTablaXVII: N.XVII_TEMPS[iC], nConExacto, nCon,
      nSeleccion: nSel, nTotal: nSel * 2, cilindro: cil, kg, regimen: reg
    };
  }

  /**
   * Recintos y artefactos (D.S. 66 art. 70 y 81; formato O.C. SEC 496/2008)
   * recintos: [{ id, nombre, largo, ancho, alto, ventilacion: 'Directa'|'Indirecta', sup_cm2, inf_cm2, conductoLargo: bool }]
   * artefactos: [{ nombre, kW, tipoArt: 'A'|'B'|'C', recinto, kWutil? }]
   */
  function calcularRecintos(recintos, artefactos, gasKey) {
    const masDenso = gasKey === 'LICUADO';
    const rec = (recintos || []).map(r => {
      const arts = (artefactos || []).filter(a => a.recinto === r.id);
      const esEstufa = a => /estufa/i.test(a.nombre || '');
      const PtEst = arts.filter(a => a.tipoArt === 'A' && esEstufa(a)).reduce((s, a) => s + +a.kW, 0);
      const PtA = arts.filter(a => a.tipoArt === 'A' && !esEstufa(a)).reduce((s, a) => s + +a.kW, 0);
      const PtAB = arts.filter(a => a.tipoArt === 'A' || a.tipoArt === 'B').reduce((s, a) => s + +a.kW, 0);
      const vol = (+r.largo) * (+r.ancho) * Math.min(+r.alto, N.ALTURA_MAX_VOLUMEN);
      const volMin = Math.max(PtEst > 0 ? N.volMinEstufa(PtEst) : 0, PtA > 0 ? N.volMinTipoA(PtA) : 0);
      const Sreq = PtAB > 0 ? N.ventilacionMin(PtAB, r.ventilacion) * (r.conductoLargo ? N.VENT_CONDUCTO_LARGO : 1) : 0;
      const sup = +r.sup_cm2 || 0, inf = +r.inf_cm2 || 0;
      const cumpleVent = Sreq === 0 || (sup + inf >= Sreq && Math.min(sup, inf) >= Sreq / 2);
      return { ...r, arts: arts.map(a => a.nombre), PtEst, PtA, PtAB, vol, volMin, cumpleVol: vol >= volMin - 1e-9,
        Sreq, Sdisp: sup + inf, cumpleVent, posicion: masDenso ? N.TABLA_XXII.masDenso : N.TABLA_XXII.menosDenso };
    });
    const conductos = (artefactos || []).filter(a => a.tipoArt === 'B').map(a => {
      const W = a.kWutil ? +a.kWutil : +a.kW;
      const d = N.diamConductoFachada(W);
      return { nombre: a.nombre, W, estimado: !a.kWutil, dMin_mm: d,
        nota: d ? `Ø interior mínimo ${d} mm si descarga directo a fachada (Tabla XXXIII)` :
          `Potencia útil ${W.toFixed(1).replace('.', ',')} kW > 24,4 kW: no puede descargar directo a fachada (art. 81.4.1); se requiere conducto vertical (4 vientos)` };
    });
    return { recintos: rec, conductos };
  }

  /** Prueba de hermeticidad: volumen en m³, presión de servicio en kPa */
  function calcularHermeticidad(vol_m3, presion_kPa) {
    const H = N.HERMETICIDAD, vL = vol_m3 * 1000;
    return {
      vol_m3, vol_L: vL,
      nueva: { p_kPa: H.nueva.factor * presion_kPa, t_min: Math.min(H.nueva.tMax, Math.max(H.nueva.tMin, vol_m3 * H.nueva.kTiempo)), caidaMax_kPa: H.nueva.caidaMax_kPa, fuente: H.nueva.fuente },
      enUso: { p_kPa: presion_kPa, t_min: H.enUso.t_min + 5 * Math.ceil(Math.max(0, vL - H.enUso.vol_L) / H.enUso.vol_L), caidaMax_Pa: H.enUso.caidaMax_Pa, fuente: H.enUso.fuente },
      curso: { p_kPa: H.curso.factor * presion_kPa, nota: H.curso.nota }
    };
  }

  const API = { dpPole, potPole, dpDS66, velocidad, calcularRed, calcularCilindros, calcularRecintos, calcularHermeticidad, tubo };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.GASCALC = API;
})(this);
