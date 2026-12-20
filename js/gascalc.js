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

    // Longitud de la ruta crítica (para la pérdida unitaria de diseño)
    function largoMax(nodo) {
      const h = porDesde[nodo] || [];
      return h.length ? Math.max(...h.map(t => t.L * fAcc + largoMax(t.hasta))) : 0;
    }
    const Lcrit = largoMax(raiz);
    const jDiseno = gas.dpMax_Pa / Lcrit; // Pa/m

    const res = [];
    function recorrer(nodo, acum) {
      (porDesde[nodo] || []).forEach(t => {
        const kW = potAbajo(t.hasta) * fs;
        const Pm = kW * N.KW_A_MCALH;
        const Le = t.L * fAcc;
        // diámetro mínimo que cumple la pérdida unitaria de diseño
        const sugerido = N.TUBOS_COBRE_L.find(tb => dpPole(Le, Pm, tb, gas.polC) / Le <= jDiseno) || N.TUBOS_COBRE_L[N.TUBOS_COBRE_L.length - 1];
        const usado = (!t.diam || t.diam === 'auto') ? sugerido : tubo(t.diam);
        const dp = dpPole(Le, Pm, usado, gas.polC);
        const dp66 = dpDS66(Le, kW, usado, gas);
        const dph = t.altura_m ? 12 * (1 - gas.d) * (+t.altura_m) : 0; // D.S. 66 e.2 (Pa); negativo = ganancia
        const ac = acum + dp + dph;
        const r = {
          id: t.id, desde: t.desde, hasta: t.hasta, L: t.L, Le, kW, Pm,
          diam: usado.nom, d_cm: usado.d_cm, K: usado.K, sugerido: sugerido.nom,
          dp, dp66, dph, dpAcum: ac,
          Q: Pm / gas.pcs_Mcal, v: velocidad(Pm, gas.pcs_Mcal, usado),
          pFinal: gas.presion_kPa * 1000 - ac,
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
      gas, raiz, Lcrit, jDiseno, tramos: res,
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

  const API = { dpPole, potPole, dpDS66, velocidad, calcularRed, calcularCilindros, tubo };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.GASCALC = API;
})(this);
