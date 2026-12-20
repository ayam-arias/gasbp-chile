/*
 * Datos normativos — Instalaciones interiores de gas en baja presión (Chile)
 * Fuentes: D.S. N°66/2007 (mod. D.S. N°20/2008 y D.S. N°13/2026), D.S. N°67 (presiones de servicio),
 * Guía de Instalaciones de Gas GLP en Baja Presión (PROCOBRE). Ver docs/FUENTES.md.
 * Cada constante indica su origen para que sea verificable.
 */
(function (root) {
  const N = {};

  // Conversión usada por la memoria original y por PROCOBRE (1 kW ≈ 860 kcal/h). Valor exacto: 0,8598.
  N.KW_A_MCALH = 0.86;

  // Gases: constante de Pole modificada (P en Mcal/h, D en cm, L en m, Δp en Pa) — PROCOBRE p.61.
  // presion_kPa: presión nominal de servicio (D.S. 67). dpMax_Pa: D.S. 66 Tabla VIII.
  N.GASES = {
    LICUADO: {
      nombre: 'Gas licuado (GLP)', polC: 0.0017621, presion_kPa: 2.75, dpMax_Pa: 150,
      pcs_Mcal: 22.4, pcs_MJ: 93.78, d: 1.5,
      nota: 'Constante Pole coherente con PCS 93,78 MJ/m³ y d = 1,5 (PROCOBRE p.64). D.S. 66 Tabla VI (2007, original) indicaba 28,6 Mcal/m³ y d = 2,0; el D.S. 20/2008 la reemplazó por valores referenciales y exige usar el PCS y la d del gas a distribuir.'
    },
    NATURAL: {
      nombre: 'Gas natural (RM)', polC: 0.0011916, presion_kPa: 1.8, dpMax_Pa: 120,
      pcs_Mcal: 9.0, pcs_MJ: 37.54, d: 0.59,
      nota: 'PCS RM según D.S. 66 Tabla VI (9,0 Mcal/m³). d = 0,59 tomado de la memoria original; verificar con la distribuidora.'
    },
    CIUDAD: {
      nombre: 'Gas de ciudad (RM)', polC: 0.00053417, presion_kPa: 1.8, dpMax_Pa: 120,
      pcs_Mcal: 4.5, pcs_MJ: 18.84, d: 0.86,
      nota: 'D.S. 66 Tabla VI: 4,5 Mcal/m³ y d = 0,86. La memoria original usaba 1,0 kPa; D.S. 67 fija 1,8 kPa nominal.'
    }
  };

  // Cobre tipo L (NCh 951 / ASTM B88): diámetro interior en cm; K = factor de fricción D.S. 66 Tabla IX.
  N.TUBOS_COBRE_L = [
    { nom: '3/8', d_cm: 1.092, K: 1800 },
    { nom: '1/2', d_cm: 1.384, K: 1800 },
    { nom: '3/4', d_cm: 1.994, K: 1800 },
    { nom: '1', d_cm: 2.604, K: 1800 },
    { nom: '1 1/4', d_cm: 3.212, K: 1980 },
    { nom: '1 1/2', d_cm: 3.824, K: 1980 },
    { nom: '2', d_cm: 5.042, K: 2160 },
    { nom: '2 1/2', d_cm: 6.262, K: 2160 },
    { nom: '3', d_cm: 7.480, K: 2340 },
    { nom: '4', d_cm: 9.920, K: 2420 }
  ];

  // D.S. 66 Tabla XVI — nivel de consumo según superficie construida.
  N.nivelPorSuperficie = function (m2) { return m2 < 50 ? 'Bajo' : (m2 <= 75 ? 'Medio' : 'Alto'); };

  // D.S. 66 Tabla XVII — consumo diario (kW/día). Columnas: 10, 5, 0, -5, -10, -15, -20 °C.
  N.XVII_TEMPS = [10, 5, 0, -5, -10, -15, -20];
  N.TABLA_XVII = {
    'Estufa': { Bajo: [1.7, 3.5, 7.0, 10.5, 14.0, 17.4, 20.9], Medio: [3.5, 10.5, 20.9, 31.4, 41.9, 52.3, 62.8], Alto: [3.5, 14.0, 27.9, 41.9, 55.8, 69.8, 83.7] },
    'Calefón': { Bajo: [2.3, 3.5, 4.6, 4.6, 4.6, 4.6, 4.6], Medio: [7.0, 10.5, 14.0, 14.0, 14.0, 14.0, 14.0], Alto: [7.0, 14.0, 20.9, 20.9, 20.9, 20.9, 20.9] },
    'Cocina': { Bajo: [3.5, 4.6, 5.8, 5.8, 5.8, 5.8, 5.8], Medio: [4.6, 5.8, 7.0, 7.0, 7.0, 7.0, 7.0], Alto: [7.0, 8.1, 9.3, 9.3, 9.3, 9.3, 9.3] },
    'Calefón y Cocina': { Bajo: [5.8, 8.1, 10.5, 10.5, 10.5, 10.5, 10.5], Medio: [11.6, 16.3, 20.9, 20.9, 20.9, 20.9, 20.9], Alto: [14.0, 25.7, 30.2, 30.2, 30.2, 30.2, 30.2] },
    'Estufa, Calefón y Cocina': { Bajo: [7.6, 11.6, 17.4, 20.9, 24.4, 27.9, 31.4], Medio: [15.1, 26.7, 41.9, 52.3, 62.8, 73.3, 83.7], Alto: [17.4, 36.0, 58.2, 72.1, 86.1, 100.0, 114.0] },
    '2 Calefón y Cocina': { Medio: [15.1, 21.5, 27.9, 27.9, 27.9, 27.9, 27.9], Alto: [17.4, 29.1, 40.7, 40.7, 40.7, 40.7, 40.7] },
    'Estufa, 2 Calefón y Cocina': { Medio: [18.6, 32.0, 48.8, 59.3, 69.8, 80.2, 90.7], Alto: [20.9, 43.0, 68.6, 96.1, 96.5, 110.5, 124.4] },
    '2 Estufa, Calefón y Cocina': { Medio: [16.9, 32.0, 52.3, 68.0, 83.7, 99.4, 108.2], Alto: [19.2, 43.0, 72.1, 93.0, 114.0, 134.9, 155.8] },
    '2 Estufa, 2 Calefón y Cocina': { Medio: [20.4, 37.2, 59.3, 75.0, 90.7, 106.4, 115.1], Alto: [22.7, 50.0, 82.6, 103.5, 124.4, 145.4, 166.3] }
  };

  // D.S. 66 Tabla XVIII — razón de vaporización (kW). Columnas: 15, 10, 5, 0, -5, -10, -15, -20 °C.
  N.XVIII_TEMPS = [15, 10, 5, 0, -5, -10, -15, -20];
  N.TABLA_XVIII = {
    45: { Intermitente: [44, 41, 37, 34, 30, 28, 23, 17], Continuo: [38, 35, 31, 28, 24, 21, 16, 10] },
    15: { Intermitente: [20, 19, 17, 16, 15, 14, 12, 9], Continuo: [17, 16, 14, 13, 12, 10, 8, 6] }
  };

  // D.S. 66 art. 63.3.2 — f.7
  N.PCS_PROPANO_KWH_KG = 13.96;
  N.DIAS_REPOSICION = 20;

  // D.S. 66 Tabla VII — factores de simultaneidad (Co, Ca y Co, Ca Co y E, Otros).
  N.TABLA_VII = [
    [1, 1, 1.00, 1.00, 1.00, 1.00], [2, 2, 0.90, 0.82, 0.84, 0.93], [3, 3, 0.73, 0.63, 0.67, 0.76],
    [4, 4, 0.64, 0.54, 0.59, 0.66], [5, 5, 0.58, 0.48, 0.54, 0.61], [6, 6, 0.54, 0.43, 0.49, 0.57],
    [7, 7, 0.50, 0.40, 0.46, 0.54], [8, 8, 0.48, 0.38, 0.45, 0.51], [9, 9, 0.46, 0.36, 0.43, 0.49],
    [10, 10, 0.44, 0.34, 0.41, 0.48], [11, 15, 0.40, 0.31, 0.38, 0.44], [16, 20, 0.36, 0.27, 0.35, 0.40],
    [21, 30, 0.32, 0.24, 0.32, 0.38], [31, 44, 0.28, 0.21, 0.29, 0.35], [45, 58, 0.26, 0.19, 0.28, 0.32],
    [59, 72, 0.24, 0.18, 0.27, 0.31], [73, 86, 0.23, 0.17, 0.26, 0.30], [87, 100, 0.22, 0.16, 0.25, 0.29],
    [101, 133, 0.20, 0.15, 0.24, 0.28], [134, 166, 0.19, 0.14, 0.23, 0.27], [167, 200, 0.18, 0.13, 0.22, 0.26]
  ];
  N.TABLA_VII_COLS = ['Co', 'Ca y Co', 'Ca, Co y E', 'Otros'];

  // Temperatura de cálculo por comuna (tabla del curso, basada en NCh1079 + 5 °C, D.S. 66 art. 63.3.3).
  N.TEMP_COMUNAS = {
    'Ancud': -5, 'Antofagasta': 10, 'Arauco': 0, 'Arica': 10, 'Aysen': -5, 'Balmaceda': -20, 'Baquedano': 10,
    'Batuco': 5, 'Buin': 5, 'Calama': -5, 'Caldera': 10, 'Calera de Tango': 5, 'Castro': -5, 'Catalina': 10,
    'Cauquenes': 0, 'Cerrillos': 5, 'Cerro Navia': 5, 'Colina': 5, 'Combarbalá': 5, 'Concepción': 0,
    'Conchalí': 5, 'Constitución': 5, 'Copiapó': 5, 'Coquimbo': 5, 'Coronel': 0, 'Coyhaique': 5,
    'Curacaví': 5, 'Curicó': 0, 'Chanco': 5, 'Chañaral': 10, 'Chillán': 0, 'El Bosque': 5, 'El Monte': 5,
    'El Teniente': -15, 'Estación Central': 5, 'Farellones': -20, 'Huara': 10, 'Huasco': 10, 'Huechuraba': 5,
    'Illapel': 5, 'Independencia': 5, 'Iquique': 10, 'Isla Juan Fernández': 10, 'Isla de Maipo': 5,
    'Isla de Pascua': 10, 'La Cisterna': 5, 'La Florida': 5, 'La Granja': 5, 'La Pintana': 5, 'La Reina': 0,
    'La Serena': 5, 'Lampa': 5, 'Las Condes': 0, 'Lebu': 0, 'Linares': 0, 'Lo Barnechea': 0, 'Lo Espejo': 5,
    'Lo Prado': 5, 'Lonquimay': -15, 'Los Andes': 0, 'Los Vilos': 5, 'Macul': 0, 'Maipú': 5, 'Malloco': 5,
    'María Pinto': 5, 'María Elena': 10, 'Melipilla': 5, 'Ñuñoa': 5, 'Ovalle': 5, 'Paine': 5,
    'Pedro Aguirre Cerda': 5, 'Peñaflor': 5, 'Peñalolén': 0, 'Pichilemu': 5, 'Pirque': 0, 'Pisagua': 10,
    'Potrerillos': -15, 'Pozo Almonte': 10, 'Providencia': 5, 'Pudahuel': 5, 'Pueblo Hundido': 5,
    'Puente Alto': 0, 'Puerto Montt': 0, 'Puerto Natales': -5, 'Punta Arenas': -5, 'Quilicura': 5,
    'Quillagua': 10, 'Quinta Normal': 5, 'Quintero': 0, 'Rancagua': 0, 'Recoleta': 5, 'Refresco': 10,
    'Renca': 5, 'San Antonio': 5, 'San Bernardo': 5, 'San Felipe': 5, 'San Joaquín': 5,
    'San José de Maipo': 0, 'San Miguel': 5, 'San Pedro (Stgo.)': 5, 'San Ramón': 5, 'Santiago': 5,
    'Talca': 0, 'Taltal': 10, 'Tocopilla': 10, 'Tomé': 0, 'Talcahuano': 0, 'Talagante': 5, 'Til-Til': 5,
    'Valdivia': 0, 'Valparaíso': 5, 'Vallenar': 5, 'Vicuña': 5, 'Viña del Mar': 5, 'Vitacura': 0
  };

  // D.S. 66 art. 45.2.9 e.1 — f.2 (P en kW, D en mm, Δp en Pa, PCS en MJ/m³)
  N.F2_COEF = 2.68 * Math.pow(10, -7.5);

  // Longitud equivalente de accesorios, en diámetros (L/D). El D.S. 66 exige considerar los accesorios
  // (45.2.9 c.2) pero no los tabula: se usan las relaciones L/D de la práctica técnica (tabla N°18, NAG/Gas del Estado),
  // calculadas con un diámetro provisorio y luego verificadas.
  N.ACCESORIOS_LD = { codo90: 30, codo45: 14, teeDirecta: 20, tee90: 60, llave: 100 };
  N.ACCESORIOS_NOMBRE = { codo90: 'Codo 90°', codo45: 'Codo 45°', teeDirecta: 'Tee paso directo', tee90: 'Tee flujo a 90°', llave: 'Llave de paso' };

  // D.S. 66 art. 70.2.1 — volumen de recintos
  N.ALTURA_MAX_VOLUMEN = 2.4;                 // m
  N.volMinTipoA = Pt => Pt <= 16 ? 8 : Pt - 8; // Tabla XX (artefactos tipo A, excepto estufas)
  N.volMinEstufa = Pt => Math.max(15, Pt / 0.093); // f.8, mínimo 15 m³

  // D.S. 66 Tabla XXI — superficie libre mínima de ventilación (cm²) según Pt de artefactos de circuito abierto (A y B)
  N.ventilacionMin = (Pt, tipo) => tipo === 'Indirecta' ? (Pt <= 25 ? 125 : 5 * Pt) : (Pt <= 25 ? 100 : 4 * Pt);
  N.VENT_CONDUCTO_LARGO = 1.5; // conducto > 3 m: +50 %

  // D.S. 66 Tabla XXII — posición de las aberturas (resumen)
  N.TABLA_XXII = {
    masDenso: 'Gas más denso que el aire (GLP): dos aberturas, cada una de al menos la mitad de la Tabla XXI. Inferior a una altura de hasta 15 cm del suelo; superior a al menos 1,80 m del suelo o hasta 40 cm del techo (o campana/extractor).',
    menosDenso: 'Gas menos denso que el aire (GN/GC): hasta 16 kW, ventilación directa con extremo inferior a ≥ 1,80 m del suelo o ≤ 40 cm del techo. Sobre 16 kW, dos aberturas de al menos la mitad cada una: inferior hasta 50 cm del suelo y superior a ≥ 1,80 m.'
  };

  // D.S. 66 Tabla XXXIII — diámetro interior mínimo de conductos con descarga directa en fachada (art. 81.4.1)
  N.TABLA_XXXIII = [[9.5, 83], [11.5, 90], [17.5, 115], [24.0, 125], [24.4, 139]];
  N.diamConductoFachada = W => { const f = N.TABLA_XXXIII.find(([w]) => W <= w); return f ? f[1] : null; };

  // Hermeticidad
  N.HERMETICIDAD = {
    nueva: { factor: 1.5, kTiempo: 214, tMin: 15, tMax: 60, caidaMax_kPa: 1, fuente: 'D.S. 66 art. 78.3.5 (f.11)' },
    enUso: { caidaMax_Pa: 70, t_min: 5, vol_L: 30, fuente: 'Protocolo de inspección periódica, Res. Ex. SEC 1250/2009, 6.1.5' },
    curso: { factor: 3, nota: 'Criterio práctico del Módulo 4 del curso (3 veces la presión de servicio, sin caída). Es más exigente que el reglamento.' }
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = N; else root.NORMATIVA = N;
})(this);
