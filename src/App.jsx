import React, { useState, useEffect, useMemo, useRef } from 'react';
import { setDoc, deleteDoc, doc, onSnapshot, query, where, writeBatch } from 'firebase/firestore';
import { useCotizacionesOficiales } from './cotizaciones';
import {
  Building2,
  Plus,
  Trash2,
  Printer,
  Upload,
  CheckCircle2,
  Cloud,
  AlertTriangle,
  LogOut,
  FolderOpen,
  X,
  Search,
  Edit3,
  FileSpreadsheet,
  FileText,
  ClipboardList,
  ShieldCheck,
  RotateCcw,
  SlidersHorizontal,
  Eye,
  EyeOff
} from 'lucide-react';
import fondoIngreso from './ingreso-honorarios.jpg';
import { INITIAL_RUBROS } from './matriz.js';
import TextoEditable from './TextoEditable.jsx';
import {
  db,
  refMatriz,
  refCuenta,
  refPresupuestos,
  refPropuestas,
  guardarMatrizInicial,
  esCorreoValido,
  enviarEnlaceDeClave,
  ingresar,
  recuperarSesion,
  cerrarSesionNube,
  mensajeErrorAcceso,
  cuentasDelNavegador,
  subirCuentaLocal
} from './nube.js';

// Fecha del equipo: con la hora universal, después de las 21 en Uruguay saldría la de mañana
const HOY_ISO = new Date().toLocaleDateString('sv-SE');

const DETALLE_INICIAL = new Map(INITIAL_RUBROS.map((r) => [r.id, r.detalle]));

const ETAPAS = [
  { k: 'pAnte', activa: 'e1', total: 'e1Total', corto: 'Anteproyecto', nombre: 'Anteproyecto Arquitectónico' },
  { k: 'pPerm', activa: 'e2', total: 'e2Total', corto: 'Permisos', nombre: 'Permiso ante Organismos (Intendencia / BPS)' },
  { k: 'pEjec', activa: 'e3', total: 'e3Total', corto: 'Proyecto ejecutivo', nombre: 'Proyecto Ejecutivo' },
  { k: 'pDir', activa: 'e4', total: 'e4Total', corto: 'Dirección de obra', nombre: 'Dirección de Obra' }
];

// ============================================================================
// CARGADOR DINÁMICO DE SHEETJS (.XLSX / .XLSM) PARA LEER MATRIZ_LOCAL (ADMIN)
// ============================================================================
function cargarSheetJs() {
  return new Promise((resolve, reject) => {
    if (typeof window !== 'undefined' && window.XLSX) {
      resolve(window.XLSX);
      return;
    }
    const existing = document.querySelector('script[data-sheetjs="true"]');
    if (existing) {
      existing.addEventListener('load', () => resolve(window.XLSX));
      existing.addEventListener('error', () => reject(new Error('No se pudo cargar SheetJS')));
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
    script.async = true;
    script.dataset.sheetjs = 'true';
    script.onload = () => (window.XLSX ? resolve(window.XLSX) : reject(new Error('SheetJS no disponible')));
    script.onerror = () => reject(new Error('Error descargando librería Excel'));
    document.head.appendChild(script);
  });
}

// ============================================================================
// CATÁLOGO INICIAL DE RUBROS (BASADO EN MATRIZ_LOCAL DE TU EXCEL)
// ============================================================================

const INITIAL_DESCRIPCION_PROYECTO =
  'Se propone la intervención proyectual y técnica conforme a los rubros detallados, incluyendo los recaudos gráficos y escritos necesarios para su correcta ejecución.';

const INITIAL_GASTOS_CONFIG = {
  municipal: {
    activo: false,
    intendencia: 'CANELONES',
    supObra: 250,
    supRegu: 0,
    supDemol: 0,
    destino: 'VIVIENDA',
    categoria: 'ECONOMICA',
    banosCocinas: 2,
    opcionEspecial: false,
    otrosM2: 0,
    antiguedadMvd: 1.0,
    toleranciaIdx: 0
  },
  bomberos: {
    activo: false,
    destino: 'RESIDENCIAL',
    superficie: 250,
    tramoAlturaIdx: 0,
    excepcionIdx: 0,
    personasCapacitar: 2,
    incluirCopiaPlanos: false
  },
  bps: {
    activo: false,
    mesesGestoria: 1,
    costoMesGestoria: 8500,
    jornalesEstimados: 10,
    valorJornal: 1700
  },
  planos: {
    activo: false,
    laminas: 10,
    precioLamina: 350,
    calcoEscaneo: 0
  },
  timbres: {
    activo: false,
    cantidad: 15,
    valorUnitario: 270,
    extra: 0
  },
  viaticos: {
    activo: false,
    visitas: 10,
    kmPorViaje: 280,
    precioKm: 5,
    peajesPorViaje: 720
  },
  asesores: {
    activo: false,
    hidraulico: 150000,
    transito: 0,
    estructura: 0
  },
  comercialCanelones: {
    activo: false,
    superficie: 100,
    tipo: 'B',
    inscripcionBromatologica: false,
    categoria: 3,
    personasCurso: 0,
    personasPrueba: 0
  }
};

// ============================================================================
// UTILIDADES DE CÁLCULO (RÉPLICA EXACTA DE MÓDULOS VBA 1, 2 Y 3)
// ============================================================================
function normalizarTexto(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

// Una etapa en 0 % es válida (demolición no lleva anteproyecto): solo se usa la
// distribución general cuando el rubro no trae ninguna.
function etapasDeRubro(r) {
  const etapas = {
    pAnte: Number(r?.pAnte) || 0,
    pPerm: Number(r?.pPerm) || 0,
    pEjec: Number(r?.pEjec) || 0,
    pDir: Number(r?.pDir) || 0
  };
  const suma = etapas.pAnte + etapas.pPerm + etapas.pEjec + etapas.pDir;
  return suma > 0 ? etapas : { pAnte: 15, pPerm: 25, pEjec: 25, pDir: 35 };
}

function parseNum(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  const s = String(v ?? '').trim().replace(/[^0-9,.-]/g, '');
  if (!s) return 0;
  if (s.includes(',') && s.includes('.')) {
    return s.lastIndexOf(',') > s.lastIndexOf('.')
      ? Number(s.replace(/\./g, '').replace(',', '.')) || 0
      : Number(s.replace(/,/g, '')) || 0;
  }
  return Number(s.replace(',', '.')) || 0;
}

function fmtNum(v, decimals = 0) {
  const n = parseNum(v);
  return n.toLocaleString('es-UY', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals
  });
}

function fmtPct(v) {
  const n = parseNum(v);
  return `${n.toLocaleString('es-UY', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1
  })}%`;
}

// Porcentaje para títulos: sin decimales cuando es entero (15 %, 12,5 %)
const fmtPctCorto = (v) => `${parseNum(v).toLocaleString('es-UY', { maximumFractionDigits: 1 })}\u00a0%`;

// Con 100 % de descuento el rubro queda en $ 0
const limitarPct = (v) => Math.min(100, Math.max(0, parseNum(v)));

const fmtFecha = (iso) => String(iso || '').replace(/^(\d{4})-(\d{2})-(\d{2})$/, '$3/$2/$1');

// En el Excel los rubros de obra repiten los porcentajes por etapa dentro del texto; la hoja ya los calcula
const limpiarDetalleExcel = (texto) =>
  String(texto ?? '')
    .trim()
    .replace(/\s*(en 4 etapas)?\s*[:(][^%]*%.*$/i, '.');

// Input numérico minimalista: muestra separador de miles (y decimales con coma) con la unidad pegada al número
function NumericInput({
  value,
  onChange,
  onEnter,
  unit = '',
  decimals = 0,
  placeholder = '0',
  className = '',
  inputClassName = '',
  unitClassName = ''
}) {
  const [focused, setFocused] = useState(false);
  const [rawText, setRawText] = useState('');

  const displayValue = focused
    ? rawText
    : value === '' || value === null || value === undefined
    ? ''
    : fmtNum(value, decimals);

  return (
    <div
      className={`flex items-center rounded-lg border border-neutral-300 bg-white px-2.5 py-1.5 transition focus-within:border-neutral-900 focus-within:ring-1 focus-within:ring-neutral-900/15 ${className}`}
    >
      <input
        type="text"
        inputMode="decimal"
        value={displayValue}
        placeholder={placeholder}
        onFocus={(e) => {
          const campo = e.target;
          // Al enfocar cambia el texto (1.000 pasa a 1000): se vuelve a seleccionar para reemplazarlo
          requestAnimationFrame(() => document.activeElement === campo && campo.select());
          setFocused(true);
          const strVal =
            value === '' || value === null || value === undefined
              ? ''
              : String(parseNum(value)).replace('.', ',');
          setRawText(strVal);
        }}
        onBlur={() => setFocused(false)}
        onChange={(e) => {
          const limpio = e.target.value.replace(/[^0-9.,]/g, '');
          setRawText(limpio);
          onChange(limpio === '' ? '' : parseNum(limpio));
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter' && onEnter) {
            e.preventDefault();
            onEnter();
          }
        }}
        className={`w-full min-w-0 bg-transparent text-right font-semibold text-neutral-950 tabular-nums focus:outline-none placeholder:text-neutral-400 ${inputClassName}`}
      />
      {unit && (
        <span className={`ml-1 text-[11px] font-semibold text-neutral-600 shrink-0 select-none ${unitClassName}`}>
          {unit}
        </span>
      )}
    </div>
  );
}

function obtenerTituloProfesional(textoNombres) {
  const txt = String(textoNombres || '').trim();
  if (!txt) return 'Arquitecto';
  // Un estudio no lleva título: ya dice lo que es
  if (/\b(arquitectos|arquitectas|arquitectura|estudio|taller|asociados|asociadas|srl|sas|ltda)\b/i.test(txt)) return '';
  const low = ` ${txt.toLowerCase()} `;
  if (low.includes(' y ') || low.includes(' e ') || /[\/&+,-]/.test(txt)) {
    return 'Arquitectos';
  }
  const limpio = txt
    .toLowerCase()
    .replace(/^(arquitecta|arquitecto|arq\.|arq)\s+/i, '')
    .trim();
  const primerNombre = (limpio.split(/\s+/)[0] || '').trim();
  const femeninosSinA = new Set([
    'beatriz', 'carmen', 'ines', 'inés', 'mercedes', 'raquel', 'sol', 'pilar',
    'rocio', 'rocío', 'belen', 'belén', 'guadalupe', 'luz', 'noemi', 'noemí',
    'ester', 'esther', 'ruth', 'miriam', 'mabel', 'gladys', 'iris', 'abril',
    'jazmin', 'jazmín', 'marisol', 'lourdes', 'soledad', 'dolores', 'consuelo'
  ]);
  if (
    (primerNombre.endsWith('a') && !['luca', 'borja', 'nikola'].includes(primerNombre)) ||
    femeninosSinA.has(primerNombre)
  ) {
    return 'Arquitecta';
  }
  return 'Arquitecto';
}

// Escala gradual interpolada exacta de CalcularDescuentoGradualM2 (0 a 60%)
function calcularDescuentoAutomaticoM2(sup) {
  const m2 = Number(sup) || 0;
  const escalasM2 = [1, 100, 200, 400, 800, 1000, 2000, 10000];
  const escalasDto = [0, 5, 10, 20, 30, 40, 50, 60];
  if (m2 <= 1) return 0;
  if (m2 >= 10000) return 60;
  for (let i = 0; i < escalasM2.length - 1; i++) {
    if (m2 >= escalasM2[i] && m2 <= escalasM2[i + 1]) {
      const frac = (m2 - escalasM2[i]) / (escalasM2[i + 1] - escalasM2[i]);
      return escalasDto[i] + frac * (escalasDto[i + 1] - escalasDto[i]);
    }
  }
  return 0;
}

// Liquidación oficial exacta de las 4 Intendencias (Canelones, Montevideo, Maldonado, Colonia)
function calcularGastoMunicipalUYU(cfgMun, cot) {
  const uiVal = Number(cot.ui) || 6.7291;
  const urIMC = Number(cot.ur) || 1951.01;
  const m2PC = Math.max(0, Number(cfgMun.supObra) || 0);
  const m2Regu = Math.max(0, Number(cfgMun.supRegu) || 0);
  const m2Dem = Math.max(0, Number(cfgMun.supDemol) || 0);
  const vSan = Math.max(0, Number(cfgMun.banosCocinas) || 0);
  const vExt = Math.max(0, Number(cfgMun.otrosM2) || 0);
  const destino = String(cfgMun.destino || 'VIVIENDA').toUpperCase();
  const categoria = String(cfgMun.categoria || 'MEDIANA').toUpperCase();
  const opcEsp = Boolean(cfgMun.opcionEspecial);
  const tolIdx = Number(cfgMun.toleranciaIdx) || 0;

  if (cfgMun.intendencia === 'CANELONES') {
    const m2Tot = m2PC + m2Regu;
    if (m2Tot + m2Dem <= 0) return { total: 0, detalle: 'Sin m² cargados' };
    const subIngreso = opcEsp ? 6585 : 4167;
    const costoIFO = 6551.88;
    let urEdif = 0;
    if (m2Tot > 0) {
      if (m2Tot <= 49) urEdif = 4;
      else if (m2Tot <= 99) urEdif = 8;
      else if (m2Tot <= 199) urEdif = 16;
      else if (m2Tot <= 499) urEdif = 32;
      else if (m2Tot <= 599) urEdif = 50;
      else urEdif = 50 + Math.floor((m2Tot - 500) / 100) * 5;
    }
    const tasaEdif = urEdif * urIMC;
    const esCom = destino.includes('COMERC');
    const tasaSan = vSan * (esCom ? 2 : 1) * urIMC;
    const recargoRegu = m2Regu > 0 && m2Tot > 0 ? (tasaEdif + tasaSan) * (m2Regu / m2Tot) * 0.5 : 0;
    const tasaDem = m2Dem > 0 ? (Math.floor((m2Dem - 0.01) / 100) + 1) * 2 * urIMC : 0;
    const urTolMap = [0, 4, 8, 12];
    const tasaTol = (urTolMap[tolIdx] || 0) * urIMC;
    const total = subIngreso + tasaEdif + tasaSan + recargoRegu + tasaDem + tasaTol + costoIFO;
    return {
      total,
      detalle: `Ingreso: $${Math.round(subIngreso).toLocaleString('es-UY')} + Edif. (${urEdif} UR): $${Math.round(tasaEdif).toLocaleString('es-UY')} + Sanit.: $${Math.round(tasaSan).toLocaleString('es-UY')} + Rec.Regu: $${Math.round(recargoRegu).toLocaleString('es-UY')} + Tol.: $${Math.round(tasaTol).toLocaleString('es-UY')} + IFO: $${Math.round(costoIFO).toLocaleString('es-UY')}`
    };
  }

  if (cfgMun.intendencia === 'MONTEVIDEO') {
    const uiTolMap = [0, 4684, 9369, 14052, 18737];
    const uiTol = uiTolMap[tolIdx] || 0;
    if (m2PC + m2Regu + vExt <= 0 && uiTol <= 0) return { total: 0, detalle: 'Sin m² cargados' };
    const aprobPlanos = 1658 + 2 * 253;
    let tarifaM2 = 382;
    let costoBano = 625;
    if (destino.includes('GALPON')) {
      tarifaM2 = 94;
      costoBano = 417;
    } else if (destino.includes('COMERC')) {
      if (categoria === 'ECONOMICA' || categoria === 'MODESTA') {
        tarifaM2 = 229;
        costoBano = 417;
      } else if (categoria === 'CONFORTABLE') {
        tarifaM2 = 751;
        costoBano = 834;
      } else {
        tarifaM2 = 334;
        costoBano = 625;
      }
    } else {
      if (categoria === 'ECONOMICA' || categoria === 'MODESTA') {
        tarifaM2 = 229;
        costoBano = 417;
      } else if (categoria === 'CONFORTABLE') {
        tarifaM2 = 994;
        costoBano = 834;
      } else {
        tarifaM2 = 382;
        costoBano = 625;
      }
    }
    const pctAnt = Number(cfgMun.antiguedadMvd) || 1;
    const tasaObra = m2PC * tarifaM2;
    const tasaRegu = m2Regu * tarifaM2 * pctAnt;
    const tasaBanosAleros = vSan * costoBano + vExt * 123;
    const tasaTol = uiTol * uiVal;
    const total = aprobPlanos + tasaObra + tasaRegu + tasaBanosAleros + tasaTol;
    return {
      total,
      detalle: `Planos/Inf.: $${Math.round(aprobPlanos).toLocaleString('es-UY')} + Obra/Regu ($${tarifaM2}/m² al ${Math.round(pctAnt * 100)}%): $${Math.round(tasaObra + tasaRegu).toLocaleString('es-UY')} + Baños/Aleros: $${Math.round(tasaBanosAleros).toLocaleString('es-UY')} + Tol. (${uiTol} UI): $${Math.round(tasaTol).toLocaleString('es-UY')}`
    };
  }

  if (cfgMun.intendencia === 'MALDONADO') {
    const m2Tot = m2PC + m2Regu;
    const fictoBaseOtros = 1469;
    const alicuota = 0.015;
    let fictoM2 = 0;
    if (m2Tot > 0) {
      if (destino.includes('GALPON')) {
        fictoM2 = fictoBaseOtros;
      } else if (destino.includes('COMERC')) {
        fictoM2 = m2Tot <= 100 ? 2936 : m2Tot <= 300 ? 4391 : 5896;
      } else if (opcEsp) {
        fictoM2 = m2Tot > 100 ? 7327 : 5896;
      } else {
        if (m2Tot <= 100) fictoM2 = 3716;
        else if (m2Tot <= 150) fictoM2 = 5896;
        else if (m2Tot <= 200) fictoM2 = 7327;
        else if (m2Tot <= 300) fictoM2 = 11782;
        else fictoM2 = 16169;
      }
    }
    const fictoTotal = m2PC * fictoM2 * alicuota + m2Regu * fictoM2 * alicuota * 2;
    const tasaOtros = (m2Dem * fictoBaseOtros + vExt * 0.1 * fictoBaseOtros + vSan * fictoBaseOtros) * alicuota;
    const total = fictoTotal + tasaOtros;
    return {
      total,
      detalle: `Ficto Resol. 11909/2025: $${fictoM2.toLocaleString('es-UY')}/m² | Ficto Obra: $${Math.round(m2Tot * fictoM2).toLocaleString('es-UY')} | Tasa 1,5%: $${Math.round(total).toLocaleString('es-UY')}`
    };
  }

  // COLONIA
  const m2Tot = m2PC + m2Regu + m2Dem;
  if (m2Tot <= 0) return { total: 0, detalle: 'Sin m² cargados' };
  const tasaRevPlanos = m2Tot <= 500 ? 1901 : m2Tot <= 1000 ? 3802 : 15208;
  if (m2PC + m2Regu <= 0) {
    return {
      total: tasaRevPlanos + vExt * 7,
      detalle: `Demolición Art. 121 V: Revisión de Planos ($${tasaRevPlanos.toLocaleString('es-UY')})`
    };
  }
  const avisoObra = 398;
  let tarifaM2 = 53;
  if (destino.includes('GALPON') || destino.includes('DEPOSITO')) tarifaM2 = 14;
  else if (destino.includes('COMERC')) tarifaM2 = 26;
  else if (categoria === 'MODESTA') tarifaM2 = 13;
  else if (categoria === 'ECONOMICA') tarifaM2 = 26;
  else if (categoria === 'CONFORTABLE') tarifaM2 = 80;
  const derObra = m2PC * tarifaM2;
  let totalCol = 0;
  let derRegu = 0;
  if (m2Regu > 0) {
    if (opcEsp) {
      derRegu = m2Regu * tarifaM2 * 0.5;
      totalCol = tasaRevPlanos + avisoObra + derObra + derRegu;
    } else {
      derRegu = m2Regu * tarifaM2 * 1.5;
      totalCol = m2PC === 0 ? (tasaRevPlanos + avisoObra) * 1.5 + derRegu : tasaRevPlanos + avisoObra + derObra + derRegu;
    }
  } else {
    totalCol = tasaRevPlanos + avisoObra + derObra;
  }
  const total = totalCol + vExt * 7;
  return {
    total,
    detalle: `Rev. Planos (Art.120): $${tasaRevPlanos.toLocaleString('es-UY')} + Aviso ($398) + Derechos ($${tarifaM2}/m²): $${Math.round(derObra + derRegu).toLocaleString('es-UY')}`
  };
}

// Habilitación de funcionamiento de locales comerciales en Canelones, según Tasas, Tarifas y Precios
// de enero de 2027. Los costos van en UR y se pasan a pesos con la U.R. vigente; el certificado
// urbanístico tiene además $ 488 + $ 203 que la Intendencia fija en pesos. Bomberos, timbres y permisos de construcción son otros gastos fijos.
// "Habilitación y registro": UR de cada categoría y cuáles admite cada tipo
const CATEGORIAS_HABILITACION = { 1: { nombre: 'I', ur: 8 }, 2: { nombre: 'II', ur: 15 }, 3: { nombre: 'III', ur: 25 }, 4: { nombre: 'IV', ur: 50 } };
const CATEGORIAS_POR_TIPO = { A: [1, 2], B: [3, 4] };

function calcularGastoComercialCanelonesUYU(cfg, cot) {
  // Más de 300 m² es siempre Tipo B (Decreto 11/020, art. 5)
  const esTipoB = cfg.tipo === 'B' || parseNum(cfg.superficie) > 300;
  const ur = Number(cot.ur) || 1951.01;
  const categorias = CATEGORIAS_POR_TIPO[esTipoB ? 'B' : 'A'];
  const categoria = categorias.includes(cfg.categoria) ? cfg.categoria : categorias[0];
  const { nombre, ur: urCategoria } = CATEGORIAS_HABILITACION[categoria];
  const lineas = [
    [`Habilitación de funcionamiento Tipo ${esTipoB ? 'B' : 'A'}, categoría ${nombre}`, urCategoria * ur],
    ['Certificado urbanístico', esTipoB ? 488 + 203 + ur : 0],
    ['Inscripción bromatológica', cfg.inscripcionBromatologica ? ur : 0],
    [`Curso presencial de manipuladores de alimentos (${cfg.personasCurso} pers.)`, Math.max(0, parseNum(cfg.personasCurso)) * ur],
    [`Prueba de manipuladores de alimentos, curso por el portal (${cfg.personasPrueba} pers.)`, Math.max(0, parseNum(cfg.personasPrueba)) * 0.5 * ur]
  ].filter(([, monto]) => monto > 0);
  return {
    total: lineas.reduce((suma, [, monto]) => suma + monto, 0),
    esTipoB,
    categoria,
    categorias,
    lineas
  };
}

// Liquidación oficial DNB según CalcularTasasBomberosDNBOficial
function calcularGastoBomberosUYU(cfgB, cot) {
  const ui = Number(cot.ui) || 6.7291;
  const ur = Number(cot.ur) || 1950;
  const esRes = cfgB.destino === 'RESIDENCIAL';
  const m2Area = Math.max(0, Number(cfgB.superficie) || 0);
  const hIdx = Number(cfgB.tramoAlturaIdx) || 0;
  const exIdx = Number(cfgB.excepcionIdx) || 0;

  let uiBase = 2123.2;
  if (esRes) {
    uiBase = [2123.2, 2654, 3981, 5307.9][hIdx] ?? 5307.9;
  } else if (m2Area <= 750 && hIdx <= 1) {
    uiBase = m2Area <= 100 ? 530.8 : m2Area <= 300 ? 1061.6 : 2123.2;
  } else if (m2Area <= 1500 && hIdx <= 1) {
    uiBase = 2654;
  } else if (m2Area <= 3000 && hIdx <= 2) {
    uiBase = 3981;
  } else if (m2Area <= 5000) {
    uiBase = 5307.9;
  } else {
    uiBase = 7961.9;
  }

  const uiExcep = [0, 265.4, 796.2, 1592.4][exIdx] || 0;
  const uiCopia = cfgB.incluirCopiaPlanos ? 265.4 : 0;
  const tasaUI = uiBase + uiExcep + uiCopia;
  const tasaPesos = tasaUI * ui;
  const capPesos = (Number(cfgB.personasCapacitar) || 0) * ur;
  return {
    total: tasaPesos + capPesos,
    detalle: `Tasa DNB: ${tasaUI.toLocaleString('es-UY', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} U.I. ($${Math.round(tasaPesos).toLocaleString('es-UY')}) + Capacitaciones (${cfgB.personasCapacitar} pers.): $${Math.round(capPesos).toLocaleString('es-UY')}`
  };
}

// Aplica las correcciones hechas sobre el valor vigente; las hechas sobre un valor anterior ya no valen
function aplicarCorrecciones(valores, correcciones) {
  const vigentes = Object.entries(correcciones).filter(([k, c]) => c?.oficial === valores[k]);
  return { ...valores, ...Object.fromEntries(vigentes.map(([k, c]) => [k, c.valor])) };
}

function convertirDesdeUYU(montoUYU, moneda, cot) {
  const val = Number(montoUYU) || 0;
  if (moneda === 'USD') return val / (Number(cot.usdBrou) || 42.7);
  if (moneda === 'UI') return val / (Number(cot.ui) || 6.7291);
  return val;
}

function formatMoneda(montoUYU, moneda, cot, decimales = 2) {
  const conv = convertirDesdeUYU(montoUYU, moneda, cot);
  const sym = moneda === 'USD' ? 'USD' : moneda === 'UI' ? 'U.I.' : '$ UYU';
  return `${sym} ${conv.toLocaleString('es-UY', {
    minimumFractionDigits: decimales,
    maximumFractionDigits: decimales
  })}`;
}

function comprimirLogo(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const ratio = Math.min(320 / img.width, 130 / img.height, 1);
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(img.width * ratio);
        canvas.height = Math.round(img.height * ratio);
        canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
        resolve(canvas.toDataURL('image/png', 0.9));
      };
      img.onerror = reject;
      img.src = reader.result;
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

// ============================================================================
// COMPONENTE PRINCIPAL APP
// ============================================================================
const CLASE_TITULO_NOTAS =
  'font-extrabold text-slate-800 border-b border-slate-300 pt-2 pb-0.5 uppercase text-[10.5px] break-after-avoid';

const ESTUDIO_VACIO = { arquitectoFirma: '', cuentaBanco: '', whatsapp: '', logoUrl: '' };

export default function App() {
  const [authReady, setAuthReady] = useState(false);
  const [currentAccount, setCurrentAccount] = useState(null);
  const [isAdminSession, setIsAdminSession] = useState(false);
  const [vistaAdminOpen, setVistaAdminOpen] = useState(false);

  const [rubrosCatalogo, setRubrosCatalogo] = useState(INITIAL_RUBROS);
  const { oficiales: cotizPublicadas, faltan: cotizFaltan } = useCotizacionesOficiales();
  const [cotizAdmin, setCotizAdmin] = useState({});
  const [cotizPropias, setCotizPropias] = useState({});
  const [cuentasLocales, setCuentasLocales] = useState([]);
  const [subiendoLocales, setSubiendoLocales] = useState(false);

  // Ajustes locales del profesional (rubros editados/nuevos sin autorizar aún por Admin)
  const [overridesRubrosUsuario, setOverridesRubrosUsuario] = useState({});
  const [rubrosPrivadosUsuario, setRubrosPrivadosUsuario] = useState([]);
  const [propuestasMatriz, setPropuestasMatriz] = useState([]);
  const [avisoRecomendadoFila, setAvisoRecomendadoFila] = useState('');

  // Propuestas guardadas del profesional
  const [propuestasCloud, setPropuestasCloud] = useState([]);
  const [activePropId, setActivePropId] = useState(null);
  const [syncState, setSyncState] = useState('sincronizado');

  // Estado del presupuesto activo
  const [numeroPresupuesto, setNumeroPresupuesto] = useState(() =>
    String(Math.floor(26120000 + Math.random() * 9000))
  );
  const [fechaPresupuesto, setFechaPresupuesto] = useState(HOY_ISO);
  const [cliente, setCliente] = useState({
    nombre: '',
    ubicacion: '',
    padron: ''
  });
  const [estudio, setEstudio] = useState(ESTUDIO_VACIO);
  const [pestana, setPestana] = useState('presupuesto');
  const [monedaPdf, setMonedaPdf] = useState('UYU');
  const [ivaPct, setIvaPct] = useState(22);

  // Selector de rubros
  const [busquedaRubro, setBusquedaRubro] = useState('');
  const [rubroElegidoId, setRubroElegidoId] = useState('');
  const [mostrarDropdownRubros, setMostrarDropdownRubros] = useState(false);
  const [indiceRubroActivo, setIndiceRubroActivo] = useState(0);
  const [supInput, setSupInput] = useState('');
  const [descExtraInput, setDescExtraInput] = useState('');

  // Items cargados en el presupuesto
  const [itemsCotizados, setItemsCotizados] = useState([]);
  const [etapasActivas, setEtapasActivas] = useState({
    e1: true,
    e2: true,
    e3: true,
    e4: true
  });

  // 7 Gastos fijos configurables + textos Sección 4
  const [gastos, setGastos] = useState(INITIAL_GASTOS_CONFIG);
  // Segmentos de la hoja que el arquitecto cambió en este presupuesto; los demás son automáticos
  const [segmentos, setSegmentos] = useState({});
  const [textoSeccion4Personalizado, setTextoSeccion4Personalizado] = useState('');

  // Modales
  const [modalGastoActivo, setModalGastoActivo] = useState(null);
  const [parteMunicipal, setParteMunicipal] = useState('municipal');
  const [modalNuevoRubroOpen, setModalNuevoRubroOpen] = useState(false);
  const [modalEditarRubroMatriz, setModalEditarRubroMatriz] = useState(null);
  const [modalMisPropuestasOpen, setModalMisPropuestasOpen] = useState(false);
  const [modalEditarItem, setModalEditarItem] = useState(null);
  const [filtroMatrizAdmin, setFiltroMatrizAdmin] = useState('');
  const [nuevoRubroForm, setNuevoRubroForm] = useState({
    nombre: '',
    rubroBaseId: '',
    minUI: 2000,
    unitUI: 10,
    costoObraUsdM2: 1000,
    pctHonObra: 8,
    pAnte: 15,
    pPerm: 25,
    pEjec: 25,
    pDir: 35,
    categoria: 'TRAMITE',
    detalle: ''
  });

  const [toast, setToast] = useState(null);
  const logoInputRef = useRef(null);
  const excelInputRef = useRef(null);
  const itemDropdownRefs = useRef([]);
  const saveTimerRef = useRef(null);
  const guardadoPendienteRef = useRef(null);
  const hidratandoRef = useRef(false);

  const activePropIdRef = useRef(null);

  // Una corrección a mano vale mientras no cambie el valor sobre el que se hizo:
  // primero lo publicado por el INE, después lo del administrador, después lo del arquitecto.
  const cotizOficiales = useMemo(
    () => aplicarCorrecciones(Object.fromEntries(Object.entries(cotizPublicadas).map(([k, c]) => [k, c.valor])), cotizAdmin),
    [cotizPublicadas, cotizAdmin]
  );
  const cotizaciones = useMemo(
    () => aplicarCorrecciones(cotizOficiales, cotizPropias),
    [cotizOficiales, cotizPropias]
  );
  const fechaCotiz = (k) => (cotizaciones[k] === cotizPublicadas[k].valor ? cotizPublicadas[k].fecha : null);
  const fechaUI = fechaCotiz('ui');
  const etiquetaCotiz = (k) => (fechaCotiz(k) ? fmtFecha(fechaCotiz(k)).slice(0, 5) : 'a mano');
  const tituloCotiz = (k) => {
    const { valor, fecha, fuente } = cotizPublicadas[k];
    const publicado = `${fuente}: $ ${fmtNum(valor, k === 'ui' ? 4 : 2)} al ${fmtFecha(fecha)}`;
    if (cotizFaltan.includes(k)) return `No se pudo consultar hoy. Último valor del ${publicado}`;
    return fechaCotiz(k) ? publicado : `Corregido a mano hasta que cambie el valor oficial. ${publicado}`;
  };

  const mostrarToast = (msg, tipo = 'ok') => {
    setToast({ msg, tipo });
    setTimeout(() => setToast(null), 3400);
  };

  useEffect(() => {
    document.title = 'Presupuestador de Honorarios de Arquitectura';
  }, []);

  useEffect(() => {
    recuperarSesion()
      .then((cuenta) => cuenta && abrirSesion(cuenta))
      .finally(() => setAuthReady(true));
  }, []);

  // Cada cuenta arranca vacía: nada queda de quien usó antes este navegador
  const abrirSesion = (cuenta) => {
    setEstudio(ESTUDIO_VACIO);
    setOverridesRubrosUsuario({});
    setRubrosPrivadosUsuario([]);
    setCotizPropias({});
    setPropuestasMatriz([]);
    setPropuestasCloud([]);
    setItemsCotizados([]);
    activePropIdRef.current = null;
    setActivePropId(null);
    setSyncState('sincronizado');
    setPestana('presupuesto');
    setCuentasLocales(cuenta.isAdmin ? [] : cuentasDelNavegador());
    setIsAdminSession(cuenta.isAdmin);
    setVistaAdminOpen(cuenta.isAdmin);
    setCurrentAccount(cuenta);
  };

  const obtenerNombreArchivoPdf = (incrementarVersion = false) => {
    const numLimpio = String(numeroPresupuesto || '00000')
      .trim()
      .replace(/[^a-zA-Z0-9-]/g, '');
    const titularRaw = String(cliente.nombre || 'SIN_TITULAR').trim();
    const titularLimpio = titularRaw
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[^A-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '') || 'SIN_TITULAR';

    const claveTitular = normalizarTexto(titularRaw || 'sin_titular');
    let mapaVersiones = {};
    try {
      mapaVersiones = JSON.parse(localStorage.getItem('hon_pdf_versions_v1') || '{}') || {};
    } catch {
      mapaVersiones = {};
    }

    const versionActual = Number(mapaVersiones[claveTitular]) || 0;
    const versionUsar = incrementarVersion ? versionActual + 1 : Math.max(1, versionActual + 1);

    if (incrementarVersion) {
      mapaVersiones[claveTitular] = versionUsar;
      try {
        localStorage.setItem('hon_pdf_versions_v1', JSON.stringify(mapaVersiones));
      } catch {}
    }

    const vStr = `V${String(versionUsar).padStart(2, '0')}`;
    return `Presu N° ${numLimpio}_${titularLimpio}_${vStr}`;
  };

  const ejecutarImpresionPdf = () => {
    const nombreArchivo = obtenerNombreArchivoPdf(true);
    const tituloPrevio = document.title;
    document.title = nombreArchivo;
    setTimeout(() => {
      window.print();
      setTimeout(() => {
        document.title = tituloPrevio || 'Presupuestador de Honorarios de Arquitectura';
      }, 1500);
    }, 120);
  };

  // ============================================================================
  // FIREBASE AUTH & SINCRONIZACIÓN
  // ============================================================================
  const uid = currentAccount?.id || null;
  const errorDeLectura = () => setSyncState('error');

  useEffect(() => {
    if (!uid) return;
    if (isAdminSession) guardarMatrizInicial(INITIAL_RUBROS).catch(errorDeLectura);
    const cierres = [
      onSnapshot(
        refMatriz(),
        (snap) => {
          const data = snap.data();
          setRubrosCatalogo(
            data?.rubros?.length
              ? // Una matriz guardada antes de que existiera el detalle toma el inicial
                data.rubros.map((r) => ({ ...r, detalle: r.detalle ?? DETALLE_INICIAL.get(r.id) ?? '' }))
              : INITIAL_RUBROS
          );
          setCotizAdmin(data?.correccionesCotizacion || {});
        },
        errorDeLectura
      ),
      onSnapshot(
        isAdminSession ? refPropuestas() : query(refPropuestas(), where('uid', '==', uid)),
        (snap) => {
          const list = snap.docs.map((d) => ({ ...d.data(), id: d.id }));
          list.sort((a, b) => String(b.createdAt || '').localeCompare(String(a.createdAt || '')));
          setPropuestasMatriz(list);
        },
        errorDeLectura
      )
    ];
    if (!isAdminSession) {
      cierres.push(
        onSnapshot(
          refCuenta(uid),
          (snap) => {
            const data = snap.data() || {};
            setEstudio({ ...ESTUDIO_VACIO, ...data.estudioProfile });
            setOverridesRubrosUsuario(data.overridesRubros || {});
            setRubrosPrivadosUsuario(data.rubrosPrivados || []);
            setCotizPropias(data.cotizaciones || {});
          },
          errorDeLectura
        )
      );
    }
    return () => cierres.forEach((cerrar) => cerrar());
  }, [uid, isAdminSession]);

  // Reemplaza en la cuenta solo los campos indicados
  const guardarEnCuenta = async (campos) => {
    const datos = { ...campos, updatedAt: new Date().toISOString() };
    try {
      await setDoc(refCuenta(uid), datos, { mergeFields: Object.keys(datos) });
      return true;
    } catch {
      setSyncState('error');
      return false;
    }
  };

  // Los valores propios del arquitecto viven en su cuenta; la matriz oficial no se toca
  const guardarAjustesUsuario = (overrides, privados) => {
    setOverridesRubrosUsuario(overrides);
    setRubrosPrivadosUsuario(privados);
    return guardarEnCuenta({ overridesRubros: overrides, rubrosPrivados: privados });
  };

  const rubrosEfectivos = useMemo(() => {
    const listaOficial = rubrosCatalogo.map((r) => {
      const ov = overridesRubrosUsuario[r.id];
      // Si la matriz ya tiene estos valores (el administrador los aceptó), deja de ser un ajuste
      if (!ov || Object.keys(ov).every((k) => ov[k] === r[k])) {
        return { ...r, esAjustadoLocal: false, oficialRef: r };
      }
      return {
        ...r,
        ...ov,
        esAjustadoLocal: true,
        oficialRef: r
      };
    });
    const idsOficiales = new Set(rubrosCatalogo.map((r) => normalizarTexto(r.nombre)));
    const privadosPendientes = rubrosPrivadosUsuario
      .filter((p) => !idsOficiales.has(normalizarTexto(p.nombre)))
      .map((p) => ({ ...p, esAjustadoLocal: true, esNuevoPendiente: true, oficialRef: null }));
    return [...listaOficial, ...privadosPendientes];
  }, [rubrosCatalogo, overridesRubrosUsuario, rubrosPrivadosUsuario]);

  // Lo último que se escribió se guarda antes de salir o de abrir otro presupuesto
  const guardarPendiente = () => {
    clearTimeout(saveTimerRef.current);
    return guardadoPendienteRef.current?.();
  };

  const cargarPropuestaEnMemoria = (prop) => {
    if (!prop) return;
    guardarPendiente();
    hidratandoRef.current = true;
    activePropIdRef.current = prop.id;
    setActivePropId(prop.id);
    setNumeroPresupuesto(prop.numeroPresupuesto || '26120001');
    setFechaPresupuesto(prop.fechaPresupuesto || HOY_ISO);
    setCliente(prop.cliente || { nombre: '', ubicacion: '', padron: '' });
    setMonedaPdf(prop.monedaPdf || 'UYU');
    setIvaPct(prop.ivaPct ?? 22);
    setItemsCotizados(Array.isArray(prop.itemsCotizados) ? prop.itemsCotizados : []);
    setEtapasActivas(prop.etapasActivas || { e1: true, e2: true, e3: true, e4: true });
    setGastos({
      ...INITIAL_GASTOS_CONFIG,
      ...prop.gastos,
      comercialCanelones: { ...INITIAL_GASTOS_CONFIG.comercialCanelones, ...prop.gastos?.comercialCanelones }
    });
    const descAnterior = prop.descProyecto?.trim();
    setSegmentos(
      prop.segmentos ??
        // Presupuestos de antes: la descripción del proyecto era un campo aparte
        (descAnterior && descAnterior !== INITIAL_DESCRIPCION_PROYECTO ? { proyecto: descAnterior } : {})
    );
    setTextoSeccion4Personalizado(prop.textoSeccion4Personalizado ?? '');
    setTimeout(() => {
      hidratandoRef.current = false;
    }, 80);
  };

  useEffect(() => {
    if (!uid || isAdminSession) return;

    const crearBaseInicial = () => ({
      numeroPresupuesto: String(Math.floor(26120000 + Math.random() * 9000)),
      fechaPresupuesto: HOY_ISO,
      cliente: { nombre: '', ubicacion: '', padron: '' },
      monedaPdf: 'UYU',
      ivaPct: 22,
      itemsCotizados: [],
      etapasActivas: { e1: true, e2: true, e3: true, e4: true },
      gastos: INITIAL_GASTOS_CONFIG,
      segmentos: {},
      textoSeccion4Personalizado: '',
      updatedAt: new Date().toISOString()
    });

    const colRef = refPresupuestos(uid);
    return onSnapshot(
      colRef,
      (snap) => {
        const docs = snap.docs.map((d) => ({ ...d.data(), id: d.id }));
        docs.sort((a, b) => String(b.updatedAt || '').localeCompare(String(a.updatedAt || '')));
        if (docs.length === 0) {
          // Sin conexión la lista puede llegar vacía aunque la cuenta tenga presupuestos
          if (!snap.metadata.fromCache) {
            setDoc(doc(colRef, 'prop_' + Date.now()), crearBaseInicial()).catch(errorDeLectura);
          }
          return;
        }
        setPropuestasCloud(docs);
        if (!docs.some((d) => d.id === activePropIdRef.current)) {
          cargarPropuestaEnMemoria(docs[0]);
        }
      },
      errorDeLectura
    );
  }, [uid, isAdminSession]);

  useEffect(() => {
    if (!uid || isAdminSession || !activePropId || hidratandoRef.current) return;
    setSyncState('guardando');
    if (saveTimerRef.current) clearTimeout(saveTimerRef.current);

    const guardar = async () => {
      guardadoPendienteRef.current = null;
      const payload = {
        numeroPresupuesto,
        fechaPresupuesto,
        cliente,
        monedaPdf,
        ivaPct,
        itemsCotizados,
        etapasActivas,
        gastos,
        segmentos,
        textoSeccion4Personalizado,
        updatedAt: new Date().toISOString()
      };

      try {
        // mergeFields reemplaza cada campo entero: así también se borra un segmento que volvió al recomendado
        await setDoc(doc(refPresupuestos(uid), activePropId), payload, { mergeFields: Object.keys(payload) });
        // Si mientras tanto se siguió escribiendo, falta guardar lo nuevo
        if (!guardadoPendienteRef.current) setSyncState('sincronizado');
      } catch {
        setSyncState('error');
      }
    };
    guardadoPendienteRef.current = guardar;
    saveTimerRef.current = setTimeout(guardar, 450);

    return () => clearTimeout(saveTimerRef.current);
  }, [
    numeroPresupuesto,
    fechaPresupuesto,
    cliente,
    monedaPdf,
    ivaPct,
    itemsCotizados,
    etapasActivas,
    gastos,
    segmentos,
    textoSeccion4Personalizado
  ]);

  // Solo lo usa el administrador: las reglas de la base rechazan a cualquier otro
  const guardarMatriz = async (rubros) => {
    try {
      await setDoc(refMatriz(), { rubros, updatedAt: new Date().toISOString() }, { merge: true });
      return true;
    } catch {
      mostrarToast('No se pudo guardar la matriz en la nube', 'warn');
      return false;
    }
  };

  // Con el campo vacío vuelve a valer la cotización oficial
  const guardarCotizacion = async (clave, texto) => {
    const base = isAdminSession ? cotizPublicadas[clave].valor : cotizOficiales[clave];
    const correccion = { valor: parseNum(texto) || base, oficial: base };
    if (!isAdminSession) {
      await guardarEnCuenta({ cotizaciones: { ...cotizPropias, [clave]: correccion } });
      return;
    }
    try {
      await setDoc(
        refMatriz(),
        { correccionesCotizacion: { ...cotizAdmin, [clave]: correccion }, updatedAt: new Date().toISOString() },
        { merge: true }
      );
    } catch {
      mostrarToast('No se pudo guardar la cotización en la nube', 'warn');
    }
  };

  const registrarPropuestaMatriz = async (prop) => {
    try {
      await setDoc(doc(refPropuestas(), prop.id), { ...prop, uid });
      return true;
    } catch {
      return false;
    }
  };

  const cambiarEstadoPropuesta = async (prop, status) => {
    try {
      await setDoc(
        doc(refPropuestas(), prop.id),
        { status, reviewedAt: new Date().toISOString() },
        { merge: true }
      );
      return true;
    } catch {
      mostrarToast('No se pudo guardar en la nube', 'warn');
      return false;
    }
  };

  // Si el arquitecto vuelve a cambiar un rubro, se actualiza su pedido pendiente en vez de sumar otro
  const buscarPendienteMio = (rubroId) =>
    propuestasMatriz.find(
      (p) =>
        p.status === 'PENDIENTE' &&
        p.uid === uid &&
        (p.rubroId === rubroId || p.rubroPropuesto?.id === rubroId)
    );

  const aprobarPropuestaMatrizAdmin = async (prop) => {
    let nextRubros = [...rubrosCatalogo];
    if (prop.tipo === 'NUEVO') {
      const limpio = { ...prop.rubroPropuesto, esAjustadoLocal: false, esNuevoPendiente: false };
      if (!nextRubros.some((r) => normalizarTexto(r.nombre) === normalizarTexto(limpio.nombre))) {
        nextRubros.push(limpio);
      }
    } else if (prop.tipo === 'AJUSTE') {
      nextRubros = nextRubros.map((r) =>
        r.id === prop.rubroId ? { ...r, ...prop.valoresNuevos } : r
      );
    }
    const ahora = new Date().toISOString();
    try {
      const lote = writeBatch(db);
      lote.set(refMatriz(), { rubros: nextRubros, updatedAt: ahora }, { merge: true });
      lote.set(doc(refPropuestas(), prop.id), { status: 'APROBADO', reviewedAt: ahora }, { merge: true });
      await lote.commit();
    } catch {
      mostrarToast('No se pudo guardar en la nube', 'warn');
      return;
    }
    mostrarToast(`Oficializado en la Matriz Global: ${prop.nombreRubro}`);
  };

  const mantenerPrivadoPropuestaAdmin = async (prop) => {
    if (await cambiarEstadoPropuesta(prop, 'MANTENIDO_PRIVADO')) mostrarToast('Se mantiene solo para ese arquitecto');
  };

  // ============================================================================
  // CÁLCULO DE HONORARIOS POR RUBRO + TOTALES + GASTOS FIJOS
  // ============================================================================
  const calcularMontoItemUYU = (rubro, supRaw, descExtraRaw, etapasSel = etapasActivas) => {
    if (!rubro) {
      return {
        montoUYU: 0,
        montoFull4EtapasUYU: 0,
        costoObraUSD: 0,
        criterioTexto: 'Honorario mínimo',
        descM2: 0,
        unitarioUYU: 0,
        etapas: { e1: 0, e2: 0, e3: 0, e4: 0, p1: 0, p2: 0, p3: 0, p4: 0, pctTotalObra: 0 }
      };
    }

    const sup = Math.max(0, parseNum(supRaw));
    const descExtra = limitarPct(descExtraRaw);
    const uiVal = Number(cotizaciones.ui) || 6.7291;
    const usdVal = Number(cotizaciones.usdBrou) || 42.7;
    const descM2 = calcularDescuentoAutomaticoM2(sup);
    const minUYU = (Number(rubro.minUI) || 0) * uiVal;

    const esObra =
      Boolean(rubro.divide4Etapas) ||
      rubro.categoria === 'OBRA' ||
      rubro.categoria === 'REFORMA';

    const unitUIEfectivo = esObra
      ? ((Number(rubro.costoObraUsdM2) || 0) * ((Number(rubro.pctHonObra) || 0) / 100) * usdVal) / uiVal
      : Number(rubro.unitUI) > 0
      ? Number(rubro.unitUI)
      : (Number(rubro.minUI) || 0) / 200;

    const montoPorM2UYU = sup * unitUIEfectivo * (1 - descM2 / 100) * uiVal;
    const usaPorM2 = montoPorM2UYU > minUYU;
    const base100UYU = Math.max(montoPorM2UYU, minUYU);

    if (esObra) {
      const etapasRubro = etapasDeRubro(rubro);
      const p1Rel = etapasRubro.pAnte / 100;
      const p2Rel = etapasRubro.pPerm / 100;
      const p3Rel = etapasRubro.pEjec / 100;
      const p4Rel = etapasRubro.pDir / 100;
      const facEt =
        (etapasSel.e1 ? p1Rel : 0) +
        (etapasSel.e2 ? p2Rel : 0) +
        (etapasSel.e3 ? p3Rel : 0) +
        (etapasSel.e4 ? p4Rel : 0);

      const base100ConDtoExtra = base100UYU * (1 - descExtra / 100);
      const e1 = etapasSel.e1 ? base100ConDtoExtra * p1Rel : 0;
      const e2 = etapasSel.e2 ? base100ConDtoExtra * p2Rel : 0;
      const e3 = etapasSel.e3 ? base100ConDtoExtra * p3Rel : 0;
      const e4 = etapasSel.e4 ? base100ConDtoExtra * p4Rel : 0;
      const totalUYU = base100UYU * facEt * (1 - descExtra / 100);
      const costoObraUSD = sup * (Number(rubro.costoObraUsdM2) || 0);
      const pctBase = Number(rubro.pctHonObra) || 8.0;

      return {
        montoUYU: totalUYU,
        montoFull4EtapasUYU: base100ConDtoExtra,
        costoObraUSD,
        criterioTexto: usaPorM2 ? 'Por m²' : 'Honorario mínimo',
        descM2: usaPorM2 ? descM2 : 0,
        unitarioUYU: unitUIEfectivo * (1 - descM2 / 100) * facEt * uiVal,
        etapas: {
          e1,
          e2,
          e3,
          e4,
          p1: p1Rel * pctBase,
          p2: p2Rel * pctBase,
          p3: p3Rel * pctBase,
          p4: p4Rel * pctBase,
          pctTotalObra: facEt * pctBase
        }
      };
    }

    const montoFinalUYU = base100UYU * (1 - descExtra / 100);
    return {
      montoUYU: montoFinalUYU,
      montoFull4EtapasUYU: montoFinalUYU,
      costoObraUSD: 0,
      criterioTexto: usaPorM2 ? 'Por m²' : 'Honorario mínimo',
      descM2: usaPorM2 ? descM2 : 0,
      unitarioUYU: unitUIEfectivo * (1 - descM2 / 100) * uiVal,
      etapas: { e1: 0, e2: 0, e3: 0, e4: 0, p1: 0, p2: 0, p3: 0, p4: 0, pctTotalObra: 0 }
    };
  };

  const rubrosFiltradosBuscador = useMemo(() => {
    const q = normalizarTexto(busquedaRubro);
    if (!q) return rubrosEfectivos;
    const palabras = q.split(/\s+/).filter(Boolean);
    return rubrosEfectivos.filter((r) => {
      const texto = normalizarTexto(`${r.nombre} ${r.categoria}`);
      return palabras.every((p) => texto.includes(p));
    });
  }, [rubrosEfectivos, busquedaRubro]);

  useEffect(() => {
    setIndiceRubroActivo(0);
  }, [busquedaRubro, rubrosFiltradosBuscador.length]);

  useEffect(() => {
    if (mostrarDropdownRubros && itemDropdownRefs.current[indiceRubroActivo]) {
      itemDropdownRefs.current[indiceRubroActivo].scrollIntoView({ block: 'nearest' });
    }
  }, [indiceRubroActivo, mostrarDropdownRubros]);

  const rubroElegidoObj = useMemo(
    () => rubrosEfectivos.find((r) => r.id === rubroElegidoId) || null,
    [rubrosEfectivos, rubroElegidoId]
  );

  const previewMontoTrabajoUYU = useMemo(() => {
    if (!rubroElegidoObj) return 0;
    return calcularMontoItemUYU(rubroElegidoObj, supInput, descExtraInput).montoUYU;
  }, [rubroElegidoObj, supInput, descExtraInput, cotizaciones, etapasActivas]);

  const previewRecomendadoOficialUYU = useMemo(() => {
    if (!rubroElegidoObj?.esAjustadoLocal || !rubroElegidoObj?.oficialRef) return null;
    return calcularMontoItemUYU(rubroElegidoObj.oficialRef, supInput, descExtraInput).montoUYU;
  }, [rubroElegidoObj, supInput, descExtraInput, cotizaciones, etapasActivas]);

  const itemsCalculados = useMemo(() => {
    const catMap = new Map(rubrosEfectivos.map((r) => [r.id, r]));
    return itemsCotizados.map((it) => {
      const rub = catMap.get(it.rubroId) || it.rubroSnapshot;
      const calc = calcularMontoItemUYU(rub, it.sup, it.descExtra, etapasActivas);
      const calcOficial =
        rub?.esAjustadoLocal && rub?.oficialRef
          ? calcularMontoItemUYU(rub.oficialRef, it.sup, it.descExtra, etapasActivas)
          : null;
      return { ...it, rubro: rub, calc, calcOficial, detalleFinal: it.detalle ?? rub?.detalle ?? '' };
    });
  }, [itemsCotizados, rubrosEfectivos, cotizaciones, etapasActivas]);

  const itemsObraReforma = useMemo(
    () =>
      itemsCalculados.filter(
        (x) =>
          x.rubro?.divide4Etapas ||
          x.rubro?.categoria === 'OBRA' ||
          x.rubro?.categoria === 'REFORMA'
      ),
    [itemsCalculados]
  );

  // Parte de cada etapa en el honorario: un solo valor si todos los rubros de obra reparten igual
  const repartoEtapas = useMemo(
    () =>
      Object.fromEntries(
        ETAPAS.map(({ k }) => {
          const porRubro = new Map(itemsObraReforma.map((it) => [it.rubro.nombre, etapasDeRubro(it.rubro)[k]]));
          const valores = new Set(porRubro.values());
          return [
            k,
            {
              corresponde: [...valores].some((v) => v > 0),
              comun: valores.size === 1 ? fmtPctCorto([...valores][0]) : '',
              porRubro: [...porRubro].filter(([, v]) => v > 0).map(([nombre, v]) => `${nombre}: ${fmtPctCorto(v)}`).join(' · ')
            }
          ];
        })
      ),
    [itemsObraReforma]
  );

  const totalesHonorarios = useMemo(() => {
    const subtotalUYU = itemsCalculados.reduce((acc, it) => acc + it.calc.montoUYU, 0);
    const ivaUYU = subtotalUYU * ((Number(ivaPct) || 0) / 100);
    const totalConIvaUYU = subtotalUYU + ivaUYU;
    const montoEstimadoObraUSD = itemsObraReforma.reduce((acc, it) => acc + it.calc.costoObraUSD, 0);
    const montoEstimadoObraUYU = montoEstimadoObraUSD * (Number(cotizaciones.usdBrou) || 42.7);
    const supObraTotal = itemsObraReforma.reduce((acc, it) => acc + parseNum(it.sup), 0);
    const e1Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e1, 0);
    const e2Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e2, 0);
    const e3Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e3, 0);
    const e4Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e4, 0);

    return {
      subtotalUYU,
      ivaUYU,
      totalConIvaUYU,
      montoEstimadoObraUSD,
      montoEstimadoObraUYU,
      supObraTotal,
      e1Total,
      e2Total,
      e3Total,
      e4Total
    };
  }, [itemsCalculados, itemsObraReforma, ivaPct, cotizaciones.usdBrou]);

  const montosGastosUYU = useMemo(() => {
    const mun = calcularGastoMunicipalUYU(gastos.municipal, cotizaciones);
    const dnb = calcularGastoBomberosUYU(gastos.bomberos, cotizaciones);
    const comercialCanelones = calcularGastoComercialCanelonesUYU(gastos.comercialCanelones, cotizaciones);
    const bps =
      (Number(gastos.bps.mesesGestoria) || 0) * (Number(gastos.bps.costoMesGestoria) || 8500) +
      (Number(gastos.bps.jornalesEstimados) || 0) * (Number(gastos.bps.valorJornal) || 0);
    const planos =
      (Number(gastos.planos.laminas) || 0) * (Number(gastos.planos.precioLamina) || 0) +
      (Number(gastos.planos.calcoEscaneo) || 0);
    const timbres =
      (Number(gastos.timbres.cantidad) || 0) * (Number(gastos.timbres.valorUnitario) || 0) +
      (Number(gastos.timbres.extra) || 0);
    const viaticos =
      (Number(gastos.viaticos.visitas) || 0) *
      ((Number(gastos.viaticos.kmPorViaje) || 0) * (Number(gastos.viaticos.precioKm) || 5) +
        (Number(gastos.viaticos.peajesPorViaje) || 0));
    const asesores =
      (Number(gastos.asesores.hidraulico) || 0) +
      (Number(gastos.asesores.transito) || 0) +
      (Number(gastos.asesores.estructura) || 0);

    const totalActivos =
      (gastos.municipal.activo ? mun.total : 0) +
      (gastos.bomberos.activo ? dnb.total : 0) +
      (gastos.bps.activo ? bps : 0) +
      (gastos.planos.activo ? planos : 0) +
      (gastos.timbres.activo ? timbres : 0) +
      (gastos.viaticos.activo ? viaticos : 0) +
      (gastos.asesores.activo ? asesores : 0) +
      (gastos.comercialCanelones.activo ? comercialCanelones.total : 0);

    return {
      municipal: mun.total,
      municipalDetalle: mun.detalle,
      bomberos: dnb.total,
      bomberosDetalle: dnb.detalle,
      bps,
      planos,
      timbres,
      viaticos,
      asesores,
      comercialCanelones,
      totalActivos
    };
  }, [gastos, cotizaciones]);

  const totalGeneralConGastosUYU = totalesHonorarios.totalConIvaUYU + montosGastosUYU.totalActivos;

  const detalleAsesoresPdf = useMemo(() => {
    const lista = [];
    if (parseNum(gastos.asesores.hidraulico) > 0) {
      lista.push(
        `Ing. Hidráulico (${formatMoneda(gastos.asesores.hidraulico, monedaPdf, cotizaciones, 0)})`
      );
    }
    if (parseNum(gastos.asesores.transito) > 0) {
      lista.push(
        `Estudio de Tránsito (${formatMoneda(gastos.asesores.transito, monedaPdf, cotizaciones, 0)})`
      );
    }
    if (parseNum(gastos.asesores.estructura) > 0) {
      lista.push(
        `Cálculo de Estructura (${formatMoneda(gastos.asesores.estructura, monedaPdf, cotizaciones, 0)})`
      );
    }
    return lista;
  }, [gastos.asesores, monedaPdf, cotizaciones]);

  const categoriasActivasTexto = useMemo(() => {
    const cats = Array.from(new Set(itemsCalculados.map((x) => x.rubro?.categoria).filter(Boolean)));
    return cats.length ? cats.join(' + ') : 'TRAMITE';
  }, [itemsCalculados]);

  // Textos automáticos de la última sección: cada línea tiene un id fijo y se edita por separado
  const bloquesNotas = useMemo(() => {
    const clasificarRubro = (it) => {
      const cat = normalizarTexto(it?.rubro?.categoria);
      const nom = normalizarTexto(it?.rubro?.nombre);
      const esObra =
        Boolean(it?.rubro?.divide4Etapas) || cat.includes('obra') || cat.includes('reforma');
      const esDNB =
        cat.includes('bombero') ||
        cat.includes('dnb') ||
        nom.includes('bombero') ||
        nom.includes('dnb') ||
        nom.includes('incombustibilidad');
      const esRegu = !esObra && !esDNB && (cat.includes('regulariz') || nom.includes('regulariz'));
      const esHF =
        !esObra &&
        !esDNB &&
        (cat.includes('funcionamiento') ||
          cat.includes('comercial') ||
          nom.includes('habilitacion comercial') ||
          nom.includes('habilitacion funcionamiento') ||
          nom.includes('inac') ||
          nom.includes('msp'));
      const esBPS = !esObra && !esDNB && (cat.includes('bps') || nom.includes('bps'));
      const esTram = !esObra && !esDNB && !esRegu && !esHF && !esBPS;
      return { esObra, esDNB, esRegu, esHF, esBPS, esTram };
    };

    const flags = itemsCalculados.map(clasificarRubro);
    const tieneObra = flags.some((f) => f.esObra);
    const tieneDNB = flags.some((f) => f.esDNB);
    const tieneRegu = flags.some((f) => f.esRegu);
    const tieneHF = flags.some((f) => f.esHF);
    const tieneBPS = flags.some((f) => f.esBPS);
    const tieneTram = flags.some((f) => f.esTram);

    const costoTot = totalesHonorarios.montoEstimadoObraUSD;
    const pctRel = (k, def) => {
      if (costoTot <= 0) return def;
      const sum = itemsObraReforma.reduce(
        (acc, it) =>
          acc +
          it.calc.costoObraUSD *
            ((Number(it.rubro?.pctHonObra) || 8) / 100) *
            (etapasDeRubro(it.rubro)[k] / 100),
        0
      );
      return (sum / costoTot) * 100;
    };
    const p1 = pctRel('pAnte', 1.2);
    const p2 = pctRel('pPerm', 2.0);
    const p3 = pctRel('pEjec', 2.0);
    const p4 = pctRel('pDir', 2.8);
    const pTot =
      (etapasActivas.e1 ? p1 : 0) +
      (etapasActivas.e2 ? p2 : 0) +
      (etapasActivas.e3 ? p3 : 0) +
      (etapasActivas.e4 ? p4 : 0);

    const datosContactoCobro = [
      estudio.cuentaBanco?.trim() ? `Cuenta: ${estudio.cuentaBanco.trim()}` : '',
      estudio.whatsapp?.trim() ? `WhatsApp: ${estudio.whatsapp.trim()}` : ''
    ]
      .filter(Boolean)
      .map((dato) => ` | ${dato}`)
      .join('');

    const bloques = [
      {
        titulo: 'Forma de pago',
        lineas: [
          {
            id: 'pago',
            texto: tieneObra
              ? '• 50 % al confirmar cada etapa, 50 % al terminar la misma.'
              : '• 50 % al confirmar el presupuesto, 40 % al presentar el trámite ante los organismos y 10 % al aprobarse.'
          },
          {
            id: 'pago_ajuste',
            texto: '• Para ajuste de pagos se toma como referencia la Unidad Indexada del día',
            fijo: `(${fmtFecha(fechaUI || fechaPresupuesto)}) — COTIZACIÓN U.I.: $ ${fmtNum(cotizaciones.ui, 4)} | DÓLAR BROU: $ ${fmtNum(cotizaciones.usdBrou, 2)}${datosContactoCobro}`
          },
          {
            id: 'pago_gastos',
            texto: '• Los gastos extras y municipales están sujetos a liquidación por parte de los organismos, pagando los mismos en red de cobranza.'
          },
          ...(tieneObra
            ? [
                {
                  id: 'pago_recalculo',
                  texto: '• De existir una diferencia importante entre el costo estimado y el costo real cotizado por las empresas, a solicitud del cliente se pueden recalcular los honorarios para asimilarlos a los precios obtenidos para la realización de la obra, incluso considerando la realización de la obra en etapas.'
                }
              ]
            : [])
        ]
      }
    ];

    if (tieneObra) {
      const etapa = (id, nombre, k, pctObra, tiempo, texto) => {
        const { corresponde, comun, porRubro } = repartoEtapas[k];
        if (!etapasActivas[id] || !corresponde) return [];
        return [
          {
            nombre,
            titulo: `${nombre}${comun ? ` (${comun})` : ''} · ${fmtPctCorto(pctObra)} del costo de obra`,
            tiempo: { id: `${id}_tiempo`, nombre: `tiempo estimado de ${nombre}`, texto: tiempo },
            aclaracion: comun ? '' : `Parte del honorario por rubro: ${porRubro}`,
            lineas: [{ id, texto }]
          }
        ];
      };
      bloques.push(
        { titulo: 'Descripción de proyecto', lineas: [{ id: 'proyecto', texto: INITIAL_DESCRIPCION_PROYECTO }] },
        {
          titulo: 'Descripción de etapas',
          lineas: [
            {
              id: 'etapas',
              texto: 'El porcentaje junto a cada etapa es su parte del honorario completo de obra.',
              fijo: `Los porcentajes sobre el costo de obra son antes de descuentos y suman ${fmtPctCorto(pTot)}.`
            }
          ]
        },
        ...etapa('e1', 'Anteproyecto', 'pAnte', p1, '15 días', 'Se realizará una propuesta arquitectónica de acuerdo a las afectaciones normativas vigentes. Se entregarán planos a escala 1/100 en formato papel y digital PDF. Incluye fachadas, cortes y plantas (no incluye perspectivas). Esta etapa no incluye el relevamiento ni digitalización de lo existente.'),
        ...etapa('e3', 'Proyecto Ejecutivo', 'pEjec', p3, '30 días', 'Consiste en la confección de los recaudos necesarios para la realización y cotización de la obra: Memoria constructiva, Planos generales, Albañilería esc. 1:50, Sanitarias esc. 1:50, Anteproyecto Eléctricas esc. 1:50 y Planillas de carpinterías, cocina y baños esc. 1:20.'),
        ...etapa('e2', 'Permiso ante organismos', 'pPerm', p2, 'presentación 15 días', 'Incluye presentación y seguimiento del permiso de construcción ante organismos públicos: Planos Municipales, planos BPS, formularios, Albañilería esc. 1:100 e Instalaciones Sanitarias esc. 1:100.'),
        ...etapa('e4', 'Dirección de Obra', 'pDir', p4, '3 meses de obra', 'Seguimiento y control de ejecución de obra y ajustes de proyecto sobre variantes que puedan surgir. Se estima una (1) visita por semana a obra.'),
        {
          titulo: 'Gastos extras y notas de obra',
          lineas: [
            {
              id: 'obra_gastos',
              texto: '• Gastos extras: Gestoría para tramitación en BPS, planos, timbres, perspectivas (USD 100 c/u), costos de organismos públicos, certificados notariales y asesores de estructura / hidráulico.'
            },
            {
              id: 'obra_nota1',
              texto: '• NOTA 1: En caso de actividad comercial no incluye habilitaciones de funcionamiento ni de bomberos.'
            },
            {
              id: 'obra_nota2',
              texto: '• NOTA 2: El titular deberá presentar Certificado Notarial y Tributos Municipales al día.'
            }
          ]
        }
      );
    }
    if (tieneDNB) {
      bloques.push({
        titulo: 'Notas correspondientes a Dirección Nacional de Bomberos (DNB)',
        lineas: [
          {
            id: 'dnb_gastos',
            texto: '• Gastos extras son estimados; dependen de la cantidad de personas a capacitar y la categoría del establecimiento, sujeto a liquidación por Bomberos.'
          },
          {
            id: 'dnb_titular',
            texto: '• No incluye asesores extras ni plan de evacuación. El titular deberá presentar Cédula, boleta de extintores, medidas de detección y Firma técnica (Form. A4) de Electricista autorizado por UTE.'
          }
        ]
      });
    }
    if (tieneBPS) {
      bloques.push({
        titulo: 'Notas correspondientes a la gestión ante BPS',
        lineas: [
          {
            id: 'bps_jornales',
            texto: '• El cálculo final de jornales será definido por BPS. El titular deberá presentar Minuta notarial según modelo BPS y Cédula. Se entregan formularios F1, F3 y F6 con firma técnica.'
          },
          { id: 'bps_gestoria', texto: '• IMPORTANTE: EN LOS HONORARIOS NO SE INCLUYE GESTORÍA ANTE BPS.' }
        ]
      });
    }
    if (tieneRegu) {
      bloques.push({
        titulo: 'Notas correspondientes a regularización municipal (Intendencia)',
        lineas: [
          {
            id: 'regularizacion',
            texto: '• De no cumplir con normativas municipales se solicitará tolerancia con los recargos que la Intendencia disponga. El titular deberá presentar Minuta notarial y Tributos municipales al día. NO INCLUYE ASESORES.'
          }
        ]
      });
    }
    if (tieneHF) {
      bloques.push({
        titulo: 'Notas correspondientes a habilitación de funcionamiento comercial',
        lineas: [
          {
            id: 'habilitacion',
            texto: '• El titular deberá presentar Minuta notarial, Tributos municipales al día y Contrato con empresa recolectora de residuos comerciales.'
          }
        ]
      });
    }
    if (tieneTram) {
      bloques.push({
        titulo: 'Notas de trámites técnicos y digitalización',
        lineas: [
          {
            id: 'tramite',
            texto: '• El titular deberá presentar planos antecedentes registrados en BPS o Intendencia y Tributos municipales al día. Plazo estimado: 10 a 15 días hábiles.'
          }
        ]
      });
    }
    return bloques;
  }, [
    itemsCalculados,
    itemsObraReforma,
    repartoEtapas,
    totalesHonorarios.montoEstimadoObraUSD,
    etapasActivas,
    fechaPresupuesto,
    cotizaciones,
    estudio.cuentaBanco,
    estudio.whatsapp
  ]);

  const tituloProfesional = estudio.arquitectoFirma ? obtenerTituloProfesional(estudio.arquitectoFirma) : '';

  // Las secciones 2 y 3 no siempre salen: se numeran solo las que aparecen
  const hayEtapas = itemsObraReforma.length > 0;
  const hayGastos = montosGastosUYU.totalActivos > 0;
  const numSeccionGastos = 2 + (hayEtapas ? 1 : 0);
  const numSeccionNotas = numSeccionGastos + (hayGastos ? 1 : 0);

  const cambiarDetalleItem = (id, detalle) =>
    setItemsCotizados((prev) => prev.map((x) => (x.id === id ? { ...x, detalle } : x)));

  // Lo calculado no se escribe a mano en la hoja: se cambia donde se carga
  const botonIr = (destino, texto) => (
    <button
      type="button"
      onClick={() => {
        setPestana(destino);
        window.scrollTo(0, 0);
      }}
      className="print:hidden shrink-0 underline font-semibold normal-case text-[11px] text-slate-700 hover:text-slate-950"
    >
      {texto}
    </button>
  );

  const guardarSegmento = (id, texto) =>
    setSegmentos(({ [id]: _anterior, ...resto }) => (texto === undefined ? resto : { ...resto, [id]: texto }));

  const segmentoEditable = ({ id, texto, fijo }, etiqueta, props) => (
    <TextoEditable
      key={id}
      etiqueta={etiqueta}
      valor={segmentos[id] ?? texto}
      recomendado={texto}
      fijo={fijo}
      onGuardar={(nuevo) => guardarSegmento(id, nuevo)}
      {...props}
    />
  );

  const propuestasPendientesCount = useMemo(
    () => propuestasMatriz.filter((p) => p.status === 'PENDIENTE').length,
    [propuestasMatriz]
  );

  // ============================================================================
  // ACCIONES DE RUBROS, AJUSTES LOCALES + PROPUESTAS ADMIN Y EXCEL MATRIZ_LOCAL
  // ============================================================================
  const agregarRubroALista = () => {
    if (!rubroElegidoObj) {
      if (busquedaRubro.trim()) {
        setNuevoRubroForm((p) => ({ ...p, nombre: busquedaRubro.trim() }));
        setModalNuevoRubroOpen(true);
        mostrarToast(`"${busquedaRubro.trim()}" no está en la matriz: crealo aquí`, 'warn');
      } else {
        mostrarToast('Seleccioná un rubro del buscador primero', 'warn');
      }
      return;
    }
    const sup = parseNum(supInput);
    const descExtra = limitarPct(descExtraInput);

    setItemsCotizados((prev) => [
      ...prev,
      {
        id: 'it-' + Date.now(),
        rubroId: rubroElegidoObj.id,
        rubroSnapshot: rubroElegidoObj,
        sup,
        descExtra
      }
    ]);
    setTextoSeccion4Personalizado('');

    if (rubroElegidoObj.divide4Etapas && sup > 0) {
      setGastos((prev) => ({
        ...prev,
        municipal: { ...prev.municipal, supObra: sup },
        bomberos: { ...prev.bomberos, superficie: sup }
      }));
    } else if (rubroElegidoObj.categoria === 'REGULARIZACION' && sup > 0) {
      setGastos((prev) => ({
        ...prev,
        municipal: { ...prev.municipal, supRegu: sup }
      }));
    } else if (rubroElegidoObj.categoria === 'HABILITACION FUNCIONAMIENTO' && sup > 0) {
      setGastos((prev) => ({
        ...prev,
        comercialCanelones: { ...prev.comercialCanelones, superficie: sup }
      }));
    }

    setBusquedaRubro('');
    setRubroElegidoId('');
    setSupInput('');
    setDescExtraInput('');
    mostrarToast(`Agregado: ${rubroElegidoObj.nombre}`);
  };

  const guardarNuevoRubroEnCatalogo = async (e) => {
    e.preventDefault();
    if (!nuevoRubroForm.nombre.trim()) return;
    const esObra = nuevoRubroForm.categoria === 'OBRA' || nuevoRubroForm.categoria === 'REFORMA';
    const p1 = parseNum(nuevoRubroForm.pAnte);
    const p2 = parseNum(nuevoRubroForm.pPerm);
    const p3 = parseNum(nuevoRubroForm.pEjec);
    const p4 = parseNum(nuevoRubroForm.pDir);
    if (esObra && Math.abs(p1 + p2 + p3 + p4 - 100) > 0.5) {
      mostrarToast('La suma de las 4 etapas debe ser 100%', 'warn');
      return;
    }

    const nuevo = {
      id: 'r-custom-' + Date.now(),
      nombre: nuevoRubroForm.nombre.trim(),
      minUI: parseNum(nuevoRubroForm.minUI),
      unitUI: esObra ? 0 : parseNum(nuevoRubroForm.unitUI),
      costoObraUsdM2: esObra ? parseNum(nuevoRubroForm.costoObraUsdM2) : 0,
      pctHonObra: esObra ? parseNum(nuevoRubroForm.pctHonObra) : 0,
      divide4Etapas: esObra,
      pAnte: esObra ? p1 : 0,
      pPerm: esObra ? p2 : 0,
      pEjec: esObra ? p3 : 0,
      pDir: esObra ? p4 : 0,
      categoria: nuevoRubroForm.categoria || 'TRAMITE',
      detalle: nuevoRubroForm.detalle.trim()
    };

    if (isAdminSession) {
      if (!(await guardarMatriz([...rubrosCatalogo, nuevo]))) return;
      mostrarToast(`Rubro "${nuevo.nombre}" oficializado en la Matriz Global`);
    } else {
      const nextPriv = [...rubrosPrivadosUsuario, nuevo];
      const guardado = await guardarAjustesUsuario(overridesRubrosUsuario, nextPriv);
      const enviado = await registrarPropuestaMatriz({
        id: `${uid}_${Date.now()}`,
        tipo: 'NUEVO',
        status: 'PENDIENTE',
        nombreRubro: nuevo.nombre,
        rubroPropuesto: nuevo,
        arquitecto: estudio.arquitectoFirma || currentAccount?.nombre || 'Arquitecto',
        email: currentAccount?.email || '',
        createdAt: new Date().toISOString()
      });
      if (guardado && enviado) mostrarToast(`"${nuevo.nombre}" guardado para vos (*) y enviado al administrador`);
      else mostrarToast('No se pudo guardar en la nube. Revisá tu conexión y probá de nuevo', 'warn');
    }

    setModalNuevoRubroOpen(false);
    setNuevoRubroForm({
      nombre: '',
      rubroBaseId: '',
      minUI: 2000,
      unitUI: 10,
      costoObraUsdM2: 1000,
      pctHonObra: 8,
      pAnte: 15,
      pPerm: 25,
      pEjec: 25,
      pDir: 35,
      categoria: 'TRAMITE',
      detalle: ''
    });
  };

  const guardarAjusteRubroMatriz = async () => {
    if (!modalEditarRubroMatriz) return;
    const {
      rubroId,
      nombre,
      categoria,
      detalle,
      esObra,
      minUI,
      unitUI,
      costoObraUsdM2,
      pctHonObra,
      pAnte,
      pPerm,
      pEjec,
      pDir,
      oficialRef
    } = modalEditarRubroMatriz;

    const esObraFinal =
      categoria === 'OBRA' || categoria === 'REFORMA' || (!categoria && Boolean(esObra));
    const valoresNuevos = {
      ...(isAdminSession && nombre ? { nombre: nombre.trim() } : {}),
      ...(isAdminSession ? { detalle: detalle.trim() } : {}),
      ...(isAdminSession && categoria
        ? { categoria, divide4Etapas: esObraFinal }
        : {}),
      minUI: parseNum(minUI),
      ...(esObraFinal
        ? {
            costoObraUsdM2: parseNum(costoObraUsdM2),
            pctHonObra: parseNum(pctHonObra),
            ...(isAdminSession
              ? {
                  pAnte: parseNum(pAnte),
                  pPerm: parseNum(pPerm),
                  pEjec: parseNum(pEjec),
                  pDir: parseNum(pDir)
                }
              : {})
          }
        : { unitUI: parseNum(unitUI) })
    };

    if (isAdminSession && esObraFinal) {
      const suma = valoresNuevos.pAnte + valoresNuevos.pPerm + valoresNuevos.pEjec + valoresNuevos.pDir;
      if (Math.abs(suma - 100) > 0.5) {
        mostrarToast('La suma de las 4 etapas debe ser 100%', 'warn');
        return;
      }
    }

    const privado = rubrosPrivadosUsuario.find((p) => p.id === rubroId);
    const esPrivado = privado && !rubrosCatalogo.some((r) => r.id === rubroId);

    if (isAdminSession) {
      const next = rubrosCatalogo.map((r) => (r.id === rubroId ? { ...r, ...valoresNuevos } : r));
      if (!(await guardarMatriz(next))) return;
      mostrarToast(`Rubro "${valoresNuevos.nombre || nombre}" actualizado oficialmente para todos`);
    } else {
      const rubroPropuesto = esPrivado ? { ...privado, ...valoresNuevos } : null;
      const guardado = await guardarAjustesUsuario(
        esPrivado ? overridesRubrosUsuario : { ...overridesRubrosUsuario, [rubroId]: valoresNuevos },
        esPrivado
          ? rubrosPrivadosUsuario.map((p) => (p.id === rubroId ? rubroPropuesto : p))
          : rubrosPrivadosUsuario
      );
      const enviado = await registrarPropuestaMatriz({
        id: buscarPendienteMio(rubroId)?.id || `${uid}_${Date.now()}`,
        tipo: esPrivado ? 'NUEVO' : 'AJUSTE',
        ...(esPrivado ? { rubroPropuesto } : {}),
        status: 'PENDIENTE',
        rubroId,
        nombreRubro: nombre,
        esObra,
        valoresOficiales: oficialRef
          ? {
              minUI: oficialRef.minUI,
              unitUI: oficialRef.unitUI,
              costoObraUsdM2: oficialRef.costoObraUsdM2,
              pctHonObra: oficialRef.pctHonObra
            }
          : null,
        valoresNuevos,
        arquitecto: estudio.arquitectoFirma || currentAccount?.nombre || 'Arquitecto',
        email: currentAccount?.email || '',
        createdAt: new Date().toISOString()
      });
      if (guardado && enviado) mostrarToast('Guardado solo para vos (*) y enviado al administrador');
      else mostrarToast('No se pudo guardar en la nube. Revisá tu conexión y probá de nuevo', 'warn');
    }
    setModalEditarRubroMatriz(null);
  };

  const restaurarRecomendadoRubro = async (rubroId) => {
    const nextOv = { ...overridesRubrosUsuario };
    delete nextOv[rubroId];
    setModalEditarRubroMatriz(null);
    await guardarAjustesUsuario(nextOv, rubrosPrivadosUsuario);
    const pendiente = buscarPendienteMio(rubroId);
    if (pendiente) await cambiarEstadoPropuesta(pendiente, 'RETIRADO');
    mostrarToast('Valores restaurados al Recomendado de la Matriz Oficial');
  };

  const importarMatrizLocalExcel = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const XLSX = await cargarSheetJs();
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const sheetName =
        wb.SheetNames.find((n) => normalizarTexto(n).includes('matriz')) || wb.SheetNames[0];
      const ws = wb.Sheets[sheetName];
      const filas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

      const importados = [];
      const actualPorNombre = new Map(rubrosCatalogo.map((x) => [normalizarTexto(x.nombre), x]));
      let headerIdx = -1;
      for (let i = 0; i < Math.min(12, filas.length); i++) {
        const joined = (filas[i] || []).map((c) => normalizarTexto(c)).join(' ');
        if (joined.includes('detalle del rubro') || joined.includes('honorario minimo')) {
          headerIdx = i;
          break;
        }
      }

      if (headerIdx >= 0) {
        for (let r = headerIdx + 1; r < filas.length; r++) {
          const row = filas[r] || [];
          const nombre = String(row[1] ?? '').trim();
          if (!nombre) continue;
          const minUI = parseNum(row[2]);
          const costoObraUsdM2 = parseNum(row[4]);
          const unitUI = parseNum(row[5]);
          let pctHonObra = parseNum(row[6]);
          if (pctHonObra > 0 && pctHonObra < 1) pctHonObra = Number((pctHonObra * 100).toFixed(2));
          const divide4Etapas = normalizarTexto(row[8]) === 'si';
          let pAnte = parseNum(row[9]);
          let pPerm = parseNum(row[10]);
          let pEjec = parseNum(row[11]);
          let pDir = parseNum(row[12]);
          if (pAnte > 0 && pAnte <= 1) pAnte *= 100;
          if (pPerm > 0 && pPerm <= 1) pPerm *= 100;
          if (pEjec > 0 && pEjec <= 1) pEjec *= 100;
          if (pDir > 0 && pDir <= 1) pDir *= 100;
          const categoria = String(row[13] ?? '').trim() || (divide4Etapas ? 'OBRA' : 'TRAMITE');

          const actual = actualPorNombre.get(normalizarTexto(nombre));
          const detalleExcel = limpiarDetalleExcel(row[14]);
          // Si el Excel trae el mismo texto sin tildes, queda el que ya está bien escrito
          const mismoDetalle = normalizarTexto(detalleExcel) === normalizarTexto(actual?.detalle);

          importados.push({
            id: actual?.id || `r-xl-${Date.now()}-${r}`,
            nombre,
            minUI,
            costoObraUsdM2,
            unitUI,
            pctHonObra,
            divide4Etapas,
            ...(divide4Etapas
              ? etapasDeRubro({ pAnte, pPerm, pEjec, pDir })
              : { pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0 }),
            categoria,
            detalle: !detalleExcel || mismoDetalle ? actual?.detalle || '' : detalleExcel
          });
        }
      }

      if (importados.length > 0) {
        if (await guardarMatriz(importados)) mostrarToast(`Importados ${importados.length} rubros desde "${sheetName}"`);
      } else {
        mostrarToast('No se encontraron rubros en la hoja MATRIZ_LOCAL', 'warn');
      }
    } catch (err) {
      mostrarToast(`Error leyendo Excel: ${err?.message || 'formato inválido'}`, 'warn');
    }
    e.target.value = '';
  };

  const crearNuevaPropuesta = async () => {
    const nuevaId = 'prop_' + Date.now();
    const nueva = {
      numeroPresupuesto: String(Math.floor(26120000 + Math.random() * 9000)),
      fechaPresupuesto: HOY_ISO,
      cliente: { nombre: '', ubicacion: '', padron: '' },
      monedaPdf: 'UYU',
      ivaPct: 22,
      itemsCotizados: [],
      etapasActivas: { e1: true, e2: true, e3: true, e4: true },
      gastos: INITIAL_GASTOS_CONFIG,
      segmentos: {},
      textoSeccion4Personalizado: '',
      updatedAt: new Date().toISOString()
    };
    try {
      await setDoc(doc(refPresupuestos(uid), nuevaId), nueva);
    } catch {
      mostrarToast('No se pudo crear el presupuesto en la nube', 'warn');
      return;
    }
    cargarPropuestaEnMemoria({ id: nuevaId, ...nueva });
    setModalMisPropuestasOpen(false);
    mostrarToast('Nuevo presupuesto en blanco creado');
  };

  const eliminarPropuesta = async (id) => {
    if (propuestasCloud.length <= 1) {
      mostrarToast('Debe quedar al menos un presupuesto activo', 'warn');
      return;
    }
    if (id === activePropId) {
      // Sin esto, el guardado que quedó en espera lo volvería a crear
      clearTimeout(saveTimerRef.current);
      guardadoPendienteRef.current = null;
      cargarPropuestaEnMemoria(propuestasCloud.find((p) => p.id !== id));
    }
    try {
      await deleteDoc(doc(refPresupuestos(uid), id));
    } catch {
      mostrarToast('No se pudo eliminar en la nube', 'warn');
      return;
    }
    mostrarToast('Presupuesto eliminado');
  };

  const actualizarPerfilEstudio = (parcial) => {
    const next = { ...estudio, ...parcial };
    setEstudio(next);
    guardarEnCuenta({ estudioProfile: next });
  };

  const subirCuentasLocales = async (local) => {
    setSubiendoLocales(true);
    try {
      await subirCuentaLocal(local, currentAccount);
      setCuentasLocales(cuentasDelNavegador());
      mostrarToast(`Se subieron ${local.presupuestos.length} presupuestos a tu cuenta`);
    } catch {
      mostrarToast('No se pudieron subir. No borres los datos del navegador y probá de nuevo', 'warn');
    } finally {
      setSubiendoLocales(false);
    }
  };

  // ============================================================================
  // PORTAL DE ACCESO
  // ============================================================================
  if (!authReady) {
    return (
      <div className="min-h-screen bg-neutral-950 text-white flex items-center justify-center text-sm">
        Cargando Presupuestador de Honorarios...
      </div>
    );
  }

  if (!currentAccount) {
    return (
      <AuthPortalHonorarios
        onLoginSuccess={(cuenta) => {
          abrirSesion(cuenta);
          mostrarToast(cuenta.isAdmin ? 'Sesión de administrador activa' : `Hola, ${cuenta.nombre}`);
        }}
      />
    );
  }

  const cerrarSesion = async () => {
    // Sin internet el guardado queda esperando: no se bloquea la salida más de 3 segundos
    await Promise.race([guardarPendiente(), new Promise((listo) => setTimeout(listo, 3000))]);
    setCurrentAccount(null);
    setIsAdminSession(false);
    await cerrarSesionNube();
  };

  const cambiarComercialCanelones = (campos) =>
    setGastos((prev) => ({ ...prev, comercialCanelones: { ...prev.comercialCanelones, ...campos } }));

  // El gasto municipal tiene dos partes que se pueden sumar: el permiso y, en Canelones, la habilitación comercial
  const partesMunicipales = [
    {
      key: 'municipal',
      nombre: 'permiso',
      labelPdf:
        gastos.municipal.intendencia === 'CANELONES'
          ? 'Intendencia de Canelones: permiso de construcción y regularización'
          : `Mun. ${gastos.municipal.intendencia.slice(0, 3)}`,
      monto: montosGastosUYU.municipal
    },
    {
      key: 'comercialCanelones',
      nombre: 'habilitación',
      labelPdf: 'Intendencia de Canelones: habilitación comercial',
      monto: montosGastosUYU.comercialCanelones.total
    }
  ];
  const partesIncluidas = partesMunicipales.filter((p) => gastos[p.key].activo);
  const conHabilitaciones = gastos.municipal.intendencia === 'CANELONES' || gastos.comercialCanelones.activo;
  const soloHabilitaciones =
    itemsCalculados.length > 0 && itemsCalculados.every((it) => it.rubro.categoria === 'HABILITACION FUNCIONAMIENTO');
  const parteSugerida =
    partesIncluidas[0]?.key || (conHabilitaciones && soloHabilitaciones ? 'comercialCanelones' : 'municipal');
  const parteVisible = conHabilitaciones ? parteMunicipal : 'municipal';

  const incluirGasto = (key, activo) => setGastos((prev) => ({ ...prev, [key]: { ...prev[key], activo } }));

  const listaGastosCards = [
    {
      key: 'municipal',
      num: 1,
      label: `Mun. ${gastos.municipal.intendencia.slice(0, 3)}`,
      monto: (partesIncluidas.length ? partesIncluidas : partesMunicipales.filter((p) => p.key === parteSugerida)).reduce(
        (suma, p) => suma + p.monto,
        0
      ),
      activo: partesIncluidas.length > 0,
      aclaracion: conHabilitaciones && partesIncluidas.map((p) => p.nombre).join(' + ')
    },
    { key: 'bomberos', num: 2, label: 'Bomberos', monto: montosGastosUYU.bomberos },
    { key: 'bps', num: 3, label: 'BPS', monto: montosGastosUYU.bps },
    { key: 'planos', num: 4, label: 'Planos', monto: montosGastosUYU.planos },
    { key: 'timbres', num: 5, label: 'Timbres', monto: montosGastosUYU.timbres },
    { key: 'viaticos', num: 6, label: 'Viáticos', monto: montosGastosUYU.viaticos },
    { key: 'asesores', num: 7, label: 'Asesores', monto: montosGastosUYU.asesores }
  ].map((g) => ({ activo: gastos[g.key].activo, ...g }));

  const lineasGastosPdf = [
    ...partesIncluidas.map((p) => ({ ...p, num: 1 })),
    ...listaGastosCards.filter((g) => g.key !== 'municipal' && g.activo)
  ];

  const marcarGastoCard = (key, activo) => {
    if (key !== 'municipal') return incluirGasto(key, activo);
    if (activo) return incluirGasto(parteSugerida, true);
    partesMunicipales.forEach((p) => incluirGasto(p.key, false));
  };

  const abrirGasto = (key) => {
    if (key === 'municipal') setParteMunicipal(parteSugerida);
    setModalGastoActivo(key);
  };

  return (
    <div
      className={`min-h-screen bg-[#FAFAFA] print:bg-white text-neutral-900 antialiased ${
        isAdminSession ? '' : 'pb-20 md:pb-0 md:pl-24 print:p-0'
      }`}
    >
      {!isAdminSession && (
        <nav
          aria-label="Secciones"
          className="fixed z-40 inset-x-0 bottom-0 md:inset-x-auto md:bottom-auto md:left-2 md:top-1/2 md:-translate-y-1/2 md:w-[88px] bg-neutral-950 text-neutral-300 border border-neutral-800 md:rounded-2xl shadow-2xl flex md:flex-col gap-1 p-1.5 print:hidden"
        >
          {[
            { id: 'datos', texto: 'Datos de obra', Icono: ClipboardList },
            { id: 'presupuesto', texto: 'Presupuesto', Icono: FileText },
            { id: 'impresion', texto: 'Impresión', Icono: Printer }
          ].map(({ id, texto, Icono }) => (
            <button
              key={id}
              type="button"
              aria-current={pestana === id ? 'page' : undefined}
              onClick={() => {
                setPestana(id);
                window.scrollTo(0, 0);
              }}
              className={`flex-1 md:flex-none md:w-full py-2 rounded-xl flex flex-col items-center gap-1 text-[11px] leading-tight font-semibold transition ${
                pestana === id ? 'bg-[#f6b20a] text-neutral-950' : 'hover:bg-neutral-800 hover:text-white'
              }`}
            >
              <Icono className="w-5 h-5" />
              {texto}
            </button>
          ))}
          <button
            type="button"
            onClick={cerrarSesion}
            className="flex-1 md:flex-none md:w-full py-2 rounded-xl flex flex-col items-center gap-1 text-[11px] leading-tight font-semibold text-rose-300 hover:bg-rose-600 hover:text-white transition"
          >
            <LogOut className="w-5 h-5" />
            Salir
          </button>
        </nav>
      )}
      <input
        ref={logoInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={async (e) => {
          const f = e.target.files?.[0];
          if (!f) return;
          try {
            const url = await comprimirLogo(f);
            actualizarPerfilEstudio({ logoUrl: url });
            mostrarToast('Logo del estudio guardado');
          } catch {
            mostrarToast('No se pudo cargar la imagen', 'warn');
          }
          e.target.value = '';
        }}
      />
      <input
        ref={excelInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls"
        className="hidden"
        onChange={importarMatrizLocalExcel}
      />

      {/* ====================================================================
          BARRA SUPERIOR MINIMALISTA CON LOGO CUADRADO FIJO Y COTIZACIONES
      ==================================================================== */}
      <header className={`bg-neutral-950 text-white border-b border-neutral-800/80 sticky top-0 z-30 print:hidden ${isAdminSession ? '' : 'md:-ml-24 md:pl-24'}`}>
        <div className="max-w-7xl mx-auto px-5 py-2.5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3.5">
            <button
              type="button"
              onClick={() => logoInputRef.current?.click()}
              title="Clic para cargar o cambiar el logo de tu estudio (queda guardado para todos los presupuestos)"
              className={`group relative w-10 h-10 rounded-lg border flex items-center justify-center overflow-hidden shrink-0 transition ${
                estudio.logoUrl
                  ? 'bg-white border-neutral-700'
                  : 'bg-neutral-900 hover:bg-neutral-800 border-neutral-700'
              }`}
            >
              {estudio.logoUrl ? (
                <>
                  <img
                    src={estudio.logoUrl}
                    alt="Logo Estudio"
                    className="w-full h-full object-contain p-1"
                  />
                  <span className="absolute inset-0 bg-neutral-950/75 opacity-0 group-hover:opacity-100 text-[9px] font-medium text-white flex items-center justify-center transition">
                    Cambiar
                  </span>
                </>
              ) : (
                <div className="flex flex-col items-center justify-center text-neutral-300 group-hover:text-white">
                  <Upload className="w-3.5 h-3.5" />
                  <span className="text-[8px] font-semibold uppercase tracking-wider mt-0.5">Logo</span>
                </div>
              )}
            </button>
            <div>
              <h1 className="text-sm font-semibold tracking-tight text-white">
                Presupuestador de Honorarios de Arquitectura
              </h1>
              <div className="flex items-center gap-2 text-[11px] text-neutral-300">
                <span>{currentAccount.nombre}</span>
                <span>·</span>
                <span className="inline-flex items-center gap-1">
                  {syncState === 'guardando' && <Cloud className="w-3 h-3 text-neutral-200 animate-pulse" />}
                  {syncState === 'sincronizado' && <CheckCircle2 className="w-3 h-3 text-neutral-300" />}
                  {syncState === 'error' && <AlertTriangle className="w-3 h-3 text-amber-400" />}
                  {syncState === 'guardando'
                    ? 'Guardando...'
                    : syncState === 'error'
                    ? 'Sin guardar: revisá tu conexión'
                    : 'Guardado en la nube'}
                </span>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-[11px] bg-neutral-900 border border-neutral-700 rounded-lg px-3 py-1">
            <div className="flex items-center gap-1.5">
              <span className="text-neutral-200 font-semibold">U.I.</span>
              <NumericInput
                value={cotizaciones.ui}
                decimals={4}
                unit="$"
                onChange={(val) => guardarCotizacion('ui', val)}
                className="!bg-neutral-950 !border-neutral-700 !px-2 !py-0.5 w-24"
                inputClassName="!text-white !text-[11px]"
                unitClassName="!text-neutral-400 !text-[10px]"
              />
              <span className={`text-[10px] ${cotizFaltan.includes('ui') ? 'text-amber-300' : 'text-neutral-400'}`} title={tituloCotiz('ui')}>
                {etiquetaCotiz('ui')}
              </span>
            </div>
            <span className="text-neutral-700">|</span>
            <div className="flex items-center gap-1.5">
              <span className="text-neutral-200 font-semibold">USD BROU</span>
              <NumericInput
                value={cotizaciones.usdBrou}
                decimals={2}
                unit="$"
                onChange={(val) => guardarCotizacion('usdBrou', val)}
                className="!bg-neutral-950 !border-neutral-700 !px-2 !py-0.5 w-20"
                inputClassName="!text-white !text-[11px]"
                unitClassName="!text-neutral-400 !text-[10px]"
              />
              <span className={`text-[10px] ${cotizFaltan.includes('usdBrou') ? 'text-amber-300' : 'text-neutral-400'}`} title={tituloCotiz('usdBrou')}>
                {etiquetaCotiz('usdBrou')}
              </span>
            </div>
            <span className="text-neutral-700">|</span>
            <div className="flex items-center gap-1.5">
              <span className="text-neutral-200 font-semibold">U.R.</span>
              <NumericInput
                value={cotizaciones.ur}
                decimals={2}
                unit="$"
                onChange={(val) => guardarCotizacion('ur', val)}
                className="!bg-neutral-950 !border-neutral-700 !px-2 !py-0.5 w-24"
                inputClassName="!text-white !text-[11px]"
                unitClassName="!text-neutral-400 !text-[10px]"
              />
              <span className={`text-[10px] ${cotizFaltan.includes('ur') ? 'text-amber-300' : 'text-neutral-400'}`} title={tituloCotiz('ur')}>
                {etiquetaCotiz('ur')}
              </span>
            </div>
          </div>

          <div className="flex items-center gap-1.5">
            {isAdminSession ? (
              <span className="px-3 py-1.5 rounded-lg bg-white text-neutral-950 border border-white text-xs font-semibold inline-flex items-center gap-1.5">
                <ShieldCheck className="w-3.5 h-3.5" />
                <span>Administrador ({propuestasPendientesCount} pend.)</span>
              </span>
            ) : (
              <button
                type="button"
                onClick={() => setModalMisPropuestasOpen(true)}
                className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 border border-neutral-700 text-neutral-100 text-xs font-medium inline-flex items-center gap-1.5 transition"
              >
                <FolderOpen className="w-3.5 h-3.5 text-neutral-300" />
                <span>Mis Presupuestos ({propuestasCloud.length})</span>
              </button>
            )}
            {isAdminSession && (
            <button
              type="button"
              onClick={cerrarSesion}
              className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 border border-neutral-700 text-neutral-200 hover:text-white text-xs font-medium inline-flex items-center gap-1 transition"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span>Salir</span>
            </button>
            )}
          </div>
        </div>
      </header>

      {/* ====================================================================
          CONTENIDO INTERACTIVO EN PANTALLA
      ==================================================================== */}
      <main className="max-w-7xl mx-auto px-5 py-5 space-y-4 print:hidden">
        {isAdminSession && (
          <section className="bg-white border border-neutral-900 rounded-xl p-4 space-y-4 shadow-sm text-xs">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-neutral-200 pb-2.5">
              <div>
                <h2 className="font-semibold text-sm text-neutral-900">
                  Panel de Administración — Matriz Oficial y Autorizaciones
                </h2>
                <p className="text-[11px] text-neutral-600">
                  Hacé <strong>doble clic</strong> sobre cualquier rubro de la matriz para editarlo. Los cambios enviados por usuarios aparecen arriba para oficializar.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setNuevoRubroForm((p) => ({ ...p, nombre: '', rubroBaseId: '' }));
                    setModalNuevoRubroOpen(true);
                  }}
                  className="px-3 py-1.5 rounded-lg border border-neutral-900 bg-white hover:bg-neutral-100 text-neutral-950 font-semibold inline-flex items-center gap-1"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>Nuevo Rubro</span>
                </button>
                <button
                  type="button"
                  onClick={() => excelInputRef.current?.click()}
                  className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 text-white font-medium inline-flex items-center gap-1.5"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span>Cargar Excel Matriz</span>
                </button>
              </div>
            </div>

            {propuestasMatriz.filter((p) => p.status === 'PENDIENTE').length > 0 && (
              <div className="space-y-2">
                <div className="text-[11px] font-bold uppercase tracking-[0.05em] text-neutral-700">
                  Pendientes de Autorización ({propuestasPendientesCount})
                </div>
                <div className="divide-y divide-neutral-200 bg-neutral-50/70 rounded-lg border border-neutral-200 max-h-64 overflow-y-auto">
                  {propuestasMatriz
                    .filter((p) => p.status === 'PENDIENTE')
                    .map((prop) => (
                      <div key={prop.id} className="p-3 flex flex-wrap items-center justify-between gap-3">
                        <div className="space-y-0.5">
                          <div className="font-semibold text-neutral-900">
                            <span className="px-1.5 py-0.5 rounded bg-neutral-900 text-white text-[10px] mr-1.5">
                              {prop.tipo === 'NUEVO' ? 'RUBRO NUEVO' : 'AJUSTE TARIFA'}
                            </span>
                            {prop.nombreRubro}
                          </div>
                          <div className="text-neutral-500">
                            Enviado por: <strong className="text-neutral-800">{prop.arquitecto}</strong> ({prop.email})
                          </div>
                          {prop.tipo === 'AJUSTE' && prop.valoresNuevos && (
                            <div className="text-[11px] text-neutral-700 tabular-nums">
                              Propuesto: Mín. <strong>{fmtNum(prop.valoresNuevos.minUI)} U.I.</strong>
                              {prop.esObra
                                ? ` · Obra ${fmtNum(prop.valoresNuevos.costoObraUsdM2)} USD/m² · Hon. ${fmtPct(prop.valoresNuevos.pctHonObra)}`
                                : ` · Unit. ${fmtNum(prop.valoresNuevos.unitUI, 1)} U.I./m²`}
                              {prop.valoresOficiales && (
                                <span className="text-neutral-400 ml-2">
                                  (Oficial: Mín. {fmtNum(prop.valoresOficiales.minUI)} U.I.
                                  {prop.esObra
                                    ? ` · ${fmtNum(prop.valoresOficiales.costoObraUsdM2)} USD/m² · ${fmtPct(prop.valoresOficiales.pctHonObra)}`
                                    : ` · ${fmtNum(prop.valoresOficiales.unitUI, 1)} U.I./m²`}
                                  )
                                </span>
                              )}
                            </div>
                          )}
                        </div>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => aprobarPropuestaMatrizAdmin(prop)}
                            className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 text-white font-medium"
                          >
                            Oficializar para todos
                          </button>
                          <button
                            type="button"
                            onClick={() => mantenerPrivadoPropuestaAdmin(prop)}
                            className="px-3 py-1.5 rounded-lg border border-neutral-200 bg-white text-neutral-700 font-medium hover:bg-neutral-50"
                          >
                            Dejar solo al usuario
                          </button>
                        </div>
                      </div>
                    ))}
                </div>
              </div>
            )}

            {/* MATRIZ OFICIAL COMPLETA (DOBLE CLIC PARA EDITAR RUBRO) */}
            <div className="space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="text-[11px] font-bold uppercase tracking-[0.05em] text-neutral-800">
                  Matriz Oficial de Rubros ({rubrosCatalogo.length}) — Doble clic para editar
                </div>
                <div className="relative w-full sm:w-72">
                  <Search className="w-3.5 h-3.5 text-neutral-500 absolute left-2.5 top-2" />
                  <input
                    value={filtroMatrizAdmin}
                    onChange={(e) => setFiltroMatrizAdmin(e.target.value)}
                    placeholder="Filtrar rubro en la matriz..."
                    className="w-full pl-8 pr-3 py-1 rounded-lg border border-neutral-300 text-xs focus:outline-none focus:border-neutral-900"
                  />
                </div>
              </div>

              <div className="overflow-auto max-h-[62vh] border border-neutral-200 rounded-lg">
                <table className="w-full text-xs">
                  <thead className="bg-neutral-100 text-neutral-700 text-[10px] uppercase tracking-[0.05em] border-b border-neutral-200 sticky top-0">
                    <tr>
                      <th className="px-3 py-2 text-left font-bold">Rubro (doble clic para editar)</th>
                      <th className="px-2 py-2 text-left font-bold w-40">Categoría</th>
                      <th className="px-2 py-2 text-right font-bold w-24">Mínimo</th>
                      <th className="px-2 py-2 text-right font-bold w-28">Unit. / Obra</th>
                      <th className="px-2 py-2 text-right font-bold w-20">% Hon.</th>
                      <th className="px-2 py-2 text-center font-bold w-32">Etapas (A/P/E/D)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-neutral-100 tabular-nums">
                    {rubrosCatalogo
                      .filter((r) => {
                        const q = normalizarTexto(filtroMatrizAdmin);
                        if (!q) return true;
                        return q
                          .split(/\s+/)
                          .filter(Boolean)
                          .every((w) => normalizarTexto(`${r.nombre} ${r.categoria}`).includes(w));
                      })
                      .map((r) => {
                        const esObraRow = Boolean(
                          r.divide4Etapas || r.categoria === 'OBRA' || r.categoria === 'REFORMA'
                        );
                        return (
                          <tr
                            key={r.id}
                            onDoubleClick={() =>
                              setModalEditarRubroMatriz({
                                rubroId: r.id,
                                nombre: r.nombre,
                                categoria: r.categoria || (esObraRow ? 'OBRA' : 'TRAMITE'),
                                detalle: r.detalle || '',
                                esObra: esObraRow,
                                minUI: r.minUI,
                                unitUI: r.unitUI,
                                costoObraUsdM2: r.costoObraUsdM2,
                                pctHonObra: r.pctHonObra,
                                ...etapasDeRubro(r),
                                esAjustadoLocal: false,
                                oficialRef: r
                              })
                            }
                            title="Doble clic para editar este rubro en la matriz oficial"
                            className="hover:bg-neutral-100/80 cursor-pointer transition-colors"
                          >
                            <td className="px-3 py-2 font-semibold text-neutral-950">{r.nombre}</td>
                            <td className="px-2 py-2 text-neutral-700 text-[11px]">{r.categoria}</td>
                            <td className="px-2 py-2 text-right font-medium text-neutral-900">
                              {fmtNum(r.minUI)} U.I.
                            </td>
                            <td className="px-2 py-2 text-right font-medium text-neutral-900">
                              {esObraRow
                                ? `${fmtNum(r.costoObraUsdM2)} USD/m²`
                                : `${fmtNum(r.unitUI, 1)} U.I./m²`}
                            </td>
                            <td className="px-2 py-2 text-right font-medium text-neutral-900">
                              {esObraRow ? fmtPct(r.pctHonObra) : '—'}
                            </td>
                            <td className="px-2 py-2 text-center text-[10px] text-neutral-600">
                              {esObraRow
                                ? `${r.pAnte || 0} / ${r.pPerm || 0} / ${r.pEjec || 0} / ${r.pDir || 0}`
                                : '—'}
                            </td>
                          </tr>
                        );
                      })}
                  </tbody>
                </table>
              </div>
            </div>
          </section>
        )}

        {!isAdminSession && (
          <>
            {cuentasLocales.map((c) => (
              <section
                key={c.id}
                className="rounded-xl border border-amber-300 bg-amber-50 p-4 text-sm text-amber-950 flex flex-wrap items-center justify-between gap-3"
              >
                <p>
                  En este navegador hay {c.presupuestos.length}{' '}
                  {c.presupuestos.length === 1 ? 'presupuesto' : 'presupuestos'} de <strong>{c.nombre}</strong> ({c.email}) sin subir a
                  la nube. ¿Pasás todo a tu cuenta?
                </p>
                <div className="flex gap-2">
                  <button
                    type="button"
                    disabled={subiendoLocales}
                    onClick={() => subirCuentasLocales(c)}
                    className="px-4 py-2 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-semibold disabled:opacity-60"
                  >
                    {subiendoLocales ? 'Subiendo...' : 'Subir a mi cuenta'}
                  </button>
                  <button
                    type="button"
                    disabled={subiendoLocales}
                    onClick={() => setCuentasLocales((prev) => prev.filter((x) => x.id !== c.id))}
                    className="px-4 py-2 rounded-lg border border-amber-400 font-semibold hover:bg-amber-100"
                  >
                    Ahora no
                  </button>
                </div>
              </section>
            ))}

            {/* Hasta que llega el presupuesto de la nube no se puede escribir: lo que se cargara se perdería */}
            {!activePropId && (
              <p className="py-10 text-center text-sm font-semibold text-neutral-600">
                {syncState === 'error'
                  ? 'No se pudieron abrir tus presupuestos. Revisá tu conexión y recargá la página.'
                  : 'Abriendo tus presupuestos...'}
              </p>
            )}

            {/* DATOS DEL CLIENTE Y DEL PDF */}
            {activePropId && pestana === 'datos' && (
            <section className="bg-white rounded-xl border border-neutral-200 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)]">
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 text-xs">
                <div className="lg:col-span-6 space-y-2.5">
                  <div className="text-[11px] font-bold uppercase tracking-[0.06em] text-neutral-800">
                    Datos del cliente y la obra
                  </div>
                  <div className="grid grid-cols-12 items-center gap-2">
                    <label className="col-span-4 font-semibold text-neutral-700">Nombre Cliente</label>
                    <input
                      value={cliente.nombre}
                      onChange={(e) => setCliente({ ...cliente, nombre: e.target.value })}
                      placeholder="Nombre del cliente"
                      className="col-span-8 rounded-lg border border-neutral-300 bg-white px-3 py-1.5 font-medium text-neutral-950 placeholder:text-neutral-400 focus:outline-none focus:border-neutral-900"
                    />
                  </div>
                  <div className="grid grid-cols-12 items-center gap-2">
                    <label className="col-span-4 font-semibold text-neutral-700">Ubicación</label>
                    <input
                      value={cliente.ubicacion}
                      onChange={(e) => setCliente({ ...cliente, ubicacion: e.target.value })}
                      placeholder="Dirección de la obra / inmueble"
                      className="col-span-8 rounded-lg border border-neutral-300 bg-white px-3 py-1.5 text-neutral-950 placeholder:text-neutral-400 focus:outline-none focus:border-neutral-900"
                    />
                  </div>
                  <div className="grid grid-cols-12 items-center gap-2">
                    <label className="col-span-4 font-semibold text-neutral-700">Padrón / N° Pres.</label>
                    <input
                      value={cliente.padron}
                      onChange={(e) => setCliente({ ...cliente, padron: e.target.value })}
                      placeholder="N° Padrón"
                      className="col-span-4 rounded-lg border border-neutral-300 bg-white px-3 py-1.5 text-neutral-950 placeholder:text-neutral-400 focus:outline-none focus:border-neutral-900"
                    />
                    <input
                      value={numeroPresupuesto}
                      onChange={(e) => setNumeroPresupuesto(e.target.value)}
                      placeholder="N° Presupuesto"
                      className="col-span-4 rounded-lg border border-neutral-300 bg-neutral-50 px-3 py-1.5 font-mono font-medium text-neutral-800 focus:outline-none focus:border-neutral-900 focus:bg-white"
                    />
                  </div>
                </div>

                <div className="lg:col-span-6 space-y-2.5 lg:border-l lg:border-neutral-200 lg:pl-6">
                  <div className="text-[11px] font-bold uppercase tracking-[0.06em] text-neutral-800">
                    Para presupuesto PDF
                  </div>
                  <div className="grid grid-cols-12 items-center gap-2">
                    <label className="col-span-4 font-semibold text-neutral-700">Nombre</label>
                    <input
                      value={estudio.arquitectoFirma}
                      onChange={(e) => actualizarPerfilEstudio({ arquitectoFirma: e.target.value })}
                      placeholder="Nombre del profesional o estudio"
                      className="col-span-8 rounded-lg border border-neutral-300 bg-white px-3 py-1.5 font-medium text-neutral-950 placeholder:text-neutral-400 focus:outline-none focus:border-neutral-900"
                    />
                  </div>
                  <div className="grid grid-cols-12 items-center gap-2">
                    <label className="col-span-4 font-semibold text-neutral-700">Cuenta Banco</label>
                    <input
                      value={estudio.cuentaBanco}
                      onChange={(e) => actualizarPerfilEstudio({ cuentaBanco: e.target.value })}
                      placeholder="Ej: BROU CA 000000000-00000"
                      className="col-span-8 rounded-lg border border-neutral-300 bg-white px-3 py-1.5 text-neutral-950 placeholder:text-neutral-400 focus:outline-none focus:border-neutral-900"
                    />
                  </div>
                  <div className="grid grid-cols-12 items-center gap-2">
                    <label className="col-span-4 font-semibold text-neutral-700">WhatsApp</label>
                    <input
                      value={estudio.whatsapp}
                      onChange={(e) => actualizarPerfilEstudio({ whatsapp: e.target.value })}
                      placeholder="Ej: 099 000 000"
                      className="col-span-8 rounded-lg border border-neutral-300 bg-white px-3 py-1.5 text-neutral-950 placeholder:text-neutral-400 focus:outline-none focus:border-neutral-900"
                    />
                  </div>
                </div>
              </div>
            </section>
            )}

            {activePropId && pestana === 'presupuesto' && (
              <>
        <section className="bg-white rounded-xl border border-neutral-200 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)] space-y-3.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="text-[11px] font-bold uppercase tracking-[0.06em] text-neutral-800">
              Ingresar Presupuesto · {rubrosEfectivos.length} rubros disponibles{' '}
              <span className="font-normal text-neutral-600 normal-case">
                (doble clic en la tabla para editar)
              </span>
            </div>
            <div className="inline-flex items-center p-0.5 rounded-lg bg-neutral-100 border border-neutral-300/80 text-[11px]">
              {['UYU', 'USD', 'UI'].map((m) => (
                <label
                  key={m}
                  className={`px-2.5 py-1 rounded-md cursor-pointer font-semibold transition ${
                    monedaPdf === m
                      ? 'bg-neutral-950 text-white shadow-xs'
                      : 'text-neutral-700 hover:text-neutral-950'
                  }`}
                >
                  <input
                    type="radio"
                    name="monedaPdf"
                    checked={monedaPdf === m}
                    onChange={() => setMonedaPdf(m)}
                    className="sr-only"
                  />
                  {m === 'UYU' ? '$ UYU' : m === 'UI' ? 'U.I.' : 'USD'}
                </label>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-end text-xs">
            <div className="md:col-span-5 relative">
              <label className="text-[10px] font-bold uppercase tracking-[0.05em] text-neutral-700">
                Rubro de Honorarios
              </label>
              <div className="relative mt-1">
                <Search className="w-3.5 h-3.5 text-neutral-500 absolute left-3 top-2.5" />
                <input
                  value={busquedaRubro}
                  onFocus={() => setMostrarDropdownRubros(true)}
                  onBlur={() => setTimeout(() => setMostrarDropdownRubros(false), 200)}
                  onChange={(e) => {
                    setBusquedaRubro(e.target.value);
                    setRubroElegidoId('');
                    setMostrarDropdownRubros(true);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'ArrowDown') {
                      e.preventDefault();
                      setMostrarDropdownRubros(true);
                      setIndiceRubroActivo((prev) =>
                        rubrosFiltradosBuscador.length > 0
                          ? (prev + 1) % rubrosFiltradosBuscador.length
                          : 0
                      );
                    } else if (e.key === 'ArrowUp') {
                      e.preventDefault();
                      setMostrarDropdownRubros(true);
                      setIndiceRubroActivo((prev) =>
                        rubrosFiltradosBuscador.length > 0
                          ? (prev - 1 + rubrosFiltradosBuscador.length) %
                            rubrosFiltradosBuscador.length
                          : 0
                      );
                    } else if (e.key === 'Enter') {
                      e.preventDefault();
                      if (mostrarDropdownRubros && rubrosFiltradosBuscador[indiceRubroActivo]) {
                        const elegido = rubrosFiltradosBuscador[indiceRubroActivo];
                        setRubroElegidoId(elegido.id);
                        setBusquedaRubro(elegido.nombre);
                        setMostrarDropdownRubros(false);
                      } else if (
                        rubrosFiltradosBuscador.length === 0 &&
                        busquedaRubro.trim().length > 0
                      ) {
                        setNuevoRubroForm((p) => ({ ...p, nombre: busquedaRubro.trim() }));
                        setMostrarDropdownRubros(false);
                        setModalNuevoRubroOpen(true);
                      } else if (rubroElegidoObj) {
                        agregarRubroALista();
                      }
                    } else if (e.key === 'Escape') {
                      setMostrarDropdownRubros(false);
                    }
                  }}
                  placeholder="Escribí para buscar un rubro (ej: obra nueva vivienda, cocina, bomberos)..."
                  className="w-full pl-8 pr-3 py-1.5 rounded-lg border border-neutral-300 font-medium text-neutral-950 placeholder:text-neutral-400 focus:outline-none focus:border-neutral-900"
                />
              </div>
              {mostrarDropdownRubros &&
                (rubrosFiltradosBuscador.length > 0 || busquedaRubro.trim().length > 0) && (
                  <div className="absolute z-40 left-0 right-0 mt-1 bg-white border border-neutral-300 rounded-xl shadow-xl max-h-60 overflow-y-auto divide-y divide-neutral-100">
                    {rubrosFiltradosBuscador.length > 0 ? (
                      rubrosFiltradosBuscador.map((r, idx) => {
                        const activo = idx === indiceRubroActivo;
                        return (
                          <button
                            key={r.id}
                            ref={(el) => {
                              itemDropdownRefs.current[idx] = el;
                            }}
                            type="button"
                            onMouseEnter={() => setIndiceRubroActivo(idx)}
                            onMouseDown={(e) => {
                              e.preventDefault();
                              setRubroElegidoId(r.id);
                              setBusquedaRubro(r.nombre);
                              setMostrarDropdownRubros(false);
                            }}
                            className={`w-full text-left px-3 py-2 flex items-center justify-between gap-2 transition ${
                              activo
                                ? 'bg-neutral-900 text-white'
                                : 'bg-white text-neutral-900 hover:bg-neutral-50'
                            }`}
                          >
                            <span className="font-medium truncate">
                              {r.nombre} {r.esAjustadoLocal ? '(*)' : ''}
                            </span>
                            <span
                              className={`text-[10px] shrink-0 tabular-nums ${
                                activo ? 'text-neutral-300' : 'text-neutral-600'
                              }`}
                            >
                              {r.divide4Etapas
                                ? `${fmtPct(r.pctHonObra)} · ${fmtNum(r.costoObraUsdM2)} USD/m²`
                                : `Mín. ${fmtNum(r.minUI)} U.I. · ${fmtNum(r.unitUI, 1)} U.I./m²`}
                            </span>
                          </button>
                        );
                      })
                    ) : (
                      <div className="p-3.5 space-y-2.5 bg-neutral-50">
                        <div className="text-xs text-neutral-800">
                          No hay coincidencias para{' '}
                          <strong className="text-neutral-950">"{busquedaRubro.trim()}"</strong>. ¿Querés agregar un nuevo rubro?
                        </div>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onMouseDown={(e) => {
                              e.preventDefault();
                              setNuevoRubroForm((p) => ({
                                ...p,
                                nombre: busquedaRubro.trim(),
                                rubroBaseId: ''
                              }));
                              setMostrarDropdownRubros(false);
                              setModalNuevoRubroOpen(true);
                            }}
                            className="px-3.5 py-1.5 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-semibold text-xs transition"
                          >
                            Sí, agregar nuevo rubro
                          </button>
                          <button
                            type="button"
                            onMouseDown={(e) => {
                              e.preventDefault();
                              setMostrarDropdownRubros(false);
                            }}
                            className="px-3 py-1.5 rounded-lg border border-neutral-300 bg-white hover:bg-neutral-100 text-neutral-700 font-semibold text-xs transition"
                          >
                            No
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                )}
            </div>

            <div className="md:col-span-1">
              <label className="text-[10px] font-bold uppercase tracking-[0.05em] text-neutral-700">
                Superficie
              </label>
              <NumericInput
                value={supInput}
                decimals={0}
                unit="m²"
                placeholder="0"
                onChange={(val) => setSupInput(val)}
                onEnter={agregarRubroALista}
                className="mt-1"
              />
            </div>

            <div className="md:col-span-1">
              <label className="text-[10px] font-bold uppercase tracking-[0.05em] text-neutral-700">
                Desc. Extra
              </label>
              <NumericInput
                value={descExtraInput}
                decimals={1}
                unit="%"
                placeholder="0,0"
                onChange={(val) => setDescExtraInput(val === '' ? '' : limitarPct(val))}
                onEnter={agregarRubroALista}
                className="mt-1"
              />
            </div>

            <div className="md:col-span-2">
              <label className="text-[10px] font-bold uppercase tracking-[0.05em] text-neutral-700">
                Monto Trabajo
              </label>
              <div className="mt-1 w-full rounded-lg border border-neutral-300 bg-neutral-50 px-3 py-1.5 text-right font-bold text-neutral-950 tabular-nums">
                {formatMoneda(previewMontoTrabajoUYU, monedaPdf, cotizaciones)}
              </div>
              {previewRecomendadoOficialUYU !== null && (
                <div className="text-[10px] font-semibold text-neutral-700 text-right mt-0.5 tabular-nums">
                  Sugerido: {formatMoneda(previewRecomendadoOficialUYU, monedaPdf, cotizaciones)}
                </div>
              )}
            </div>

            <div className="md:col-span-3">
              <button
                type="button"
                onClick={agregarRubroALista}
                className="w-full py-1.5 px-4 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-semibold text-xs tracking-wide inline-flex items-center justify-center gap-1.5 transition"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Agregar Rubro</span>
              </button>
            </div>
          </div>

          <div className="overflow-x-auto border border-neutral-200 rounded-lg">
            <table className="w-full text-xs">
              <thead className="bg-neutral-100 text-neutral-700 text-[10px] uppercase tracking-[0.05em] border-b border-neutral-200">
                <tr>
                  <th className="px-3 py-2.5 text-left font-bold w-10">N°</th>
                  <th className="px-3 py-2.5 text-left font-bold">Rubro Ingresado (doble clic para editar)</th>
                  <th className="px-3 py-2.5 text-right font-bold w-24">Superficie</th>
                  <th className="px-3 py-2.5 text-center font-bold w-28">Criterio</th>
                  <th className="px-3 py-2.5 text-center font-bold w-24">Desc. m²</th>
                  <th className="px-3 py-2.5 text-center font-bold w-24">Desc. Extra</th>
                  <th className="px-3 py-2.5 text-right font-bold w-36">Monto Cotizado</th>
                  <th className="px-3 py-2.5 text-center font-bold w-20">Acciones</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-neutral-100">
                {itemsCalculados.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-8 text-center text-neutral-600">
                      Todavía no hay rubros cargados. Buscá un rubro arriba y tocá <strong className="text-neutral-900">+ Agregar Rubro</strong>.
                    </td>
                  </tr>
                ) : (
                  itemsCalculados.map((it, idx) => (
                    <tr
                      key={it.id}
                      onClick={() => {
                        if (it.rubro?.esAjustadoLocal && it.calcOficial) {
                          setAvisoRecomendadoFila(
                            `(*) Rubro ajustado (sin autorizar)  |  Precio Recomendado Matriz: ${formatMoneda(it.calcOficial.montoUYU, monedaPdf, cotizaciones)}  (Cotizado: ${formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)})`
                          );
                        } else {
                          setAvisoRecomendadoFila('');
                        }
                      }}
                      onDoubleClick={() => {
                        if (!it.rubro) return;
                        if (!rubrosEfectivos.some((r) => r.id === it.rubroId)) {
                          mostrarToast('Este rubro ya no está en la matriz. Agregá el que lo reemplaza', 'warn');
                          return;
                        }
                        setModalEditarRubroMatriz({
                          rubroId: it.rubro.id,
                          nombre: it.rubro.nombre,
                          categoria: it.rubro.categoria || (it.rubro.divide4Etapas ? 'OBRA' : 'TRAMITE'),
                          esObra: Boolean(
                            it.rubro.divide4Etapas ||
                              it.rubro.categoria === 'OBRA' ||
                              it.rubro.categoria === 'REFORMA'
                          ),
                          minUI: it.rubro.minUI,
                          unitUI: it.rubro.unitUI,
                          costoObraUsdM2: it.rubro.costoObraUsdM2,
                          pctHonObra: it.rubro.pctHonObra,
                          ...etapasDeRubro(it.rubro),
                          esAjustadoLocal: Boolean(it.rubro.esAjustadoLocal),
                          oficialRef: it.rubro.oficialRef || it.rubro
                        });
                      }}
                      title="Doble clic para editar honorario mínimo / unitario de este rubro"
                      className="hover:bg-neutral-50 cursor-pointer transition-colors"
                    >
                      <td className="px-3 py-2.5 font-semibold text-neutral-600 tabular-nums">
                        {String(idx + 1).padStart(2, '0')}
                      </td>
                      <td className="px-3 py-2.5 font-semibold text-neutral-950">
                        {it.rubro?.nombre}
                        {it.rubro?.esAjustadoLocal && (
                          <span className="ml-1.5 text-[10px] px-1.5 py-0.5 rounded bg-neutral-200/70 text-neutral-800 font-semibold border border-neutral-300">
                            (*) Sin autorizar
                          </span>
                        )}
                        {it.rubro?.divide4Etapas && (
                          <span className="ml-2 text-[10px] px-1.5 py-0.5 rounded bg-neutral-100 text-neutral-700 font-semibold border border-neutral-200">
                            4 Etapas
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-right font-semibold text-neutral-800 tabular-nums">
                        {it.sup ? `${fmtNum(it.sup)} m²` : '—'}
                      </td>
                      <td className="px-3 py-2.5 text-center text-neutral-700 font-medium">{it.calc.criterioTexto}</td>
                      <td className="px-3 py-2.5 text-center font-semibold text-neutral-800 tabular-nums">
                        {it.calc.descM2 > 0.01 ? fmtPct(it.calc.descM2) : '—'}
                      </td>
                      <td className="px-3 py-2.5 text-center font-semibold text-neutral-800 tabular-nums">
                        {Number(it.descExtra) > 0.01 ? fmtPct(limitarPct(it.descExtra)) : '—'}
                      </td>
                      <td className="px-3 py-2.5 text-right font-bold text-neutral-950 tabular-nums">
                        {formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)}
                        {it.calcOficial && (
                          <div className="text-[10px] font-medium text-neutral-600">
                            Rec.: {formatMoneda(it.calcOficial.montoUYU, monedaPdf, cotizaciones)}
                          </div>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-center whitespace-nowrap">
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setModalEditarItem({
                              id: it.id,
                              nombre: it.rubro?.nombre,
                              sup: it.sup,
                              descExtra: it.descExtra
                            });
                          }}
                          className="p-1 text-neutral-600 hover:text-neutral-950 hover:bg-neutral-100 rounded transition"
                          title="Editar m² / Desc."
                        >
                          <Edit3 className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setItemsCotizados((prev) => prev.filter((x) => x.id !== it.id));
                            setTextoSeccion4Personalizado('');
                          }}
                          className="p-1 text-neutral-600 hover:text-neutral-950 hover:bg-neutral-100 rounded ml-1 transition"
                          title="Quitar renglón"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-stretch pt-1">
            <div className="md:col-span-6 bg-neutral-50 border border-neutral-200 rounded-xl p-3.5 flex flex-col justify-center">
              <div className="text-[10px] font-bold uppercase tracking-[0.05em] text-neutral-600">
                Monto Estimado de Obra / Reforma
              </div>
              <div className="text-sm sm:text-base font-bold text-neutral-950 mt-1 tabular-nums">
                {totalesHonorarios.montoEstimadoObraUSD > 0 ? (
                  <>
                    USD {fmtNum(totalesHonorarios.montoEstimadoObraUSD, 2)}{' '}
                    <span className="text-xs font-medium text-neutral-600">
                      (Equiv. $ UYU {fmtNum(Math.round(totalesHonorarios.montoEstimadoObraUYU))})
                    </span>
                  </>
                ) : (
                  <span className="text-neutral-600 font-medium text-xs">
                    USD 0,00 — Sin rubros de Obra / Reforma cargados
                  </span>
                )}
              </div>
            </div>

            <div className="md:col-span-6 bg-neutral-50 border border-neutral-200 rounded-xl p-3.5 space-y-1.5 text-xs tabular-nums">
              <div className="flex justify-between">
                <span className="font-semibold text-neutral-700">Subtotal Honorarios</span>
                <span className="font-bold text-neutral-950">
                  {formatMoneda(totalesHonorarios.subtotalUYU, monedaPdf, cotizaciones)}
                </span>
              </div>
              <div className="flex justify-between items-center">
                <span className="font-semibold text-neutral-700 inline-flex items-center gap-1.5">
                  I.V.A.
                  <NumericInput
                    value={ivaPct}
                    decimals={1}
                    unit="%"
                    onChange={(val) => setIvaPct(parseNum(val))}
                    className="!px-1.5 !py-0.5 w-20"
                    inputClassName="!text-xs"
                  />
                </span>
                <span className="font-semibold text-neutral-800">
                  {formatMoneda(totalesHonorarios.ivaUYU, monedaPdf, cotizaciones)}
                </span>
              </div>
              <div className="flex justify-between pt-1.5 border-t border-neutral-300 text-sm">
                <span className="font-bold text-neutral-950">Total Honorarios con IVA</span>
                <span className="font-extrabold text-neutral-950">
                  {formatMoneda(totalesHonorarios.totalConIvaUYU, monedaPdf, cotizaciones)}
                </span>
              </div>
            </div>
          </div>
        </section>

        {/* BLOQUE 3: ETAPAS OBRA / REFORMA (CHECKBOXES INTEGRADOS EN LOS ENCABEZADOS DE LA TABLA) */}
        <section className="bg-white rounded-xl border border-neutral-200 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)]">
          <div className="overflow-x-auto border border-neutral-200 rounded-lg">
            <table className="w-full text-xs">
              <thead className="bg-neutral-100 text-neutral-800 text-[10px] uppercase tracking-[0.05em] border-b border-neutral-200">
                <tr>
                  <th className="px-3 py-2.5 text-left font-bold">Rubro Obra / Reforma (tildá las etapas a cotizar)</th>
                  <th className="px-2 py-2.5 text-right font-bold w-20">Sup.</th>
                  {[
                    { key: 'e1', label: '1. Anteproyecto' },
                    { key: 'e2', label: '2. Permisos' },
                    { key: 'e3', label: '3. Ejecutivo' },
                    { key: 'e4', label: '4. Dirección' }
                  ].map((et) => (
                    <th key={et.key} className="px-2 py-2.5 text-right font-bold">
                      <label className="inline-flex items-center justify-end gap-1.5 cursor-pointer select-none hover:text-neutral-950">
                        <input
                          type="checkbox"
                          checked={etapasActivas[et.key]}
                          onChange={(e) =>
                            setEtapasActivas((prev) => ({ ...prev, [et.key]: e.target.checked }))
                          }
                          className="rounded accent-neutral-900"
                        />
                        <span className={etapasActivas[et.key] ? 'text-neutral-950' : 'line-through text-neutral-500'}>
                          {et.label}
                        </span>
                      </label>
                    </th>
                  ))}
                  <th className="px-3 py-2.5 text-right font-bold">Total Etapas</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-neutral-100 tabular-nums">
                {itemsObraReforma.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-3 py-4 text-neutral-600">
                      Sin rubros de Obra Nueva o Reforma cargados actualmente
                    </td>
                  </tr>
                ) : (
                  itemsObraReforma.map((it) => (
                    <tr key={it.id} className="hover:bg-neutral-50">
                      <td className="px-3 py-2.5 font-semibold text-neutral-900">{it.rubro?.nombre}</td>
                      <td className="px-2 py-2.5 text-right font-medium text-neutral-700">{fmtNum(it.sup)} m²</td>
                      <td className={`px-2 py-2.5 text-right font-medium ${etapasActivas.e1 ? 'text-neutral-900' : 'opacity-35'}`}>
                        {formatMoneda(it.calc.etapas.e1, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-600">({fmtPct(it.calc.etapas.p1)})</span>
                      </td>
                      <td className={`px-2 py-2.5 text-right font-medium ${etapasActivas.e2 ? 'text-neutral-900' : 'opacity-35'}`}>
                        {formatMoneda(it.calc.etapas.e2, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-600">({fmtPct(it.calc.etapas.p2)})</span>
                      </td>
                      <td className={`px-2 py-2.5 text-right font-medium ${etapasActivas.e3 ? 'text-neutral-900' : 'opacity-35'}`}>
                        {formatMoneda(it.calc.etapas.e3, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-600">({fmtPct(it.calc.etapas.p3)})</span>
                      </td>
                      <td className={`px-2 py-2.5 text-right font-medium ${etapasActivas.e4 ? 'text-neutral-900' : 'opacity-35'}`}>
                        {formatMoneda(it.calc.etapas.e4, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-600">({fmtPct(it.calc.etapas.p4)})</span>
                      </td>
                      <td className="px-3 py-2.5 text-right font-bold text-neutral-950">
                        {formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)}{' '}
                        <span className="text-[10px] font-semibold text-neutral-700">({fmtPct(it.calc.etapas.pctTotalObra)})</span>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              {itemsObraReforma.length > 0 && (
                <tfoot className="bg-neutral-100/80 font-bold text-neutral-950 border-t border-neutral-200 tabular-nums">
                  <tr>
                    <td className="px-3 py-2.5">Total de las etapas</td>
                    <td className="px-2 py-2.5 text-right">{fmtNum(totalesHonorarios.supObraTotal)} m²</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e1Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e2Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e3Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e4Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-3 py-2.5 text-right font-extrabold text-neutral-950">
                      {formatMoneda(
                        totalesHonorarios.e1Total +
                          totalesHonorarios.e2Total +
                          totalesHonorarios.e3Total +
                          totalesHonorarios.e4Total,
                        monedaPdf,
                        cotizaciones
                      )}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </section>

        {/* BLOQUE 4: GASTOS FIJOS COMPACTOS (7 MÓDULOS) + BOTÓN IMPRIMIR PDF */}
        <section className="bg-white rounded-xl border border-neutral-200 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)] space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <span className="text-[11px] font-bold uppercase tracking-[0.06em] text-neutral-800">
              Gastos Fijos{' '}
              <span className="font-normal text-neutral-600 normal-case">
                (solo los marcados salen en el PDF · tocá el ícono para configurar)
              </span>
            </span>
            <span className={`text-[11px] ${avisoRecomendadoFila ? 'text-neutral-950 font-semibold' : 'text-neutral-600'}`}>
              {avisoRecomendadoFila || (
                <>
                  Notas PDF: <strong className="text-neutral-900 font-semibold">{categoriasActivasTexto}</strong>
                </>
              )}
            </span>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-2 text-[11px]">
            {listaGastosCards.map((g) => {
              const { activo } = g;
              return (
                <div
                  key={g.key}
                  className={`flex items-center justify-between gap-1 px-2.5 py-2 rounded-lg border transition ${
                    activo
                      ? 'bg-neutral-950 text-white border-neutral-950'
                      : 'bg-neutral-50 text-neutral-800 border-neutral-300/80 hover:border-neutral-400'
                  }`}
                >
                  <label className="flex items-center gap-1.5 cursor-pointer min-w-0 flex-1">
                    <input
                      type="checkbox"
                      checked={activo}
                      onChange={(e) => marcarGastoCard(g.key, e.target.checked)}
                      className="rounded accent-neutral-700 shrink-0"
                    />
                    <div className="min-w-0 leading-tight">
                      <div className="font-semibold truncate">{g.num}. {g.label}</div>
                      <div className={`text-[10px] font-medium truncate tabular-nums mt-0.5 ${activo ? 'text-neutral-200' : 'text-neutral-600'}`}>
                        {fmtNum(Math.round(convertirDesdeUYU(g.monto, monedaPdf, cotizaciones)))}
                      </div>
                      {g.aclaracion && <div className="text-[10px] mt-0.5 text-neutral-300">{g.aclaracion}</div>}
                    </div>
                  </label>
                  <button
                    type="button"
                    onClick={() => abrirGasto(g.key)}
                    title={`Configurar ${g.label}`}
                    className={`p-1 rounded transition shrink-0 ${
                      activo
                        ? 'hover:bg-neutral-800 text-neutral-200'
                        : 'hover:bg-neutral-200 text-neutral-600 hover:text-neutral-950'
                    }`}
                  >
                    <SlidersHorizontal className="w-3.5 h-3.5" />
                  </button>
                </div>
              );
            })}
          </div>

          <div className="pt-3 border-t border-neutral-200 flex flex-wrap items-center justify-between gap-3">
            <div className="text-xs sm:text-sm text-neutral-700 tabular-nums">
              Gastos Fijos:{' '}
              <strong className="text-neutral-950 font-bold">
                {formatMoneda(montosGastosUYU.totalActivos, monedaPdf, cotizaciones)}
              </strong>
              <span className="text-neutral-300 mx-2.5">|</span>
              Total General:{' '}
              <strong className="text-neutral-950 font-extrabold">
                {formatMoneda(totalGeneralConGastosUYU, monedaPdf, cotizaciones)}
              </strong>
            </div>

            <button
              type="button"
              onClick={() => {
                setPestana('impresion');
                window.scrollTo(0, 0);
              }}
              className="px-5 py-2 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-semibold text-xs tracking-wide inline-flex items-center gap-2 transition"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>Ver impresión</span>
            </button>
          </div>
        </section>
              </>
            )}

            {activePropId && pestana === 'impresion' && (
              <section className="bg-white rounded-xl border border-neutral-200 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)] space-y-3 text-xs">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="text-neutral-700">
                    Se guarda como <strong className="text-neutral-950">{obtenerNombreArchivoPdf(false)}.pdf</strong>
                  </div>
                  <button
                    type="button"
                    onClick={ejecutarImpresionPdf}
                    className="px-5 py-2 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-semibold inline-flex items-center gap-2 transition"
                  >
                    <Printer className="w-4 h-4" />
                    <span>Imprimir o guardar PDF</span>
                  </button>
                </div>
                {!cliente.nombre.trim() && (
                  <div className="text-amber-900 bg-amber-50 border border-amber-300 rounded-lg px-3 py-2 font-semibold">
                    Falta el nombre del cliente.{' '}
                    <button type="button" onClick={() => setPestana('datos')} className="underline">
                      Completar en Datos de obra
                    </button>
                  </div>
                )}
                <p className="text-neutral-700">
                  Tocá un lápiz en la hoja para cambiar solo ese texto. Los lápices no salen en el PDF.
                </p>
              </section>
            )}
          </>
        )}
      </main>

      {/* ====================================================================
          HOJA DE IMPRESIÓN PDF PROFESIONAL
      ==================================================================== */}
      <div
        key={activePropId}
        className={`${
          pestana === 'impresion' && !isAdminSession ? 'block' : 'hidden'
        } print:block max-w-4xl mx-auto p-6 text-slate-900 bg-white text-xs shadow-lg mb-8 print:shadow-none print:mb-0`}
      >
        <div className="flex items-start justify-between border-b-2 border-slate-900 pb-4">
          <div>
            {estudio.logoUrl ? (
              <img src={estudio.logoUrl} alt="Logo" className="max-h-14 object-contain" />
            ) : (
              <div className="text-lg font-extrabold tracking-tight uppercase">
                {estudio.arquitectoFirma || 'Estudio de Arquitectura'}
                {tituloProfesional && ` | ${tituloProfesional}`}
              </div>
            )}
          </div>
          <div className="text-right space-y-0.5">
            {estudio.arquitectoFirma && (
              <div className="text-sm font-extrabold">
                {estudio.arquitectoFirma}
                {tituloProfesional && ` | ${tituloProfesional}`}
              </div>
            )}
            <div className="text-[11px] text-slate-600">
              Presupuesto N° <strong>{numeroPresupuesto}</strong> · Fecha: <strong>{fmtFecha(fechaPresupuesto)}</strong> · Moneda:{' '}
              <strong>{monedaPdf === 'UYU' ? '$ UYU' : monedaPdf === 'UI' ? 'U.I.' : 'USD'}</strong>
            </div>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-2 py-3 border-b border-slate-300 text-[11px]">
          <div>
            <div><strong>CLIENTE:</strong> {cliente.nombre || '—'}</div>
            <div><strong>UBICACIÓN:</strong> {cliente.ubicacion || '—'}</div>
            {botonIr('datos', 'Cambiar en Datos de obra')}
          </div>
          <div className="text-right">
            <div>
              <strong>PADRÓN:</strong> {cliente.padron || '—'} · <strong>U.I.:</strong> $ {fmtNum(cotizaciones.ui, 4)}
              {fechaUI && ` (${fmtFecha(fechaUI)})`} |{' '}
              <strong>USD BROU:</strong> $ {fmtNum(cotizaciones.usdBrou, 2)}
            </div>
            {totalesHonorarios.montoEstimadoObraUSD > 0 && (
              <div>
                <strong>COSTO ESTIMADO DE OBRA:</strong> USD{' '}
                {totalesHonorarios.montoEstimadoObraUSD.toLocaleString('es-UY', { minimumFractionDigits: 2 })}
              </div>
            )}
          </div>
        </div>

        <div className="mt-4">
          <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase text-[11px] flex items-center justify-between gap-3">
            1. Detalle de Rubros Cotizados
            {botonIr('presupuesto', 'Cambiar en Presupuesto')}
          </div>
          <table className="w-full border-collapse mt-1">
            <thead>
              <tr className="border-b border-slate-400 text-[10px] uppercase text-slate-600">
                <th className="py-1.5 text-left">Rubro</th>
                <th className="py-1.5 text-right w-24">Superficie</th>
                <th className="py-1.5 text-center w-40">Criterio</th>
                <th className="py-1.5 text-right w-32">Sub Total</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {itemsCalculados.map((it) => (
                <tr key={it.id} className="align-top break-inside-avoid">
                  <td className="py-1.5 pr-3">
                    <div className="font-semibold uppercase">{it.rubro?.nombre}</div>
                    <TextoEditable
                      etiqueta={`detalle de ${it.rubro?.nombre}`}
                      valor={it.detalleFinal}
                      recomendado={it.rubro?.detalle}
                      onGuardar={(nuevo) => cambiarDetalleItem(it.id, nuevo)}
                      className="text-[10.5px] leading-snug text-slate-600"
                    />
                    {itemsObraReforma.includes(it) && (
                      <div className="text-[10.5px] leading-snug text-slate-800 mt-0.5">
                        {ETAPAS.filter((e) => etapasActivas[e.activa] && etapasDeRubro(it.rubro)[e.k] > 0)
                          .map((e) => `${e.corto} (${fmtPctCorto(etapasDeRubro(it.rubro)[e.k])})`)
                          .join(' · ')}
                      </div>
                    )}
                  </td>
                  <td className="py-1.5 text-right">{it.sup ? `${Number(it.sup).toLocaleString('es-UY')} m²` : '—'}</td>
                  <td className="py-1.5 text-center text-[10px] text-slate-600">
                    {it.calc.criterioTexto}
                    {it.calc.descM2 > 0.01 ? ` (desc/m²: ${fmtPct(it.calc.descM2)})` : ''}
                    {Number(it.descExtra) > 0.01 ? ` (desc/extra: ${fmtPct(limitarPct(it.descExtra))})` : ''}
                  </td>
                  <td className="py-1.5 text-right font-bold">
                    {formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)}
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot className="border-t-2 border-slate-800">
              <tr>
                <td colSpan={3} className="pt-2 pb-1 text-right font-bold">SUBTOTAL HONORARIOS COTIZADOS:</td>
                <td className="pt-2 pb-1 text-right font-bold">
                  {formatMoneda(totalesHonorarios.subtotalUYU, monedaPdf, cotizaciones)}
                </td>
              </tr>
              <tr>
                <td colSpan={3} className="py-1 text-right font-bold">I.V.A. ({fmtPct(ivaPct)}):</td>
                <td className="py-1 text-right font-bold">
                  {formatMoneda(totalesHonorarios.ivaUYU, monedaPdf, cotizaciones)}
                </td>
              </tr>
              <tr className="border-t border-slate-400 text-sm">
                <td colSpan={3} className="py-2 text-right font-extrabold">TOTAL HONORARIOS CON IVA INCLUIDO:</td>
                <td className="py-2 text-right font-extrabold whitespace-nowrap pl-3">
                  {formatMoneda(totalesHonorarios.totalConIvaUYU, monedaPdf, cotizaciones)}
                </td>
              </tr>
            </tfoot>
          </table>
        </div>

        {hayEtapas && (
          <div className="mt-4">
            <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase text-[11px] flex items-center justify-between gap-3">
              2. Desglose por Etapas (Obra / Reforma)
              {botonIr('presupuesto', 'Cambiar en Presupuesto')}
            </div>
            <table className="w-full border-collapse mt-1">
              <thead>
                <tr className="border-b border-slate-400 text-[10px] uppercase text-slate-600">
                  <th className="py-1.5 text-left">Etapa</th>
                  <th className="py-1.5 text-center w-24">Estado</th>
                  <th className="py-1.5 text-right w-32">Monto Etapa (Sin IVA)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {ETAPAS.map((e, i) => {
                  const { corresponde, comun, porRubro } = repartoEtapas[e.k];
                  return (
                    <tr key={e.k} className="align-top">
                      <td className="py-1">
                        Etapa {i + 1}: {e.nombre}
                        {corresponde && comun && <strong> ({comun})</strong>}
                        {corresponde && !comun && <div className="text-[10px] text-slate-600">{porRubro}</div>}
                      </td>
                      <td className="py-1 text-center">
                        {!corresponde ? 'No corresponde' : etapasActivas[e.activa] ? 'Cotizada' : 'No incluida'}
                      </td>
                      <td className="py-1 text-right font-semibold">
                        {formatMoneda(totalesHonorarios[e.total], monedaPdf, cotizaciones)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}

        {hayGastos && (
          <div className="mt-4">
            <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase text-[11px] flex items-center justify-between gap-3">
              <span>{numSeccionGastos}. Gastos Fijos y Tasas Estimadas ante Organismos</span>
              {botonIr('presupuesto', 'Cambiar en Presupuesto')}
            </div>
            <table className="w-full border-collapse mt-1">
              <tbody className="divide-y divide-slate-200">
                {lineasGastosPdf.map((g) => (
                  <tr key={g.key}>
                    <td className="py-1 font-semibold">
                      {g.num}. {g.labelPdf || g.label}
                      {g.key === 'comercialCanelones' && (
                        <div className="font-normal text-[10.5px] leading-snug text-slate-600">
                          {montosGastosUYU.comercialCanelones.lineas.map(([nombre]) => nombre).join(' · ')}
                        </div>
                      )}
                      {g.key === 'asesores' && detalleAsesoresPdf.length > 0 && (
                        <span className="font-normal text-slate-600 ml-1.5">
                          — {detalleAsesoresPdf.join(' · ')}
                        </span>
                      )}
                    </td>
                    <td className="py-1 text-right font-bold">
                      {formatMoneda(g.monto, monedaPdf, cotizaciones)}
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot className="border-t-2 border-slate-800">
                <tr>
                  <td className="py-1.5 text-right font-extrabold">TOTAL GASTOS FIJOS:</td>
                  <td className="py-1.5 text-right font-extrabold whitespace-nowrap pl-3">
                    {formatMoneda(montosGastosUYU.totalActivos, monedaPdf, cotizaciones)}
                  </td>
                </tr>
                <tr className="text-sm">
                  <td className="py-1.5 text-right font-extrabold">TOTAL GENERAL (HONORARIOS + GASTOS):</td>
                  <td className="py-1.5 text-right font-extrabold whitespace-nowrap pl-3">
                    {formatMoneda(totalGeneralConGastosUYU, monedaPdf, cotizaciones)}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        <div className="mt-4 space-y-2 text-[11px] leading-relaxed">
          <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase">
            {numSeccionNotas}. Forma de Pago, Descripción de Proyecto, Etapas y Notas de la Gestión
          </div>
          <div className="space-y-1.5">
            {textoSeccion4Personalizado.trim() ? (
              // Presupuestos de antes, con toda la sección escrita a mano en un solo texto
              <TextoEditable
                etiqueta="todo el texto de esta sección"
                valor={textoSeccion4Personalizado}
                recomendado=""
                onGuardar={(nuevo) => setTextoSeccion4Personalizado(nuevo ?? '')}
                className="text-slate-700"
              >
                {textoSeccion4Personalizado.split(/\r?\n/).map((linea, idx) => {
                  const t = linea.trim();
                  if (!t) return null;
                  return t.startsWith('[') && t.endsWith(']') ? (
                    <div key={idx} className={CLASE_TITULO_NOTAS}>
                      {t.slice(1, -1)}
                    </div>
                  ) : (
                    <div key={idx} className={`mt-1.5 ${t.toUpperCase().includes('IMPORTANTE:') ? 'font-bold text-slate-900' : ''}`}>
                      {t}
                    </div>
                  );
                })}
              </TextoEditable>
            ) : (
              bloquesNotas.map((bloque) => {
                const vacio = bloque.lineas.every((l) => !l.fijo && !(segmentos[l.id] ?? l.texto));
                return (
                  <div key={bloque.lineas[0].id} className={`space-y-1.5 ${vacio ? 'print:hidden' : ''}`}>
                    <div className={CLASE_TITULO_NOTAS}>
                      {bloque.titulo}
                      {bloque.tiempo && (
                        <>
                          <span className={segmentos[bloque.tiempo.id] === '' ? 'print:hidden' : ''}> · Tiempo estimado: </span>
                          {segmentoEditable(bloque.tiempo, bloque.tiempo.nombre, { enLinea: true })}
                        </>
                      )}
                    </div>
                    {bloque.aclaracion && <div className="text-slate-700">{bloque.aclaracion}</div>}
                    {bloque.lineas.map((l) =>
                      segmentoEditable(l, bloque.nombre || bloque.titulo, {
                        className: (segmentos[l.id] ?? l.texto).toUpperCase().includes('IMPORTANTE:')
                          ? 'font-bold text-slate-900'
                          : 'text-slate-700'
                      })
                    )}
                  </div>
                );
              })
            )}
          </div>
        </div>

        <div className="mt-12 flex justify-end">
          <div className="w-60 border-t border-slate-700 pt-1.5 text-center">
            <div className="font-extrabold text-slate-900">
              {estudio.arquitectoFirma || 'Estudio de Arquitectura'}
            </div>
            {tituloProfesional && (
              <div className="text-[10px] text-slate-600">{tituloProfesional}</div>
            )}
          </div>
        </div>
      </div>

      {/* ====================================================================
          MODALES DE CONFIGURACIÓN DE LOS 7 GASTOS FIJOS
      ==================================================================== */}
      {modalGastoActivo && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-2xl w-full overflow-hidden shadow-2xl border border-slate-200 max-h-[90vh] flex flex-col">
            <div className="bg-slate-900 text-white px-5 py-3.5 flex items-center justify-between">
              <h3 className="font-extrabold text-sm uppercase">
                {modalGastoActivo === 'municipal' &&
                  (conHabilitaciones ? '1. Gastos Municipales de Canelones' : '1. Liquidación Automática de Permisos por Intendencia')}
                {modalGastoActivo === 'bomberos' && '2. Liquidación de Tasas de Bomberos (DNB) en U.I. + Capacitaciones'}
                {modalGastoActivo === 'bps' && '3. Configurar Gastos BPS (Gestoría y Jornales)'}
                {modalGastoActivo === 'planos' && '4. Configurar Impresión de Planos y Copias'}
                {modalGastoActivo === 'timbres' && '5. Configurar Timbres Profesionales'}
                {modalGastoActivo === 'viaticos' && '6. Configurar Viáticos de Obra / Relevamiento'}
                {modalGastoActivo === 'asesores' && '7. Configurar Honorarios de Asesores Técnicos'}
              </h3>
              <button type="button" onClick={() => setModalGastoActivo(null)} className="p-1 hover:bg-slate-800 rounded">
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-5 space-y-4 text-xs overflow-y-auto">
              {modalGastoActivo === 'municipal' && conHabilitaciones && (
                <>
                  <div role="tablist" className="grid grid-cols-2 gap-1 p-1 rounded-xl bg-slate-100">
                    {[
                      ['municipal', 'Permiso y regularización'],
                      ['comercialCanelones', 'Habilitaciones']
                    ].map(([key, titulo]) => (
                      <button
                        key={key}
                        type="button"
                        role="tab"
                        aria-selected={parteVisible === key}
                        onClick={() => setParteMunicipal(key)}
                        className={`px-3 py-2 rounded-lg font-bold inline-flex items-center justify-center gap-1.5 ${
                          parteVisible === key ? 'bg-slate-900 text-white' : 'text-slate-700 hover:bg-slate-200'
                        }`}
                      >
                        {gastos[key].activo && <CheckCircle2 className="w-3.5 h-3.5" />}
                        {titulo}
                      </button>
                    ))}
                  </div>
                  <label className="flex items-center gap-2 font-bold cursor-pointer">
                    <input
                      type="checkbox"
                      checked={gastos[parteVisible].activo}
                      onChange={(e) => incluirGasto(parteVisible, e.target.checked)}
                    />
                    Incluir en el presupuesto
                  </label>
                </>
              )}
              {modalGastoActivo === 'municipal' && parteVisible === 'municipal' && (
                // Cambiar un dato de una pestaña la incluye en el presupuesto
                <div className="space-y-4" onChange={() => conHabilitaciones && incluirGasto('municipal', true)}>
                  <div className="flex flex-wrap items-center gap-3 p-3 bg-slate-50 rounded-xl border">
                    <span className="font-bold text-slate-700">INTENDENCIA:</span>
                    {['CANELONES', 'MONTEVIDEO', 'MALDONADO', 'COLONIA'].map((intd) => (
                      <label key={intd} className="inline-flex items-center gap-1.5 font-bold cursor-pointer">
                        <input
                          type="radio"
                          checked={gastos.municipal.intendencia === intd}
                          onChange={() =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, intendencia: intd, toleranciaIdx: 0 }
                            }))
                          }
                        />
                        {intd}
                      </label>
                    ))}
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Superficie Obra Nueva / Reforma (m²):</span>
                      <input
                        type="number"
                        value={gastos.municipal.supObra}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, supObra: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Superficie a Regularizar sin permiso (m²):</span>
                      <input
                        type="number"
                        value={gastos.municipal.supRegu}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, supRegu: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Superficie Demolición / Galpones (m²):</span>
                      <input
                        type="number"
                        value={gastos.municipal.supDemol}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, supDemol: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Destino del Inmueble:</span>
                      <select
                        value={gastos.municipal.destino}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, destino: e.target.value } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                      >
                        <option value="VIVIENDA">VIVIENDA</option>
                        <option value="COMERCIO / INDUSTRIA">COMERCIO / INDUSTRIA</option>
                        <option value="DEPOSITO / GALPON">DEPÓSITO / GALPÓN</option>
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Categoría Constructiva:</span>
                      <select
                        value={gastos.municipal.categoria}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, categoria: e.target.value } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                      >
                        <option value="MODESTA">MODESTA</option>
                        <option value="ECONOMICA">ECONÓMICA</option>
                        <option value="MEDIANA">MEDIANA</option>
                        <option value="CONFORTABLE">CONFORTABLE</option>
                      </select>
                    </label>
                    <div className="flex items-end gap-3">
                      <label className="flex-1 space-y-1">
                        <span className="font-bold text-slate-700">
                          {gastos.municipal.intendencia === 'MALDONADO'
                            ? 'Aberturas a cambiar:'
                            : 'Baños y Cocinas:'}
                        </span>
                        <input
                          type="number"
                          value={gastos.municipal.banosCocinas}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, banosCocinas: parseNum(e.target.value) }
                            }))
                          }
                          className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                        />
                      </label>
                      <label className="inline-flex items-center gap-1.5 pb-2 font-bold cursor-pointer">
                        <input
                          type="checkbox"
                          checked={gastos.municipal.opcionEspecial}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, opcionEspecial: e.target.checked }
                            }))
                          }
                        />
                        {gastos.municipal.intendencia === 'COLONIA' ? 'Amnistía Art. 125' : 'Régimen PH'}
                      </label>
                    </div>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">
                        {gastos.municipal.intendencia === 'MONTEVIDEO'
                          ? 'Aleros / Cobertizos (m²):'
                          : gastos.municipal.intendencia === 'MALDONADO'
                          ? 'Cambio de Techos (m²):'
                          : 'Otros m² adicionales:'}
                      </span>
                      <input
                        type="number"
                        value={gastos.municipal.otrosM2}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            municipal: { ...p.municipal, otrosM2: parseNum(e.target.value) }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    {gastos.municipal.intendencia === 'MONTEVIDEO' && (
                      <label className="space-y-1">
                        <span className="font-bold text-slate-700">Antigüedad Regularización (MVD):</span>
                        <select
                          value={gastos.municipal.antiguedadMvd}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, antiguedadMvd: parseNum(e.target.value) || 1 }
                            }))
                          }
                          className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                        >
                          <option value={1}>2006 en adelante (100%)</option>
                          <option value={0.9}>2000 - 2005 (90%)</option>
                          <option value={0.75}>1995 - 1999 (75%)</option>
                          <option value={0.6}>1991 - 1994 (60%)</option>
                          <option value={0.35}>1986 - 1990 (35%)</option>
                          <option value={0.3}>1982 - 1985 (30%)</option>
                          <option value={0.15}>Hasta 1981 (15%)</option>
                        </select>
                      </label>
                    )}
                    {(gastos.municipal.intendencia === 'CANELONES' ||
                      gastos.municipal.intendencia === 'MONTEVIDEO') && (
                      <label className="space-y-1 sm:col-span-2">
                        <span className="font-bold text-slate-700">Resolución de Tolerancia:</span>
                        <select
                          value={gastos.municipal.toleranciaIdx}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, toleranciaIdx: Number(e.target.value) || 0 }
                            }))
                          }
                          className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                        >
                          {gastos.municipal.intendencia === 'CANELONES' ? (
                            <>
                              <option value={0}>Sin Tolerancia (0 U.R.)</option>
                              <option value={1}>1. Resuelta por DGGTVAU (4 U.R.)</option>
                              <option value={2}>2. Considerada por Intendente (8 U.R.)</option>
                              <option value={3}>3. Legislativo Departamental (12 U.R.)</option>
                            </>
                          ) : (
                            <>
                              <option value={0}>Sin Tolerancia (0 U.I.)</option>
                              <option value={1}>1. Director de Servicio (4.684 U.I.)</option>
                              <option value={2}>2. Director de División (9.369 U.I.)</option>
                              <option value={3}>3. Director de Departamento (14.052 U.I.)</option>
                              <option value={4}>4. Intendente (18.737 U.I.)</option>
                            </>
                          )}
                        </select>
                      </label>
                    )}
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border space-y-1">
                    <div className="text-[11px] text-slate-600">{montosGastosUYU.municipalDetalle}</div>
                    <div className="text-sm font-extrabold text-slate-900">
                      COSTO MUNICIPAL ({gastos.municipal.intendencia}): ${' '}
                      {montosGastosUYU.municipal.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                    </div>
                  </div>
                </div>
              )}

              {modalGastoActivo === 'bomberos' && (
                <>
                  <div className="flex flex-wrap gap-4 p-3 bg-slate-50 rounded-xl border font-bold">
                    <label className="inline-flex items-center gap-1.5 cursor-pointer">
                      <input
                        type="radio"
                        checked={gastos.bomberos.destino === 'NO_RESIDENCIAL'}
                        onChange={() =>
                          setGastos((p) => ({ ...p, bomberos: { ...p.bomberos, destino: 'NO_RESIDENCIAL' } }))
                        }
                      />
                      USO NO RESIDENCIAL (Comercio / Industria)
                    </label>
                    <label className="inline-flex items-center gap-1.5 cursor-pointer">
                      <input
                        type="radio"
                        checked={gastos.bomberos.destino === 'RESIDENCIAL'}
                        onChange={() =>
                          setGastos((p) => ({ ...p, bomberos: { ...p.bomberos, destino: 'RESIDENCIAL' } }))
                        }
                      />
                      USO RESIDENCIAL (Vivienda Colectiva)
                    </label>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Superficie Local / Edificio (m²):</span>
                      <input
                        type="number"
                        value={gastos.bomberos.superficie}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, superficie: parseNum(e.target.value) }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Altura de Edificación (Tramo H):</span>
                      <select
                        value={gastos.bomberos.tramoAlturaIdx}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, tramoAlturaIdx: Number(e.target.value) || 0 }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white"
                      >
                        <option value={0}>1. Altura H &lt;= 6 m (PTC Res. 2.123,2 UI / No Res. s/Área)</option>
                        <option value={1}>2. Altura 6 m &lt; H &lt;= 12 m (PT Res. 2.654,0 UI)</option>
                        <option value={2}>3. Altura 12 m &lt; H &lt;= 23 m (PT 3.981,0 UI)</option>
                        <option value={3}>4. Altura H &gt; 23 m (PT 5.307,9 UI)</option>
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Tasa Adicional Estudio de Excepción:</span>
                      <select
                        value={gastos.bomberos.excepcionIdx}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, excepcionIdx: Number(e.target.value) || 0 }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white"
                      >
                        <option value={0}>Sin Estudio de Excepción (0 U.I.)</option>
                        <option value={1}>1. Excepción 6 m &lt; H &lt;= 12 m (265,4 U.I.)</option>
                        <option value={2}>2. Excepción 12 m &lt; H &lt;= 23 m (796,2 U.I.)</option>
                        <option value={3}>3. Excepción Altura H &gt; 23 m (1.592,4 U.I.)</option>
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Personas a Capacitar (1 U.R. c/u):</span>
                      <input
                        type="number"
                        value={gastos.bomberos.personasCapacitar}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, personasCapacitar: parseNum(e.target.value) }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5"
                      />
                    </label>
                    <label className="inline-flex items-center gap-2 font-bold cursor-pointer sm:col-span-2">
                      <input
                        type="checkbox"
                        checked={gastos.bomberos.incluirCopiaPlanos}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, incluirCopiaPlanos: e.target.checked }
                          }))
                        }
                      />
                      Incluir Copia de Planos (265,4 U.I.)
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border space-y-1">
                    <div className="text-[11px] text-slate-600">{montosGastosUYU.bomberosDetalle}</div>
                    <div className="text-sm font-extrabold text-slate-900">
                      COSTO TOTAL BOMBEROS ($ UYU): ${' '}
                      {montosGastosUYU.bomberos.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                    </div>
                  </div>
                </>
              )}

              {modalGastoActivo === 'bps' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Meses de Gestoría ante BPS ($ 8.500/mes):</span>
                      <input
                        type="number"
                        value={gastos.bps.mesesGestoria}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, bps: { ...p.bps, mesesGestoria: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Jornales Estimados:</span>
                      <input
                        type="number"
                        value={gastos.bps.jornalesEstimados}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, bps: { ...p.bps, jornalesEstimados: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Valor por Jornal Estimado ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.bps.valorJornal}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, bps: { ...p.bps, valorJornal: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.bps.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'planos' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Láminas en Papel:</span>
                      <input
                        type="number"
                        value={gastos.planos.laminas}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, planos: { ...p.planos, laminas: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Precio Unitario por Lámina ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.planos.precioLamina}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, planos: { ...p.planos, precioLamina: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Costo Adicional por Calco / Escaneo ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.planos.calcoEscaneo}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, planos: { ...p.planos, calcoEscaneo: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.planos.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'timbres' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Timbres Profesionales:</span>
                      <input
                        type="number"
                        value={gastos.timbres.cantidad}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, timbres: { ...p.timbres, cantidad: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Valor Unitario del Timbre ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.timbres.valorUnitario}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, timbres: { ...p.timbres, valorUnitario: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Timbres Extra / Reposición ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.timbres.extra}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, timbres: { ...p.timbres, extra: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.timbres.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'viaticos' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Visitas / Viajes:</span>
                      <input
                        type="number"
                        value={gastos.viaticos.visitas}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, viaticos: { ...p.viaticos, visitas: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Kilómetros por Viaje (a $ 5/km):</span>
                      <input
                        type="number"
                        value={gastos.viaticos.kmPorViaje}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, viaticos: { ...p.viaticos, kmPorViaje: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Costo de Peajes por Viaje ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.viaticos.peajesPorViaje}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, viaticos: { ...p.viaticos, peajesPorViaje: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.viaticos.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'asesores' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Asesor Ingeniero Hidráulico ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.asesores.hidraulico}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, asesores: { ...p.asesores, hidraulico: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Asesor Estudio de Tránsito ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.asesores.transito}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, asesores: { ...p.asesores, transito: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Asesor Cálculo de Estructura ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.asesores.estructura}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, asesores: { ...p.asesores, estructura: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.asesores.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'municipal' && parteVisible === 'comercialCanelones' && (
                <div className="space-y-3" onChange={() => incluirGasto('comercialCanelones', true)}>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Superficie del local (m²):</span>
                      <input
                        type="number"
                        min="0"
                        value={gastos.comercialCanelones.superficie}
                        onChange={(e) => cambiarComercialCanelones({ superficie: parseNum(e.target.value) })}
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Tipo de habilitación:</span>
                      <select
                        value={montosGastosUYU.comercialCanelones.esTipoB ? 'B' : 'A'}
                        onChange={(e) => cambiarComercialCanelones({ tipo: e.target.value })}
                        className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                      >
                        <option value="A" disabled={parseNum(gastos.comercialCanelones.superficie) > 300}>
                          Tipo A (hasta 300 m²)
                        </option>
                        <option value="B">Tipo B (lleva certificado urbanístico)</option>
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Categoría:</span>
                      <select
                        value={montosGastosUYU.comercialCanelones.categoria}
                        onChange={(e) => cambiarComercialCanelones({ categoria: Number(e.target.value) })}
                        className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                      >
                        {montosGastosUYU.comercialCanelones.categorias.map((c) => (
                          <option key={c} value={c}>
                            Categoría {CATEGORIAS_HABILITACION[c].nombre} ({CATEGORIAS_HABILITACION[c].ur} UR)
                          </option>
                        ))}
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Manipulación de alimentos, curso presencial (personas, 1 UR c/u):</span>
                      <input
                        type="number"
                        min="0"
                        value={gastos.comercialCanelones.personasCurso}
                        onChange={(e) => cambiarComercialCanelones({ personasCurso: parseNum(e.target.value) })}
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Manipulación de alimentos, prueba con curso por el portal (personas, 0,50 UR c/u):</span>
                      <input
                        type="number"
                        min="0"
                        value={gastos.comercialCanelones.personasPrueba}
                        onChange={(e) => cambiarComercialCanelones({ personasPrueba: parseNum(e.target.value) })}
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="flex items-center gap-2 font-bold cursor-pointer">
                      <input
                        type="checkbox"
                        checked={gastos.comercialCanelones.inscripcionBromatologica}
                        onChange={(e) => cambiarComercialCanelones({ inscripcionBromatologica: e.target.checked })}
                      />
                      Vende alimentos y se inscribe por primera vez (1 UR)
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border space-y-1">
                    {montosGastosUYU.comercialCanelones.lineas.map(([nombre, monto]) => (
                      <div key={nombre} className="flex justify-between gap-3 text-[11px] text-slate-700">
                        <span>{nombre}</span>
                        <span className="tabular-nums">$ {fmtNum(monto, 2)}</span>
                      </div>
                    ))}
                    <div className="flex justify-between gap-3 text-sm font-extrabold text-slate-900">
                      <span>TOTAL ($ UYU):</span>
                      <span className="tabular-nums">$ {fmtNum(montosGastosUYU.comercialCanelones.total, 2)}</span>
                    </div>
                  </div>
                  <p className="text-slate-600">
                    Costos en UR de la Intendencia de Canelones, pasados a pesos con la U.R. vigente ($ {fmtNum(cotizaciones.ur, 2)}). Bomberos y
                    timbres se marcan en sus propios gastos fijos.
                  </p>
                </div>
              )}
            </div>

            <div className="px-5 py-3 bg-slate-50 border-t flex justify-end gap-2 text-xs">
              <button
                type="button"
                onClick={() => setModalGastoActivo(null)}
                className="px-4 py-2 rounded-xl border border-slate-300 bg-white font-bold text-slate-700"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={() => {
                  if (modalGastoActivo !== 'municipal') incluirGasto(modalGastoActivo, true);
                  else if (!conHabilitaciones || !partesIncluidas.length) incluirGasto(parteVisible, true);
                  setModalGastoActivo(null);
                  mostrarToast('Gasto fijo guardado y activado en el presupuesto');
                }}
                className="px-5 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white font-extrabold"
              >
                GUARDAR Y APLICAR GASTO
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL EDITAR SUPERFICIE (M2) Y DESCUENTO EXTRA DE UN RENGLÓN */}
      {modalEditarItem && (
        <div className="fixed inset-0 z-50 bg-neutral-950/50 backdrop-blur-[2px] flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-md w-full max-h-[90vh] overflow-y-auto p-6 space-y-4 shadow-2xl border border-neutral-200 text-xs">
            <div className="flex items-center justify-between border-b border-neutral-100 pb-3">
              <div>
                <div className="text-[10px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                  Editar Renglón
                </div>
                <h3 className="font-semibold text-sm text-neutral-950 mt-0.5">{modalEditarItem.nombre}</h3>
              </div>
              <button
                type="button"
                onClick={() => setModalEditarItem(null)}
                className="p-1 text-neutral-400 hover:text-neutral-900 rounded-lg transition"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="space-y-3">
              <div className="space-y-1">
                <span className="font-medium text-neutral-600 block">Superficie del Rubro</span>
                <NumericInput
                  value={modalEditarItem.sup}
                  decimals={0}
                  unit="m²"
                  onChange={(val) => setModalEditarItem((p) => ({ ...p, sup: val }))}
                />
              </div>
              <div className="space-y-1">
                <span className="font-medium text-neutral-600 block">Descuento Extra</span>
                <NumericInput
                  value={modalEditarItem.descExtra}
                  decimals={1}
                  unit="%"
                  onChange={(val) => setModalEditarItem((p) => ({ ...p, descExtra: val === '' ? '' : limitarPct(val) }))}
                />
              </div>
              <div className="p-3 rounded-lg bg-neutral-50 border border-neutral-200/70 text-neutral-500 tabular-nums">
                Descuento automático por escala ({fmtNum(parseNum(modalEditarItem.sup))} m²):{' '}
                <strong className="text-neutral-900 font-semibold">
                  {fmtPct(calcularDescuentoAutomaticoM2(parseNum(modalEditarItem.sup)))}
                </strong>
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-3 border-t border-neutral-100">
              <button
                type="button"
                onClick={() => setModalEditarItem(null)}
                className="px-3.5 py-1.5 rounded-lg border border-neutral-200 text-neutral-600 hover:bg-neutral-50 font-medium transition"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={() => {
                  setItemsCotizados((prev) =>
                    prev.map((x) =>
                      x.id === modalEditarItem.id
                        ? { ...x, sup: parseNum(modalEditarItem.sup), descExtra: limitarPct(modalEditarItem.descExtra) }
                        : x
                    )
                  );
                  setModalEditarItem(null);
                  mostrarToast('Renglón actualizado');
                }}
                className="px-4 py-1.5 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-medium transition"
              >
                Aplicar Cambios
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL EDITAR RUBRO EN MATRIZ (MINIMALISTA · UNIDADES JUNTO AL NÚMERO · SEPARADOR DE MILES · 00,0%) */}
      {modalEditarRubroMatriz && (
        <div className="fixed inset-0 z-50 bg-neutral-950/50 backdrop-blur-[2px] flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-xl w-full max-h-[90vh] flex flex-col overflow-hidden shadow-2xl border border-neutral-200 text-xs">
            <div className="flex items-start justify-between border-b border-neutral-200 px-6 py-4 shrink-0">
              <div>
                <div className="text-[10px] font-bold uppercase tracking-[0.06em] text-neutral-600">
                  Editar Rubro
                </div>
                <h3 className="font-bold text-base text-neutral-950 mt-0.5 capitalize">
                  {modalEditarRubroMatriz.nombre}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setModalEditarRubroMatriz(null)}
                className="p-1 text-neutral-600 hover:text-neutral-950 rounded-lg transition"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-6 space-y-4 overflow-y-auto flex-1">
              {isAdminSession && (
                <div className="grid grid-cols-1 sm:grid-cols-12 gap-3 pb-3 border-b border-neutral-200">
                  <label className="sm:col-span-7 space-y-1">
                    <span className="text-[11px] font-semibold text-neutral-800 block">Nombre del Rubro</span>
                    <input
                      value={modalEditarRubroMatriz.nombre}
                      onChange={(e) =>
                        setModalEditarRubroMatriz((p) => ({ ...p, nombre: e.target.value }))
                      }
                      className="w-full rounded-lg border border-neutral-300 px-3 py-1.5 font-semibold text-neutral-950 focus:outline-none focus:border-neutral-900"
                    />
                  </label>
                  <label className="sm:col-span-5 space-y-1">
                    <span className="text-[11px] font-semibold text-neutral-800 block">Categoría</span>
                    <select
                      value={modalEditarRubroMatriz.categoria || 'TRAMITE'}
                      onChange={(e) => {
                        const cat = e.target.value;
                        const esOb = cat === 'OBRA' || cat === 'REFORMA';
                        setModalEditarRubroMatriz((p) => ({
                          ...p,
                          categoria: cat,
                          esObra: esOb
                        }));
                      }}
                      className="w-full rounded-lg border border-neutral-300 px-3 py-1.5 bg-white font-semibold text-neutral-900"
                    >
                      <option value="TRAMITE">Trámite</option>
                      <option value="REGULARIZACION">Regularización</option>
                      <option value="HABILITACION BOMBEROS">Habilitación Bomberos</option>
                      <option value="HABILITACION FUNCIONAMIENTO">Habilitación Funcionamiento</option>
                      <option value="OBRA">Obra Nueva</option>
                      <option value="REFORMA">Reforma</option>
                    </select>
                  </label>
                  <label className="sm:col-span-12 space-y-1">
                    <span className="text-[11px] font-semibold text-neutral-800 block">
                      Detalle para la hoja impresa
                    </span>
                    <textarea
                      rows={3}
                      value={modalEditarRubroMatriz.detalle}
                      onChange={(e) => setModalEditarRubroMatriz((p) => ({ ...p, detalle: e.target.value }))}
                      className="w-full rounded-lg border border-neutral-300 px-3 py-1.5 text-neutral-950 focus:outline-none focus:border-neutral-900"
                    />
                  </label>
                </div>
              )}

              {/* Fila: Honorario Mínimo */}
              <div className="grid grid-cols-12 gap-4 items-center">
                <div className="col-span-7 space-y-1">
                  <span className="text-[11px] font-semibold text-neutral-800 block">Honorario Mínimo</span>
                  <NumericInput
                    value={modalEditarRubroMatriz.minUI}
                    decimals={0}
                    unit="U.I."
                    onChange={(val) =>
                      setModalEditarRubroMatriz((p) => ({ ...p, minUI: val }))
                    }
                    className="!py-2"
                    inputClassName="text-sm !font-bold"
                  />
                  <div className="text-[11px] text-neutral-600 text-right tabular-nums pr-1">
                    Equiv. $ UYU {fmtNum(Math.round(parseNum(modalEditarRubroMatriz.minUI) * cotizaciones.ui))}
                  </div>
                </div>
                <div className="col-span-5 bg-neutral-50 border border-neutral-200 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                  <div className="text-[9px] font-bold uppercase tracking-[0.06em] text-neutral-600">
                    Recomendado
                  </div>
                  <div className="text-sm font-bold text-neutral-950 mt-0.5">
                    {fmtNum(modalEditarRubroMatriz.oficialRef?.minUI ?? 0)}{' '}
                    <span className="text-[11px] font-semibold text-neutral-700">U.I.</span>
                  </div>
                  <div className="text-[10px] text-neutral-600">
                    $ UYU {fmtNum(Math.round((modalEditarRubroMatriz.oficialRef?.minUI ?? 0) * cotizaciones.ui))}
                  </div>
                </div>
              </div>

              {!modalEditarRubroMatriz.esObra ? (
                /* Fila: Unitario por m² */
                <div className="grid grid-cols-12 gap-4 items-center pt-3.5 border-t border-neutral-200">
                  <div className="col-span-7 space-y-1">
                    <span className="text-[11px] font-semibold text-neutral-800 block">Unitario por m²</span>
                    <NumericInput
                      value={modalEditarRubroMatriz.unitUI}
                      decimals={1}
                      unit="U.I./m²"
                      onChange={(val) =>
                        setModalEditarRubroMatriz((p) => ({ ...p, unitUI: val }))
                      }
                      className="!py-2"
                      inputClassName="text-sm !font-bold"
                    />
                    <div className="text-[11px] text-neutral-600 text-right tabular-nums pr-1">
                      Equiv. $ UYU {fmtNum(parseNum(modalEditarRubroMatriz.unitUI) * cotizaciones.ui, 2)}/m²
                    </div>
                  </div>
                  <div className="col-span-5 bg-neutral-50 border border-neutral-200 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                    <div className="text-[9px] font-bold uppercase tracking-[0.06em] text-neutral-600">
                      Recomendado
                    </div>
                    <div className="text-sm font-bold text-neutral-950 mt-0.5">
                      {fmtNum(modalEditarRubroMatriz.oficialRef?.unitUI ?? 0, 1)}{' '}
                      <span className="text-[11px] font-semibold text-neutral-700">U.I./m²</span>
                    </div>
                    <div className="text-[10px] text-neutral-600">
                      $ UYU {fmtNum((modalEditarRubroMatriz.oficialRef?.unitUI ?? 0) * cotizaciones.ui, 2)}/m²
                    </div>
                  </div>
                </div>
              ) : (
                <>
                  {/* Fila: Costo de Obra */}
                  <div className="grid grid-cols-12 gap-4 items-center pt-3.5 border-t border-neutral-200">
                    <div className="col-span-7 space-y-1">
                      <span className="text-[11px] font-semibold text-neutral-800 block">Costo de Obra</span>
                      <NumericInput
                        value={modalEditarRubroMatriz.costoObraUsdM2}
                        decimals={0}
                        unit="USD/m²"
                        onChange={(val) =>
                          setModalEditarRubroMatriz((p) => ({ ...p, costoObraUsdM2: val }))
                        }
                        className="!py-2"
                        inputClassName="text-sm !font-bold"
                      />
                    </div>
                    <div className="col-span-5 bg-neutral-50 border border-neutral-200 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                      <div className="text-[9px] font-bold uppercase tracking-[0.06em] text-neutral-600">
                        Recomendado
                      </div>
                      <div className="text-sm font-bold text-neutral-950 mt-0.5">
                        {fmtNum(modalEditarRubroMatriz.oficialRef?.costoObraUsdM2 ?? 0)}{' '}
                        <span className="text-[11px] font-semibold text-neutral-700">USD/m²</span>
                      </div>
                    </div>
                  </div>

                  {/* Fila: Honorarios para las 4 tareas */}
                  <div className="grid grid-cols-12 gap-4 items-center pt-3.5 border-t border-neutral-200">
                    <div className="col-span-7 space-y-1">
                      <span className="text-[11px] font-semibold text-neutral-800 block">
                        Honorarios para las 4 tareas
                      </span>
                      <NumericInput
                        value={modalEditarRubroMatriz.pctHonObra}
                        decimals={1}
                        unit="%"
                        onChange={(val) =>
                          setModalEditarRubroMatriz((p) => ({ ...p, pctHonObra: val }))
                        }
                        className="!py-2"
                        inputClassName="text-sm !font-bold"
                      />
                    </div>
                    <div className="col-span-5 bg-neutral-50 border border-neutral-200 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                      <div className="text-[9px] font-bold uppercase tracking-[0.06em] text-neutral-600">
                        Recomendado
                      </div>
                      <div className="text-sm font-bold text-neutral-950 mt-0.5">
                        {fmtPct(modalEditarRubroMatriz.oficialRef?.pctHonObra ?? 0)}
                      </div>
                    </div>
                  </div>

                  {isAdminSession && (
                    <div className="pt-3 border-t border-neutral-200 space-y-2">
                      <span className="text-[11px] font-bold text-neutral-800 block">
                        Porcentajes por Etapa (Anteproyecto / Permiso / Ejecutivo / Dirección)
                      </span>
                      <div className="grid grid-cols-4 gap-2">
                        {[
                          { k: 'pAnte', l: 'Anteproy.' },
                          { k: 'pPerm', l: 'Permiso' },
                          { k: 'pEjec', l: 'Ejecutivo' },
                          { k: 'pDir', l: 'Dirección' }
                        ].map((et) => (
                          <div key={et.k} className="space-y-1">
                            <span className="text-[10px] font-semibold text-neutral-600 block">{et.l}</span>
                            <NumericInput
                              value={modalEditarRubroMatriz[et.k]}
                              decimals={1}
                              unit="%"
                              onChange={(val) =>
                                setModalEditarRubroMatriz((p) => ({ ...p, [et.k]: val }))
                              }
                            />
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                </>
              )}
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 px-6 py-3.5 border-t border-neutral-200 bg-neutral-50/70 shrink-0">
              {modalEditarRubroMatriz.esAjustadoLocal && overridesRubrosUsuario[modalEditarRubroMatriz.rubroId] && (
                <button
                  type="button"
                  onClick={() => restaurarRecomendadoRubro(modalEditarRubroMatriz.rubroId)}
                  className="px-3 py-1.5 rounded-lg border border-neutral-300 text-neutral-700 hover:bg-neutral-50 font-semibold inline-flex items-center gap-1.5 transition"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Restaurar Recomendado
                </button>
              )}
              <div className="flex items-center gap-2 ml-auto">
                <button
                  type="button"
                  onClick={() => setModalEditarRubroMatriz(null)}
                  className="px-3.5 py-1.5 rounded-lg border border-neutral-300 text-neutral-700 hover:bg-neutral-50 font-semibold transition"
                >
                  Cancelar
                </button>
                <button
                  type="button"
                  onClick={guardarAjusteRubroMatriz}
                  className="px-4 py-1.5 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-semibold transition"
                >
                  {isAdminSession ? 'Guardar Oficial' : 'Guardar Ajuste (*)'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL NUEVO RUBRO (DESDE BUSCADOR SIN COINCIDENCIAS — TRÁMITE VS OBRA CON 4 ETAPAS) */}
      {modalNuevoRubroOpen && (() => {
        const esObraModal =
          nuevoRubroForm.categoria === 'OBRA' || nuevoRubroForm.categoria === 'REFORMA';
        const sumaEtapasNuevo =
          parseNum(nuevoRubroForm.pAnte) +
          parseNum(nuevoRubroForm.pEjec) +
          parseNum(nuevoRubroForm.pPerm) +
          parseNum(nuevoRubroForm.pDir);

        return (
          <div className="fixed inset-0 z-50 bg-neutral-950/55 backdrop-blur-[2px] flex items-center justify-center p-4 print:hidden">
            <form
              onSubmit={guardarNuevoRubroEnCatalogo}
              className="bg-white rounded-2xl max-w-xl w-full max-h-[90vh] flex flex-col overflow-hidden shadow-2xl border border-neutral-200 text-xs"
            >
              <div className="flex items-start justify-between border-b border-neutral-200 px-6 py-4 shrink-0">
                <div>
                  <div className="text-[10px] font-bold uppercase tracking-[0.06em] text-neutral-600">
                    Nuevo Rubro de Honorarios
                  </div>
                  <h3 className="font-bold text-base text-neutral-950 mt-0.5">
                    Cargar datos y tipo de trabajo
                  </h3>
                </div>
                <button
                  type="button"
                  onClick={() => setModalNuevoRubroOpen(false)}
                  className="p-1 text-neutral-600 hover:text-neutral-950 rounded-lg transition"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <div className="p-6 space-y-4 overflow-y-auto flex-1">
              {/* Selector principal: Trámite vs Obra / Reforma */}
              <div className="space-y-1.5">
                <span className="text-[11px] font-bold text-neutral-800 block">
                  Tipo de trabajo
                </span>
                <div className="grid grid-cols-2 gap-2 p-1 rounded-xl bg-neutral-100 border border-neutral-200">
                  <button
                    type="button"
                    onClick={() =>
                      setNuevoRubroForm((p) => ({
                        ...p,
                        categoria: esObraModal ? 'TRAMITE' : p.categoria || 'TRAMITE'
                      }))
                    }
                    className={`py-2 px-3 rounded-lg font-semibold transition ${
                      !esObraModal
                        ? 'bg-neutral-950 text-white shadow-xs'
                        : 'text-neutral-700 hover:text-neutral-950'
                    }`}
                  >
                    Trámite / Gestión
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setNuevoRubroForm((p) => ({
                        ...p,
                        categoria: esObraModal ? p.categoria : 'OBRA'
                      }))
                    }
                    className={`py-2 px-3 rounded-lg font-semibold transition ${
                      esObraModal
                        ? 'bg-neutral-950 text-white shadow-xs'
                        : 'text-neutral-700 hover:text-neutral-950'
                    }`}
                  >
                    Obra / Reforma (4 Etapas)
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-12 gap-3">
                <label className="sm:col-span-7 space-y-1">
                  <span className="font-semibold text-neutral-800 block">Nombre del Rubro</span>
                  <input
                    required
                    placeholder="Ej: Reforma local gastronómico"
                    value={nuevoRubroForm.nombre}
                    onChange={(e) => setNuevoRubroForm((p) => ({ ...p, nombre: e.target.value }))}
                    className="w-full rounded-lg border border-neutral-300 px-3 py-1.5 font-semibold text-neutral-950 focus:outline-none focus:border-neutral-900"
                  />
                </label>

                <label className="sm:col-span-5 space-y-1">
                  <span className="font-semibold text-neutral-800 block">Categoría / Notas PDF</span>
                  <select
                    value={nuevoRubroForm.categoria}
                    onChange={(e) => setNuevoRubroForm((p) => ({ ...p, categoria: e.target.value }))}
                    className="w-full rounded-lg border border-neutral-300 px-3 py-1.5 bg-white font-semibold text-neutral-900 focus:outline-none focus:border-neutral-900"
                  >
                    {!esObraModal ? (
                      <>
                        <option value="TRAMITE">Trámite</option>
                        <option value="REGULARIZACION">Regularización</option>
                        <option value="HABILITACION BOMBEROS">Habilitación Bomberos</option>
                        <option value="HABILITACION FUNCIONAMIENTO">Habilitación Funcionamiento</option>
                      </>
                    ) : (
                      <>
                        <option value="OBRA">Obra Nueva</option>
                        <option value="REFORMA">Reforma</option>
                      </>
                    )}
                  </select>
                </label>
              </div>

              <label className="block space-y-1">
                <span className="font-semibold text-neutral-700 block">
                  Copiar valores de un rubro existente (opcional)
                </span>
                <select
                  value={nuevoRubroForm.rubroBaseId}
                  onChange={(e) => {
                    const base = rubrosEfectivos.find((r) => r.id === e.target.value);
                    if (!base) {
                      setNuevoRubroForm((p) => ({ ...p, rubroBaseId: '' }));
                      return;
                    }
                    setNuevoRubroForm((p) => ({
                      ...p,
                      rubroBaseId: base.id,
                      nombre: p.nombre || `${base.nombre} (nuevo)`,
                      categoria: base.categoria || 'TRAMITE',
                      minUI: base.minUI,
                      unitUI: base.unitUI,
                      costoObraUsdM2: base.costoObraUsdM2,
                      pctHonObra: base.pctHonObra,
                      ...etapasDeRubro(base),
                      detalle: base.detalle || ''
                    }));
                  }}
                  className="w-full rounded-lg border border-neutral-300 px-3 py-1.5 bg-neutral-50 text-neutral-800 font-medium"
                >
                  <option value="">-- Empezar desde cero --</option>
                  {rubrosEfectivos.map((r) => (
                    <option key={r.id} value={r.id}>
                      {r.nombre} ({r.categoria})
                    </option>
                  ))}
                </select>
              </label>

              <label className="block space-y-1">
                <span className="font-semibold text-neutral-800 block">Detalle para la hoja impresa</span>
                <textarea
                  rows={2}
                  placeholder="Qué incluye este trabajo"
                  value={nuevoRubroForm.detalle}
                  onChange={(e) => setNuevoRubroForm((p) => ({ ...p, detalle: e.target.value }))}
                  className="w-full rounded-lg border border-neutral-300 px-3 py-1.5 text-neutral-950 focus:outline-none focus:border-neutral-900"
                />
              </label>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-1">
                <div className="space-y-1">
                  <span className="font-semibold text-neutral-800 block">Honorario Mínimo</span>
                  <NumericInput
                    value={nuevoRubroForm.minUI}
                    decimals={0}
                    unit="U.I."
                    onChange={(val) => setNuevoRubroForm((p) => ({ ...p, minUI: val }))}
                  />
                </div>

                {!esObraModal ? (
                  <div className="space-y-1">
                    <span className="font-semibold text-neutral-800 block">Unitario por m²</span>
                    <NumericInput
                      value={nuevoRubroForm.unitUI}
                      decimals={1}
                      unit="U.I./m²"
                      onChange={(val) => setNuevoRubroForm((p) => ({ ...p, unitUI: val }))}
                    />
                  </div>
                ) : (
                  <>
                    <div className="space-y-1">
                      <span className="font-semibold text-neutral-800 block">Costo de Obra</span>
                      <NumericInput
                        value={nuevoRubroForm.costoObraUsdM2}
                        decimals={0}
                        unit="USD/m²"
                        onChange={(val) => setNuevoRubroForm((p) => ({ ...p, costoObraUsdM2: val }))}
                      />
                    </div>
                    <div className="space-y-1 sm:col-span-2">
                      <span className="font-semibold text-neutral-800 block">
                        Honorarios totales sobre Obra (4 etapas)
                      </span>
                      <NumericInput
                        value={nuevoRubroForm.pctHonObra}
                        decimals={1}
                        unit="%"
                        onChange={(val) => setNuevoRubroForm((p) => ({ ...p, pctHonObra: val }))}
                      />
                    </div>

                    <div className="sm:col-span-2 bg-neutral-50 p-3.5 rounded-xl border border-neutral-200 space-y-2.5">
                      <div className="flex items-center justify-between">
                        <span className="text-[11px] font-bold text-neutral-800 uppercase tracking-[0.04em]">
                          Desglose por Etapas de Trabajo
                        </span>
                        <span
                          className={`text-[11px] font-bold tabular-nums ${
                            Math.abs(sumaEtapasNuevo - 100) <= 0.5
                              ? 'text-neutral-900'
                              : 'text-amber-700'
                          }`}
                        >
                          Total: {fmtPct(sumaEtapasNuevo)}
                        </span>
                      </div>
                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                        {[
                          { k: 'pAnte', l: 'Anteproyecto' },
                          { k: 'pEjec', l: 'Ejecutivo' },
                          { k: 'pPerm', l: 'Permiso' },
                          { k: 'pDir', l: 'Dirección' }
                        ].map((et) => (
                          <div key={et.k} className="space-y-1">
                            <span className="text-[10px] font-semibold text-neutral-700 block">
                              {et.l}
                            </span>
                            <NumericInput
                              value={nuevoRubroForm[et.k]}
                              decimals={1}
                              unit="%"
                              onChange={(val) =>
                                setNuevoRubroForm((p) => ({ ...p, [et.k]: val }))
                              }
                            />
                          </div>
                        ))}
                      </div>
                    </div>
                  </>
                )}
              </div>
              </div>

              <div className="flex justify-end gap-2 px-6 py-3.5 border-t border-neutral-200 bg-neutral-50/70 shrink-0">
                <button
                  type="button"
                  onClick={() => setModalNuevoRubroOpen(false)}
                  className="px-3.5 py-1.5 rounded-lg border border-neutral-300 text-neutral-700 hover:bg-neutral-50 font-semibold transition"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  className="px-4 py-1.5 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-semibold transition"
                >
                  {isAdminSession ? 'Guardar Rubro Oficial' : 'Guardar Rubro (*)'}
                </button>
              </div>
            </form>
          </div>
        );
      })()}

      {/* MODAL MIS PRESUPUESTOS */}
      {modalMisPropuestasOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden shadow-xl text-xs">
            <div className="flex items-center justify-between px-5 py-3.5 border-b shrink-0">
              <h3 className="font-extrabold text-sm">Mis presupuestos de honorarios</h3>
              <button type="button" onClick={() => setModalMisPropuestasOpen(false)}>
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="p-5 space-y-4 overflow-y-auto flex-1">
              <button
                type="button"
                onClick={crearNuevaPropuesta}
                className="px-3.5 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white font-bold inline-flex items-center gap-1.5"
              >
                <Plus className="w-4 h-4" />
                <span>Nuevo Presupuesto de Honorarios</span>
              </button>
              <div className="divide-y border rounded-xl max-h-96 overflow-y-auto">
                {propuestasCloud.map((p) => (
                  <div
                    key={p.id}
                    className={`p-3 flex items-center justify-between gap-2 ${
                      p.id === activePropId ? 'bg-neutral-50' : ''
                    }`}
                  >
                    <div>
                      <div className="font-bold text-slate-900">
                        {p.cliente?.nombre || 'Sin cliente'} — N° {p.numeroPresupuesto}
                      </div>
                      <div className="text-slate-500">
                        {p.cliente?.ubicacion || 'Sin ubicación'} · {(p.itemsCotizados || []).length} rubros · {fmtFecha(p.fechaPresupuesto)}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          cargarPropuestaEnMemoria(p);
                          setModalMisPropuestasOpen(false);
                        }}
                        className="px-3 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-900 font-bold"
                      >
                        Abrir
                      </button>
                      <button
                        type="button"
                        onClick={() => eliminarPropuesta(p.id)}
                        className="p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900 rounded-lg"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      )}

      {toast && (
        <div
          className={`fixed bottom-24 md:bottom-5 right-5 z-50 px-4 py-2.5 rounded-xl text-white text-xs font-bold shadow-lg print:hidden ${
            toast.tipo === 'warn' ? 'bg-amber-600' : 'bg-slate-900'
          }`}
        >
          {toast.msg}
        </div>
      )}
    </div>
  );
}

// ============================================================================
// PORTAL DE INGRESO
// ============================================================================
function AuthPortalHonorarios({ onLoginSuccess }) {
  // 'ingreso' | 'alta' | 'recuperar' | 'admin'
  const [modo, setModo] = useState('ingreso');
  const [nombre, setNombre] = useState('');
  const [email, setEmail] = useState(() => {
    const ultimo = localStorage.getItem('hon_last_user_v1') || '';
    return esCorreoValido(ultimo) ? ultimo : '';
  });
  const [password, setPassword] = useState('');
  const [verClave, setVerClave] = useState(false);
  const [recordarSesion, setRecordarSesion] = useState(true);
  const [faltaNombre, setFaltaNombre] = useState(false);
  const [enlaceEnviadoA, setEnlaceEnviadoA] = useState('');
  const [procesando, setProcesando] = useState(false);
  const [err, setErr] = useState('');
  const [aviso, setAviso] = useState('');

  const pideEnlace = modo === 'alta' || modo === 'recuperar';

  const irA = (nuevo) => {
    setModo(nuevo);
    setEnlaceEnviadoA('');
    setFaltaNombre(false);
    setErr('');
    setAviso('');
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    setErr('');
    setAviso('');
    const correo = email.trim().toLowerCase();
    if (!esCorreoValido(correo)) {
      setErr('Ingresá un correo electrónico válido.');
      return;
    }
    if (!pideEnlace && !password) {
      setErr('Completá tu contraseña.');
      return;
    }
    setProcesando(true);
    try {
      if (pideEnlace) {
        await enviarEnlaceDeClave(correo);
        setEnlaceEnviadoA(correo);
        setPassword('');
        return;
      }
      const cuenta = await ingresar({
        correo,
        clave: password,
        nombre,
        comoAdmin: modo === 'admin',
        recordar: recordarSesion
      });
      localStorage.setItem('hon_last_user_v1', correo);
      onLoginSuccess(cuenta);
    } catch (error) {
      if (error?.code === 'hon/falta-nombre') {
        setFaltaNombre(true);
        setAviso('Es tu primer ingreso: escribí tu nombre o el de tu estudio y tocá Ingresar.');
      } else if (error?.code === 'hon/correo-sin-confirmar') {
        setAviso(`Falta confirmar tu correo. Te enviamos un enlace a ${correo}: abrilo y volvé a ingresar.`);
      } else {
        setErr(mensajeErrorAcceso(error));
      }
    } finally {
      setProcesando(false);
    }
  };

  const titulo = enlaceEnviadoA
    ? 'Revisá tu correo'
    : { ingreso: 'Entrá a tu cuenta', alta: 'Creá tu cuenta', recuperar: 'Recuperá tu contraseña', admin: 'Ingreso del administrador' }[modo];
  const claseEnlace = 'py-1 font-semibold text-blue-800 hover:underline';
  const claseEtiqueta = 'block text-sm font-semibold text-slate-900 mb-1.5';
  const claseCampo =
    'w-full h-12 rounded-xl border border-slate-400 bg-white px-3.5 text-base text-slate-900 focus:outline-none focus:border-slate-900 focus:ring-2 focus:ring-amber-400';

  return (
    <div className="ingreso relative min-h-screen bg-white lg:bg-[#1a1513] text-slate-900">
      <div
        aria-hidden="true"
        className="h-[30vh] min-h-[180px] max-h-[300px] lg:fixed lg:inset-0 lg:h-auto lg:max-h-none bg-[#5a3423] bg-cover bg-[position:40%_82%] lg:bg-[position:0%_60%]"
        style={{ backgroundImage: `url(${fondoIngreso})` }}
      >
        <div className="hidden lg:block absolute inset-0 bg-[linear-gradient(to_bottom,rgba(18,12,10,.82),rgba(18,12,10,.5)_24%,transparent_42%)]" />
      </div>

      <div className="relative lg:min-h-screen lg:grid lg:grid-cols-[1fr_440px] lg:gap-10 lg:pl-14 lg:pr-[7vw] lg:py-8">
        <p className="hidden lg:block self-start pt-4 text-white font-bold tracking-tight leading-[1.04] text-[clamp(36px,3.6vw,60px)] max-w-[13em] [text-wrap:balance]">
          Presupuestá tus honorarios, del anteproyecto a la obra.
        </p>

        <div className="-mt-7 lg:mt-0 lg:self-center w-full bg-white rounded-t-3xl lg:rounded-3xl px-6 pt-8 pb-8 lg:px-9">
          <div className="max-w-md mx-auto">
            <div className="flex items-center gap-3">
              <div className="w-[42px] h-[42px] shrink-0 rounded-xl bg-[#f6b20a] flex items-center justify-center">
                <Building2 className="w-[22px] h-[22px]" />
              </div>
              <span className="font-bold text-lg leading-tight">Presupuestador de Honorarios</span>
            </div>

            <h1 className="mt-7 mb-5 text-[27px] leading-[1.15] font-bold tracking-tight [text-wrap:balance]">
              {titulo}
            </h1>

            {!db && (
              <div className="text-sm text-amber-900 bg-amber-50 border border-amber-300 rounded-xl px-3.5 py-2.5 mb-5 font-semibold">
                La app todavía no está conectada a la nube. Avisá al administrador.
              </div>
            )}

            {enlaceEnviadoA && (
              <div className="space-y-5 text-[15px] leading-relaxed">
                <div className="bg-emerald-50 rounded-xl p-4">
                  <p className="font-bold [overflow-wrap:anywhere]">Te enviamos un enlace a {enlaceEnviadoA}</p>
                  <p>Abrilo para elegir tu contraseña y después volvé a esta pantalla.</p>
                </div>
                <p className="text-slate-600">
                  <strong className="text-slate-900">¿No lo ves?</strong> Mirá en Spam o correo no deseado.
                </p>
              </div>
            )}

            {pideEnlace && !enlaceEnviadoA && (
              <p className="mb-4 text-[15px] leading-relaxed text-slate-600">
                Escribí tu correo y te enviamos un enlace para elegir tu contraseña.
              </p>
            )}

            <form onSubmit={handleSubmit} autoComplete="on" className={enlaceEnviadoA ? 'hidden' : 'space-y-4'}>
              {faltaNombre && (
                <div>
                  <label htmlFor="ingreso-nombre" className={claseEtiqueta}>
                    Nombre o estudio de arquitectura
                  </label>
                  <input
                    id="ingreso-nombre"
                    type="text"
                    name="organization"
                    autoComplete="organization"
                    value={nombre}
                    onChange={(e) => setNombre(e.target.value)}
                    className={claseCampo}
                  />
                </div>
              )}
              <div>
                <label htmlFor="ingreso-correo" className={claseEtiqueta}>
                  Correo electrónico
                </label>
                <input
                  id="ingreso-correo"
                  type="text"
                  inputMode="email"
                  name="username"
                  autoCapitalize="none"
                  autoComplete="username"
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  className={claseCampo}
                />
              </div>
              {!pideEnlace && (
              <>
              <div>
                <div className="flex items-baseline justify-between">
                  <label htmlFor="ingreso-clave" className={claseEtiqueta}>
                    Contraseña
                  </label>
                  <button type="button" onClick={() => irA('recuperar')} className={`text-sm ${claseEnlace}`}>
                    ¿La olvidaste?
                  </button>
                </div>
                <div className="relative">
                  <input
                    id="ingreso-clave"
                    type={verClave ? 'text' : 'password'}
                    name="password"
                    autoComplete="current-password"
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    className={`${claseCampo} pr-12`}
                  />
                  <button
                    type="button"
                    onClick={() => setVerClave((v) => !v)}
                    aria-label={verClave ? 'Ocultar contraseña' : 'Mostrar contraseña'}
                    className="absolute inset-y-0 right-0 w-12 flex items-center justify-center text-slate-600 hover:text-slate-900"
                  >
                    {verClave ? <EyeOff className="w-5 h-5" /> : <Eye className="w-5 h-5" />}
                  </button>
                </div>
              </div>
              <label className="flex items-center gap-2.5 text-sm text-slate-700 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={recordarSesion}
                  onChange={(e) => setRecordarSesion(e.target.checked)}
                  className="w-4 h-4 rounded accent-slate-900"
                />
                <span>Mantener sesión iniciada en este equipo</span>
              </label>
              </>
              )}
              <div aria-live="polite">
                {err && (
                  <div className="text-sm text-red-900 bg-red-50 border border-red-300 rounded-xl px-3.5 py-2.5 font-semibold">
                    {err}
                  </div>
                )}
                {aviso && (
                  <div className="text-sm text-emerald-900 bg-emerald-50 border border-emerald-300 rounded-xl px-3.5 py-2.5 font-semibold">
                    {aviso}
                  </div>
                )}
              </div>
              <button
                type="submit"
                disabled={procesando || !db}
                className="w-full h-[52px] disabled:opacity-60 rounded-xl bg-[#f6b20a] hover:bg-[#ffc02e] text-slate-900 font-bold text-base transition focus:outline-none focus-visible:ring-2 focus-visible:ring-slate-900 focus-visible:ring-offset-2"
              >
                {procesando ? (pideEnlace ? 'Enviando...' : 'Ingresando...') : pideEnlace ? 'Enviarme el enlace' : 'Ingresar'}
              </button>
            </form>

            <div className="mt-6 flex flex-col items-center gap-1 text-[15px] text-slate-600">
              {modo === 'ingreso' ? (
                <>
                  <p>
                    ¿Primera vez?{' '}
                    <button type="button" onClick={() => irA('alta')} className={claseEnlace}>
                      Creá tu cuenta
                    </button>
                  </p>
                  <button
                    type="button"
                    onClick={() => irA('admin')}
                    className="py-1 text-sm font-semibold text-slate-600 hover:text-slate-900 hover:underline"
                  >
                    Soy el administrador
                  </button>
                </>
              ) : (
                <button type="button" onClick={() => irA('ingreso')} className={claseEnlace}>
                  Volver al ingreso
                </button>
              )}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
