// Cotizaciones oficiales, de las series que publica el INE. Corre en el servidor
// porque el sitio del INE no deja que las lea directamente el navegador.
//   U.I.:  un valor por día, publicado por adelantado hasta el 5 del mes siguiente
//   Dólar: pizarra del BROU (dólar billete, venta), los días hábiles
//   U.R.:  un valor por mes
import * as XLSX from 'xlsx';

export const config = { maxDuration: 30 };

const BASE = 'https://www5.ine.gub.uy/documents/Estad%C3%ADsticasecon%C3%B3micas/SERIES%20Y%20OTROS';
const SERIES = {
  ui: { url: `${BASE}/UI/Unidad%20Indexada.xls`, fuente: 'INE' },
  usdBrou: {
    url: `${BASE}/Cotizaci%C3%B3n%20monedas/Cotizaci%C3%B3n%20monedas.xlsx`,
    fuente: 'INE (BROU, venta)',
    columna: 'Dólar.USA.Venta'
  },
  ur: { url: `${BASE}/UR/UR.xls`, fuente: 'INE' }
};

// La planilla mezcla fechas de Excel con textos "dd-mm-aaaa"
const aFecha = (celda) => {
  if (typeof celda === 'number') return new Date(Date.UTC(1899, 11, 30) + celda * 86400000).toISOString().slice(0, 10);
  const m = String(celda ?? '').trim().match(/^(\d{2})[-/](\d{2})[-/](\d{4})$/);
  return m && `${m[3]}-${m[2]}-${m[1]}`;
};

// El valor más reciente que no sea posterior a hoy
export function leerSerie(archivo, columna, hoy) {
  const libro = XLSX.read(archivo);
  const filas = XLSX.utils.sheet_to_json(libro.Sheets[libro.SheetNames[0]], { header: 1, raw: true });
  const col = columna ? filas[0].indexOf(columna) : 1;
  if (col < 1) throw new Error(`no está la columna ${columna}`);
  let ultimo = null;
  for (const fila of filas) {
    const fecha = aFecha(fila[0]);
    const valor = fila[col];
    if (!fecha || fecha > hoy || typeof valor !== 'number' || !(valor > 0)) continue;
    if (!ultimo || fecha >= ultimo.fecha) ultimo = { valor, fecha };
  }
  if (!ultimo) throw new Error('sin valores');
  return ultimo;
}

async function consultar({ url, columna, fuente }, hoy) {
  const r = await fetch(url, { signal: AbortSignal.timeout(20000) });
  if (!r.ok) throw new Error(`respondió ${r.status}`);
  return { ...leerSerie(new Uint8Array(await r.arrayBuffer()), columna, hoy), fuente };
}

export default async function handler(req, res) {
  const hoy = new Date().toLocaleDateString('en-CA', { timeZone: 'America/Montevideo' });
  const claves = Object.keys(SERIES);
  const resultados = await Promise.allSettled(claves.map((k) => consultar(SERIES[k], hoy)));
  const valores = {};
  const faltan = [];
  resultados.forEach((r, i) => {
    if (r.status === 'fulfilled') {
      valores[claves[i]] = r.value;
    } else {
      faltan.push(claves[i]);
      console.error(claves[i], r.reason?.message, r.reason?.cause?.code || '');
    }
  });
  // Si falta alguna se vuelve a intentar enseguida; si están todas, una vez por hora
  res.setHeader('Cache-Control', 'public, max-age=0, must-revalidate');
  res.setHeader('Vercel-CDN-Cache-Control', `public, s-maxage=${faltan.length ? 60 : 3600}`);
  res.status(200).json({ valores, faltan });
}
