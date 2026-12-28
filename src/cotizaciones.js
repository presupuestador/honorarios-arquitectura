import { useEffect, useState } from 'react';

const GUARDADAS = 'honorarios_cotizaciones';
const CADA_MS = 60 * 60 * 1000;

// Punto de partida hasta la primera consulta
const INICIALES = {
  ui: { valor: 6.7441, fecha: '2026-12-28', fuente: 'INE' },
  usdBrou: { valor: 42.6, fecha: '2026-12-28', fuente: 'INE (BROU, venta)' },
  ur: { valor: 1951.01, fecha: '2026-12-01', fuente: 'INE' }
};

const leerGuardadas = () => {
  try {
    return { ...INICIALES, ...JSON.parse(localStorage.getItem(GUARDADAS)) };
  } catch {
    return INICIALES;
  }
};

// Cotizaciones oficiales. Si el INE no responde, queda el último valor conocido con su fecha.
export function useCotizacionesOficiales() {
  const [oficiales, setOficiales] = useState(leerGuardadas);
  const [faltan, setFaltan] = useState([]);

  useEffect(() => {
    let ultima = 0;
    const actualizar = async () => {
      if (document.hidden || Date.now() - ultima < CADA_MS) return;
      ultima = Date.now();
      try {
        const r = await fetch('/api/cotizaciones');
        if (!r.ok) throw new Error(String(r.status));
        const { valores, faltan: sinDato } = await r.json();
        setOficiales((prev) => {
          const nuevas = { ...prev, ...valores };
          try {
            localStorage.setItem(GUARDADAS, JSON.stringify(nuevas));
          } catch {
            // Sin almacenamiento local se consulta de nuevo la próxima vez
          }
          return nuevas;
        });
        setFaltan(sinDato);
        if (sinDato.length) ultima = Date.now() - CADA_MS + 60000;
      } catch {
        setFaltan(['ui', 'usdBrou', 'ur']);
        ultima = Date.now() - CADA_MS + 60000;
      }
    };
    actualizar();
    const reloj = setInterval(actualizar, 60000);
    document.addEventListener('visibilitychange', actualizar);
    return () => {
      clearInterval(reloj);
      document.removeEventListener('visibilitychange', actualizar);
    };
  }, []);

  return { oficiales, faltan };
}
