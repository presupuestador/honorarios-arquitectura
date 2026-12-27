import React, { useState } from 'react';
import { Pencil } from 'lucide-react';

const BOTON = 'px-3 py-1.5 rounded-lg font-semibold';

// Un segmento de la hoja con su lápiz. `recomendado` es el texto automático: si se guarda ese mismo
// texto se avisa con undefined, para que el segmento siga actualizándose solo.
// Con `children` se ve eso en lugar del texto tal cual.
// `fijo` es lo que la app agrega al final (fechas, cotizaciones, porcentajes) y no se edita.
export default function TextoEditable({
  etiqueta,
  valor,
  recomendado,
  onGuardar,
  fijo = '',
  enLinea = false,
  className = '',
  children
}) {
  const [borrador, setBorrador] = useState(null);
  const editando = borrador !== null;
  const texto = String(valor ?? '').trim();
  const Caja = enLinea ? 'span' : 'div';

  const guardar = (nuevo) => {
    const limpio = nuevo.trim();
    onGuardar(limpio === String(recomendado ?? '').trim() ? undefined : limpio);
    setBorrador(null);
  };

  return (
    <>
      {/* Al imprimir con el editor abierto sale lo último guardado */}
      <Caja
        className={`${className} ${editando ? 'hidden' : ''} ${
          enLinea ? (editando ? 'print:inline' : '') : `relative ${texto || fijo ? 'print:block' : 'print:hidden'}`
        } whitespace-pre-line`}
      >
        {(texto && children) || texto || <span className="italic text-slate-500 print:hidden">{etiqueta}: sin texto, no sale en el PDF</span>}
        {fijo && `${texto ? ' ' : ''}${fijo}`}
        <button
          type="button"
          onClick={() => setBorrador(texto)}
          aria-label={`Editar ${etiqueta}`}
          title={`Editar ${etiqueta}`}
          className="print:hidden inline-flex align-middle ml-1.5 p-1 rounded-md border border-amber-400 bg-amber-50 text-amber-900 hover:bg-amber-200"
        >
          <Pencil className="w-3 h-3" />
        </button>
      </Caja>
      {editando && (
        <div className="print:hidden my-1 p-2.5 rounded-lg border border-amber-400 bg-amber-50 space-y-2 text-xs font-normal normal-case text-slate-900">
          <label className="block space-y-1">
            <span className="font-semibold">Editar {etiqueta}</span>
            <textarea
              autoFocus
              rows={Math.min(14, Math.max(enLinea ? 1 : 2, Math.ceil(borrador.length / 95) + borrador.split('\n').length - 1))}
              value={borrador}
              onChange={(e) => setBorrador(e.target.value)}
              onKeyDown={(e) => e.key === 'Escape' && setBorrador(null)}
              className="w-full rounded-lg border border-neutral-300 bg-white p-2.5 leading-relaxed"
            />
          </label>
          {fijo && <p className="text-slate-600">La app agrega al final: {fijo}</p>}
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => guardar(borrador)}
              className={`${BOTON} bg-neutral-950 hover:bg-neutral-800 text-white`}
            >
              Guardar
            </button>
            <button
              type="button"
              onClick={() => setBorrador(null)}
              className={`${BOTON} border border-neutral-300 bg-white hover:bg-neutral-100`}
            >
              Cancelar
            </button>
            {texto !== String(recomendado ?? '').trim() && (
              <button
                type="button"
                onClick={() => guardar(String(recomendado ?? ''))}
                className={`${BOTON} border border-neutral-300 bg-white hover:bg-neutral-100 sm:ml-auto`}
              >
                Volver al recomendado
              </button>
            )}
          </div>
        </div>
      )}
    </>
  );
}
