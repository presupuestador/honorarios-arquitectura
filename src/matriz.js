// Matriz oficial de rubros. Sale de Matriz_Nube_Administrador_v11.xlsm (hoja MATRIZ_OFICIAL).
// Única diferencia con ese Excel: los costos por m² de vivienda confortable y muy buena van
// intercambiados (2.100 y 2.800 USD), para que suban junto con la categoría.
export const INITIAL_RUBROS = [
  { id: 'r-1', nombre: 'Asesoría sobre proyectos', minUI: 1000, costoObraUsdM2: 0, unitUI: 5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-2', nombre: 'BPS certificado de arquitecto baldío', minUI: 1200, costoObraUsdM2: 0, unitUI: 6, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-3', nombre: 'BPS certificado de arquitecto con construcciones', minUI: 1900, costoObraUsdM2: 0, unitUI: 9.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-4', nombre: 'BPS inscripción obra nueva (insumos)', minUI: 3500, costoObraUsdM2: 0, unitUI: 17.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-5', nombre: 'Cédula catastral baldío', minUI: 1000, costoObraUsdM2: 0, unitUI: 5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-6', nombre: 'Cédula catastral construcciones', minUI: 1600, costoObraUsdM2: 0, unitUI: 8, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-7', nombre: 'Consulta técnica', minUI: 300, costoObraUsdM2: 0, unitUI: 1.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-8', nombre: 'DNB habilitación de bomberos PT', minUI: 5000, costoObraUsdM2: 0, unitUI: 20, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-9', nombre: 'DNB habilitación de bomberos PTC', minUI: 3000, costoObraUsdM2: 0, unitUI: 15, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-10', nombre: 'DNB habilitación PTC + comp.', minUI: 4000, costoObraUsdM2: 0, unitUI: 20, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-11', nombre: 'DNB proyecto detecciones', minUI: 1000, costoObraUsdM2: 0, unitUI: 5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-12', nombre: 'Gastos administrativos', minUI: 2300, costoObraUsdM2: 0, unitUI: 11.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-13', nombre: 'Gestión ante INAC', minUI: 1300, costoObraUsdM2: 0, unitUI: 6.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-14', nombre: 'Gestión ante MSP', minUI: 1300, costoObraUsdM2: 0, unitUI: 6.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-15', nombre: 'Gestión de residuos', minUI: 1300, costoObraUsdM2: 0, unitUI: 6.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-16', nombre: 'Habilitación comercial Montevideo', minUI: 7000, costoObraUsdM2: 0, unitUI: 35, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-17', nombre: 'Habilitación comercial MVD (básica)', minUI: 5000, costoObraUsdM2: 0, unitUI: 25, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-18', nombre: 'Habilitación de cartelería', minUI: 2500, costoObraUsdM2: 0, unitUI: 12.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-19', nombre: 'Habilitación Funcionamiento A', minUI: 2000, costoObraUsdM2: 0, unitUI: 10, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-20', nombre: 'Habilitación Funcionamiento B', minUI: 6000, costoObraUsdM2: 0, unitUI: 30, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-21', nombre: 'Informe a bancos obras regularizables', minUI: 1200, costoObraUsdM2: 0, unitUI: 6, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-22', nombre: 'Informe incombustibilidad', minUI: 700, costoObraUsdM2: 0, unitUI: 3.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-23', nombre: 'Informes técnicos', minUI: 1500, costoObraUsdM2: 0, unitUI: 7.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-24', nombre: 'Insumos para habilitación INAC', minUI: 2500, costoObraUsdM2: 0, unitUI: 12.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-25', nombre: 'Proyecto obra nueva vivienda social', minUI: 10000, costoObraUsdM2: 800, unitUI: 0, pctHonObra: 6, divide4Etapas: true, pAnte: 25, pPerm: 25, pEjec: 20, pDir: 30, categoria: 'OBRA' },
  { id: 'r-26', nombre: 'Proyecto obra nueva vivienda económica', minUI: 11000, costoObraUsdM2: 1000, unitUI: 0, pctHonObra: 7.0, divide4Etapas: true, pAnte: 15, pPerm: 25, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-27', nombre: 'Proyecto obra nueva vivienda buena', minUI: 12000, costoObraUsdM2: 1800, unitUI: 0, pctHonObra: 8, divide4Etapas: true, pAnte: 15, pPerm: 30, pEjec: 25, pDir: 30, categoria: 'OBRA' },
  { id: 'r-28', nombre: 'Proyecto obra nueva vivienda confortable', minUI: 15000, costoObraUsdM2: 2100, unitUI: 0, pctHonObra: 10, divide4Etapas: true, pAnte: 10, pPerm: 30, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-29', nombre: 'Proyecto obra nueva vivienda muy buena', minUI: 18000, costoObraUsdM2: 2800, unitUI: 0, pctHonObra: 12, divide4Etapas: true, pAnte: 10, pPerm: 30, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-30', nombre: 'Proyecto obra nueva galpones', minUI: 15000, costoObraUsdM2: 600, unitUI: 0, pctHonObra: 6, divide4Etapas: true, pAnte: 20, pPerm: 25, pEjec: 25, pDir: 30, categoria: 'OBRA' },
  { id: 'r-31', nombre: 'Proyecto obra nueva tinglado', minUI: 10000, costoObraUsdM2: 400, unitUI: 0, pctHonObra: 6, divide4Etapas: true, pAnte: 20, pPerm: 25, pEjec: 25, pDir: 30, categoria: 'OBRA' },
  { id: 'r-32', nombre: 'Reforma básica', minUI: 6000, costoObraUsdM2: 400, unitUI: 0, pctHonObra: 8, divide4Etapas: true, pAnte: 25, pPerm: 20, pEjec: 20, pDir: 35, categoria: 'REFORMA' },
  { id: 'r-33', nombre: 'Reforma media', minUI: 8000, costoObraUsdM2: 800, unitUI: 0, pctHonObra: 8.5, divide4Etapas: true, pAnte: 25, pPerm: 20, pEjec: 20, pDir: 35, categoria: 'REFORMA' },
  { id: 'r-34', nombre: 'Reforma total', minUI: 10000, costoObraUsdM2: 1200, unitUI: 0, pctHonObra: 9, divide4Etapas: true, pAnte: 20, pPerm: 20, pEjec: 25, pDir: 35, categoria: 'REFORMA' },
  { id: 'r-35', nombre: 'Proyecto comercial', minUI: 10000, costoObraUsdM2: 800, unitUI: 0, pctHonObra: 9, divide4Etapas: true, pAnte: 10, pPerm: 25, pEjec: 35, pDir: 30, categoria: 'OBRA' },
  { id: 'r-36', nombre: 'Regularización de construcciones ante Intendencia y BPS', minUI: 8500, costoObraUsdM2: 0, unitUI: 45.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'REGULARIZACION' },
  { id: 'r-37', nombre: 'Insumos para habilitación MSP (planos y memoria)', minUI: 1500, costoObraUsdM2: 0, unitUI: 7.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-38', nombre: 'Memorias descriptivas', minUI: 1500, costoObraUsdM2: 0, unitUI: 7.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-39', nombre: 'MTSS memoria de andamios', minUI: 1800, costoObraUsdM2: 0, unitUI: 9, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-40', nombre: 'MTSS seguridad e higiene', minUI: 1500, costoObraUsdM2: 0, unitUI: 7.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-41', nombre: 'Patrocinio técnico, nota', minUI: 250, costoObraUsdM2: 0, unitUI: 1.25, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-42', nombre: 'Planos, ajustes por modificaciones', minUI: 500, costoObraUsdM2: 0, unitUI: 2.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-43', nombre: 'Planos, digitalización', minUI: 850, costoObraUsdM2: 0, unitUI: 4.25, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-44', nombre: 'Planos, relevamiento integral', minUI: 2800, costoObraUsdM2: 0, unitUI: 14, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-45', nombre: 'Planos, relevamiento y digitalización', minUI: 1000, costoObraUsdM2: 0, unitUI: 5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-46', nombre: 'Prescripción BPS', minUI: 2400, costoObraUsdM2: 0, unitUI: 12, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-47', nombre: 'Proyecto baño', minUI: 6000, costoObraUsdM2: 1400, unitUI: 0, pctHonObra: 16, divide4Etapas: true, pAnte: 30, pPerm: 0, pEjec: 40, pDir: 30, categoria: 'OBRA' },
  { id: 'r-48', nombre: 'Proyecto cocina', minUI: 6000, costoObraUsdM2: 1400, unitUI: 0, pctHonObra: 16, divide4Etapas: true, pAnte: 40, pPerm: 0, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-49', nombre: 'Proyecto diseño / decoración', minUI: 6000, costoObraUsdM2: 300, unitUI: 0, pctHonObra: 14.0, divide4Etapas: true, pAnte: 25, pPerm: 15, pEjec: 35, pDir: 25, categoria: 'OBRA' },
  { id: 'r-50', nombre: 'Reforma demolición', minUI: 4000, costoObraUsdM2: 200, unitUI: 0, pctHonObra: 5, divide4Etapas: true, pAnte: 0, pPerm: 80, pEjec: 10, pDir: 10, categoria: 'REFORMA' },
  { id: 'r-51', nombre: 'Regularización industrial', minUI: 8000, costoObraUsdM2: 0, unitUI: 40, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'REGULARIZACION' },
  { id: 'r-52', nombre: 'Regularización sanitaria Montevideo', minUI: 6000, costoObraUsdM2: 0, unitUI: 30, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'REGULARIZACION' },
  { id: 'r-53', nombre: 'Regularización comercio', minUI: 10000, costoObraUsdM2: 0, unitUI: 50, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'REGULARIZACION' },
  { id: 'r-54', nombre: 'Regularización vivienda', minUI: 11500, costoObraUsdM2: 0, unitUI: 57.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'REGULARIZACION' },
  { id: 'r-55', nombre: 'Renderización interior y exterior, 3 imágenes', minUI: 1200, costoObraUsdM2: 0, unitUI: 6, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-56', nombre: 'Renderización interior y exterior, 4 imágenes', minUI: 1400, costoObraUsdM2: 0, unitUI: 7, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-57', nombre: 'Renderización interior y exterior, 5 imágenes', minUI: 1500, costoObraUsdM2: 0, unitUI: 7.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-58', nombre: 'Renderización interior, 2 imágenes', minUI: 500, costoObraUsdM2: 0, unitUI: 2.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-59', nombre: 'Renderización interior, 3 imágenes', minUI: 1000, costoObraUsdM2: 0, unitUI: 5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-60', nombre: 'Reválida de habilitación de funcionamiento', minUI: 3000, costoObraUsdM2: 0, unitUI: 15, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-61', nombre: 'DNB reválida habilitación de bomberos PT', minUI: 3500, costoObraUsdM2: 0, unitUI: 17.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-62', nombre: 'DNB reválida habilitación de bomberos PTC', minUI: 2100, costoObraUsdM2: 0, unitUI: 10.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-63', nombre: 'DNB reválida habilitación PTC + complementarias', minUI: 2800, costoObraUsdM2: 0, unitUI: 14, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-64', nombre: 'SIME', minUI: 2000, costoObraUsdM2: 0, unitUI: 10, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-65', nombre: 'Informe de tránsito', minUI: 2000, costoObraUsdM2: 0, unitUI: 10, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-66', nombre: 'Viabilidad', minUI: 4000, costoObraUsdM2: 0, unitUI: 20, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' }
];

const CLAVE_VERSION = 'hon_matriz_version';
const VERSION_MATRIZ = 'v11';

// Valores que traía la app antes de la v11, solo de los rubros que cambiaron.
const VALORES_ANTERIORES = {
  'r-8': { minUI: 5000, costoObraUsdM2: 0, unitUI: 25.0, pctHonObra: 0, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0 },
  'r-23': { minUI: 1500, costoObraUsdM2: 0, unitUI: 15.0, pctHonObra: 0, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0 },
  'r-25': { minUI: 12000, costoObraUsdM2: 850, unitUI: 0, pctHonObra: 7.0, pAnte: 25, pPerm: 25, pEjec: 20, pDir: 30 },
  'r-26': { minUI: 15000, costoObraUsdM2: 1000, unitUI: 0, pctHonObra: 7.0, pAnte: 15, pPerm: 25, pEjec: 25, pDir: 35 },
  'r-27': { minUI: 18000, costoObraUsdM2: 1350, unitUI: 0, pctHonObra: 7.5, pAnte: 15, pPerm: 30, pEjec: 25, pDir: 30 },
  'r-28': { minUI: 22000, costoObraUsdM2: 1650, unitUI: 0, pctHonObra: 8.0, pAnte: 10, pPerm: 30, pEjec: 25, pDir: 35 },
  'r-29': { minUI: 28000, costoObraUsdM2: 2100, unitUI: 0, pctHonObra: 8.5, pAnte: 10, pPerm: 30, pEjec: 25, pDir: 35 },
  'r-30': { minUI: 14000, costoObraUsdM2: 650, unitUI: 0, pctHonObra: 6.5, pAnte: 20, pPerm: 25, pEjec: 25, pDir: 30 },
  'r-31': { minUI: 10000, costoObraUsdM2: 420, unitUI: 0, pctHonObra: 6.0, pAnte: 15, pPerm: 25, pEjec: 25, pDir: 35 },
  'r-32': { minUI: 12000, costoObraUsdM2: 900, unitUI: 0, pctHonObra: 8.5, pAnte: 25, pPerm: 20, pEjec: 20, pDir: 35 },
  'r-33': { minUI: 14000, costoObraUsdM2: 1100, unitUI: 0, pctHonObra: 9.0, pAnte: 25, pPerm: 20, pEjec: 20, pDir: 35 },
  'r-34': { minUI: 16000, costoObraUsdM2: 1350, unitUI: 0, pctHonObra: 9.5, pAnte: 20, pPerm: 20, pEjec: 25, pDir: 35 },
  'r-35': { minUI: 18000, costoObraUsdM2: 1250, unitUI: 0, pctHonObra: 8.0, pAnte: 10, pPerm: 25, pEjec: 35, pDir: 30 }
};

// Un navegador que ya guardó la matriz vieja recibe los rubros y valores nuevos.
// Lo que el administrador haya editado a mano en ese navegador no se pisa.
export function actualizarMatrizGuardada(guardados) {
  if (localStorage.getItem(CLAVE_VERSION) === VERSION_MATRIZ) return guardados;
  const oficiales = new Map(INITIAL_RUBROS.map((r) => [r.id, r]));
  const vistos = new Set(guardados.map((r) => r.id));
  const actualizados = guardados.map((r) => {
    const anterior = VALORES_ANTERIORES[r.id];
    const sinEditar = anterior && Object.keys(anterior).every((k) => Number(r[k]) === anterior[k]);
    return sinEditar ? { ...oficiales.get(r.id), nombre: r.nombre, categoria: r.categoria } : r;
  });
  return [...actualizados, ...INITIAL_RUBROS.filter((r) => !vistos.has(r.id))];
}

export function marcarMatrizActualizada() {
  localStorage.setItem(CLAVE_VERSION, VERSION_MATRIZ);
}
