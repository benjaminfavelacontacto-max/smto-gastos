// src/saldosCotejo.js
// Cotejo de los gastos de los colaboradores especiales (Alejandro Olivar,
// Victor Aceves, …) contra su archivo "Saldos AAAA". Vive aparte de App.jsx
// para poder probarlo con archivos reales sin levantar la UI.
import * as XLSX from 'xlsx'

/* Parser del Excel "Saldos AAAA" usado por los colaboradores especiales.
   Cada pestaña suele traer headers Fecha|Tipo|Folio|Factura|Concepto|
   Ingreso|Egreso en alguna fila (varía por hoja: r3 a r177). Algunas
   pestañas legacy (Banamex, Intercam) tienen columna 'Desc' en vez de
   'Tipo' y sin 'Folio'; las parseamos igual aunque su folio quede
   vacío.

   Devuelve [{ sheet, fecha, tipo, folio, factura, concepto, egreso }]. */
/* Convierte la fecha cruda del Saldos (Date | número serial | string) al
   formato interno YYYY-MM-DD que usa la app para fechaCobro. */
export function saldosFechaToIso(d) {
  if (!d && d !== 0) return ''
  let dt
  if (d instanceof Date) dt = d
  else if (typeof d === 'number') dt = new Date(Date.UTC(1899, 11, 30) + d * 86400000)
  else {
    const s = String(d).trim()
    const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/)
    if (iso) return `${iso[1]}-${iso[2]}-${iso[3]}`
    const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/)
    if (dmy) {
      let [, dd, mm, yy] = dmy
      if (yy.length === 2) yy = '20' + yy
      return `${yy}-${mm.padStart(2, '0')}-${dd.padStart(2, '0')}`
    }
    return ''
  }
  if (isNaN(dt)) return ''
  const yyyy = dt.getUTCFullYear()
  const mm = String(dt.getUTCMonth() + 1).padStart(2, '0')
  const dd = String(dt.getUTCDate()).padStart(2, '0')
  return `${yyyy}-${mm}-${dd}`
}

// sheetStubs: el libro de Tesorería V1.7 conserva las fórmulas del crudo en
// Ingreso/Egreso (ej. "=6000*1.16") y, como se generó por código, viene SIN el
// valor calculado. Sin stubs SheetJS descarta esas celdas y el egreso se leía
// en 0. Con stubs llegan como { t: 'z', f } y valorCelda() las evalúa.
export const leerSaldosWorkbook = (arrayBuffer) =>
  XLSX.read(arrayBuffer, { type: 'array', cellDates: true, sheetStubs: true })

// Fórmulas aritméticas sin referencias (sólo números, + - * / % y paréntesis)
// se pueden evaluar sin Excel. Cualquier otra fórmula sin valor guardado
// queda vacía, igual que antes.
const FORMULA_ARITMETICA = /^[\d.,+\-*/()% ]+$/
const evaluarFormulaSimple = (f) => {
  const expr = String(f || '').replace(/^=/, '').trim()
  if (!expr || !FORMULA_ARITMETICA.test(expr) || expr.includes(',')) return undefined
  try {
    const n = Function(`"use strict"; return (${expr.replace(/(\d+(?:\.\d+)?)%/g, '($1/100)')})`)()
    return Number.isFinite(n) ? n : undefined
  } catch { return undefined }
}
const valorCelda = (cell) => {
  if (!cell) return undefined
  if (cell.t === 'z') return cell.f ? evaluarFormulaSimple(cell.f) : undefined
  if (cell.v === undefined && cell.f) return evaluarFormulaSimple(cell.f)
  return cell.v
}

// Acepta el ArrayBuffer del archivo o el workbook ya leído (leerSaldosWorkbook),
// para no parsear dos veces un Saldos de varios MB.
export function parseSaldosXLSX(arrayBufferOrWb) {
  const wb = arrayBufferOrWb?.SheetNames ? arrayBufferOrWb : leerSaldosWorkbook(arrayBufferOrWb)
  const rows = []
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName]
    if (!ws || !ws['!ref']) continue
    const range = XLSX.utils.decode_range(ws['!ref'])
    const getCell = (r, c) => valorCelda(ws[XLSX.utils.encode_cell({ r, c })])
    // Texto FORMATEADO de la celda (.w), con fallback al valor crudo (.v). Se
    // usa para el folio de la póliza: Excel guarda "0036234032" como número
    // 36234032 pero lo MUESTRA con ceros a la izquierda vía formato; .v los
    // perdería, .w los conserva tal como se ven.
    const getCellText = (r, c) => {
      const cell = ws[XLSX.utils.encode_cell({ r, c })]
      if (!cell) return ''
      return String(cell.w ?? valorCelda(cell) ?? '')
    }

    // Encuentra TODAS las filas de header en la pestaña. Algunos archivos
    // de Saldos apilan varias cuentas verticalmente en una sola pestaña
    // (ej. "BBVA MXN Cheques" trae Concentradora, Cheques SMTO Pesos, etc.).
    // Cada header inicia un bloque de datos que corre hasta el siguiente
    // header (o hasta el final de la pestaña).
    //
    // Sirve igual para el Saldos "crudo" y para el libro de Tesorería
    // "Saldos 2026 Nuevo V1.6/V1.7": ese trae el resumen ARRIBA de cada pestaña y
    // una sola tabla de movimientos con las mismas columnas A:G más Saldo,
    // Categoría (y Titular en Clara). Los renglones en blanco entre años se
    // saltan solos. En esas columnas extra la moneda no cuenta: la Categoría
    // de un movimiento en pesos puede decir "Traspaso Cuenta USD Bancomer".
    const headers = []
    for (let r = range.s.r; r <= range.e.r; r++) {
      const v = (c) => String(getCell(r, c) || '').trim()
      const conColumnasDeTesoreria = () => {
        for (let c = 7; c <= Math.min(range.e.c, 20); c++) {
          if (/^(SALDO|CATEGOR[IÍ]A|TITULAR)$/i.test(v(c))) return true
        }
        return false
      }
      if (v(0) === 'Fecha' && v(1) === 'Tipo' && v(2) === 'Folio' && v(3) === 'Factura') {
        headers.push({ row: r, cols: { fecha: 0, tipo: 1, folio: 2, factura: 3, concepto: 4, ingreso: 5, egreso: 6 },
          colMaxMoneda: conColumnasDeTesoreria() ? 6 : 20 })
      } else if (v(0) === 'Fecha' && (v(1) === 'Desc' || v(1) === 'Descripción') && v(3) === 'Factura') {
        headers.push({ row: r, cols: { fecha: 0, tipo: 1, folio: null, factura: 3, concepto: 4, ingreso: 5, egreso: 6 },
          colMaxMoneda: conColumnasDeTesoreria() ? 6 : 20 })
      }
    }
    if (headers.length === 0) continue

    for (let h = 0; h < headers.length; h++) {
      const { row: hRow, cols, colMaxMoneda } = headers[h]
      const endRow = h + 1 < headers.length ? headers[h + 1].row - 1 : range.e.r
      for (let r = hRow + 1; r <= endRow; r++) {
        const factura = String(getCell(r, cols.factura) || '').trim()
        // V1.6/V1.7 escriben "Sin clasificar" donde el crudo dejaba el tipo vacío:
        // no es un tipo del reporte (no debe proponerse en discrepancias).
        const tipoRaw = String(getCell(r, cols.tipo) || '').trim()
        const tipo    = /^sin clasificar$/i.test(tipoRaw) ? '' : tipoRaw
        const concepto = String(getCell(r, cols.concepto) || '').trim()
        // Skip filas completamente vacías (sin tipo, factura, ni concepto)
        if (!factura && !tipo && !concepto) continue
        // Las filas con factura 'NA' SI se conservan — el cotejo principal
        // (por factura) las ignora, pero el fallback de cotejo (por
        // proveedor + monto + año-mes) las usa para asignar banco a gastos
        // cuyo registro en Saldos no trae folio explícito.
        const folio = cols.folio !== null ? getCellText(r, cols.folio).trim() : ''
        // Detección de USD: barre TODAS las columnas del renglón en busca del
        // acrónimo USD o "dólar/dolar". Algunas pestañas marcan moneda en una
        // columna fuera del set principal (Tipo / Concepto / Factura). La
        // pestaña misma ("Monex USD Cheques", "BBVA USD Cheques") también
        // cuenta: sus renglones casi nunca repiten "USD" en las celdas.
        let moneda = /\bUSD\b/i.test(sheetName) ? 'USD' : 'MXN'
        const colMax = Math.min(range.e.c, colMaxMoneda)
        for (let c = range.s.c; c <= colMax; c++) {
          const v = String(getCell(r, c) || '').toUpperCase()
          if (/\bUSD\b|\bD[ÓO]LAR/.test(v)) { moneda = 'USD'; break }
        }
        rows.push({
          sheet:    sheetName,
          fecha:    getCell(r, cols.fecha) || '',
          tipo,
          folio,
          factura,
          concepto,
          egreso:   Number(getCell(r, cols.egreso)) || 0,
          ingreso:  Number(getCell(r, cols.ingreso)) || 0,
          moneda,
        })
      }
    }
  }
  return rows
}


const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO',
  'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']

/* Tipo de cambio USD de cada mes que contabilidad captura en el Saldos: en la
   pestaña de BBVA MXN Cheques, al pie, una fila "Tipo Cambio" con 12 valores
   (promedio del mes) alineados bajo un encabezado Enero…Diciembre. Es el T/C
   con el que contabilidad convierte el reporte (oct-2026 = 18.4), así que el
   Excel lo usa en vez del T/C de la primera factura en dólares.
   Devuelve { '01': 17.486, …, '10': 18.4 } (sólo los meses con valor). */
export function parseTipoCambioSaldos(wb) {
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName]
    if (!ws || !ws['!ref']) continue
    const range = XLSX.utils.decode_range(ws['!ref'])
    const v = (r, c) => ws[XLSX.utils.encode_cell({ r, c })]?.v
    const txt = (r, c) => String(v(r, c) ?? '').trim().toUpperCase()
    // El encabezado "Enero, Febrero, …" más ABAJO de la pestaña es la tabla del
    // año en curso (el Saldos arrastra las tablas de años anteriores arriba).
    let hdrRow = -1, colEnero = -1
    for (let r = range.e.r; r >= range.s.r && hdrRow < 0; r--) {
      for (let c = range.s.c; c < Math.min(range.e.c, 60); c++) {
        if (txt(r, c) === 'ENERO' && txt(r, c + 1) === 'FEBRERO') { hdrRow = r; colEnero = c; break }
      }
    }
    if (hdrRow < 0) continue
    // La fila "Tipo Cambio" más cercana a ese encabezado (a ±100 renglones).
    let tcRow = -1
    for (let dist = 0; dist <= 100 && tcRow < 0; dist++) {
      for (const r of [hdrRow - dist, hdrRow + dist]) {
        if (r < range.s.r || r > range.e.r) continue
        for (let c = range.s.c; c < colEnero; c++) {
          if (/^TIPO\s*(DE\s*)?CAMBIO$/.test(txt(r, c))) { tcRow = r; break }
        }
        if (tcRow >= 0) break
      }
    }
    if (tcRow < 0) continue
    const out = {}
    MESES.forEach((_, i) => {
      const n = Number(v(tcRow, colEnero + i))
      if (n > 5 && n < 50) out[String(i + 1).padStart(2, '0')] = Math.round(n * 10000) / 10000
    })
    if (Object.keys(out).length) return out
  }
  return {}
}

// Guiones Unicode que Excel/Word meten al autocorregir. "SGG‐5020" del Saldos
// trae U+2010 y sin esto no coincidía con el folio SGG5020 del CFDI.
const GUIONES_UNICODE = /[‐-―−﹘﹣－]/g

/* Normaliza una factura para comparación: sin espacios, guiones, slashes,
   puntos; uppercase. "48 3993 64000" y "48399364000" matchearán. */
export const normFactura = (s) => String(s || '')
  .replace(GUIONES_UNICODE, '-')
  .replace(/[\s\-/.]/g, '')
  .toUpperCase()

/* Normaliza un proveedor/concepto para comparación laxa: sin acentos, sólo
   A-Z0-9, uppercase. Permite buscar el proveedor del gasto dentro del
   concepto del Saldos (que suele traer el nombre embebido en texto libre). */
const normProv = (s) => String(s || '')
  .normalize('NFD').replace(/\p{Diacritic}/gu, '')
  .toUpperCase().replace(/[^A-Z0-9]/g, '')

/* Las facturas que trae el campo Factura de un renglón del Saldos. Un mismo
   pago puede cubrir varias ("A8472, CAGW000250903, 26 48 1731 6009172": agente
   aduanal + almacenaje + pedimento), y antes se normalizaba todo junto en una
   sola cadena que no coincidía con ninguna. Cada factura lleva sus claves: la
   completa y, si termina en "-N", la clave sin ese sufijo (IBG registra
   "A6446-1" el pago de la factura A6446). La completa se conserva porque hay
   folios reales que terminan así ("F-12"). */
function facturasDelRenglon(raw) {
  return String(raw || '')
    .replace(GUIONES_UNICODE, '-')
    .split(/[,;]+/)
    .map(t => t.trim())
    .filter(Boolean)
    .map(t => {
      const keys = [normFactura(t)]
      if (/-\d{1,2}$/.test(t)) {
        const sinSufijo = normFactura(t.replace(/-\d{1,2}$/, ''))
        if (sinSufijo && sinSufijo !== keys[0]) keys.push(sinSufijo)
      }
      return { raw: t, keys }
    })
    .filter(t => t.keys[0] && t.keys[0] !== 'NA')
}

/* Últimos dígitos de una factura normalizada (mínimo 3). Cubre los folios que
   el Saldos captura sin la serie o con otra: "1127" ↔ "I-1127", "371" ↔ "F371",
   "FA868" ↔ "FAC868", "FactAgr-1021049" ↔ "EFactAgr-1021049". Como coincidir
   sólo por dígitos es débil, esos candidatos exigen además monto o proveedor. */
const digitosFinales = (k) => (String(k).match(/(\d{3,})$/) || [])[1] || ''

// Cómo aparece en el concepto del Saldos un proveedor cuyo nombre fiscal no
// viene escrito (el SAT se registra como "SAT ISR Sep", "SAT ISR Ret IVA Sep").
const ALIAS_POR_RFC = {
  'SAT970701NN3': ['SAT'],
  // Secretaría de la Hacienda Pública (Jalisco): el 3% de Impuesto Sobre
  // Nómina se registra "3% ISN Sep", a veces con otro número de factura.
  'SPC130227L99': ['ISN'],
}
const aliasEnConcepto = (g, sRow) => (ALIAS_POR_RFC[String(g.rfc || '').toUpperCase()] || [])
  .some(a => new RegExp(`\\b${a}\\b`, 'i').test(`${sRow.concepto || ''} ${sRow.tipo || ''}`))

// Palabras que no identifican a un proveedor por sí solas.
const PALABRAS_GENERICAS = new Set([
  'GRUPO', 'SERVICIOS', 'SERVICIO', 'COMERCIALIZADORA', 'CORPORATIVO', 'OPERADORA',
  'DISTRIBUIDORA', 'INMOBILIARIA', 'CONSTRUCTORA', 'TRANSPORTES', 'PROMOTORA',
  'ADMINISTRADORA', 'ARRENDADORA', 'INGENIERIA', 'INDUSTRIAL', 'INTEGRADORA',
  'SECRETARIA', 'COORDINADORA', 'CONSULTORIA', 'SOLUCIONES', 'EMPRESA',
  'LIMITED', 'HOLDING', 'HOLDINGS', 'INTERNATIONAL', 'PRODUCTS', 'TECHNOLOGY',
  'TECHNOLOGIES', 'ELECTRONICS', 'ELECTRONIC', 'CORPORATION', 'COMPANY',
  'MEXICO', 'INDUSTRIES', 'SOLUTIONS', 'SYSTEMS', 'TRADING',
])

/* ¿Alguna palabra distintiva del proveedor aparece en el concepto? Para las
   facturas extranjeras la razón social casi nunca coincide con como la
   escribe el Saldos: "SCIENTIFIC TECHNOLOGY … DBA SCIENSCOPE INTERNATIONAL" es
   "ScienScope, …"; "ANA TRADING CORP., U.S.A." es "ANA Trading, …" (la
   primera palabra es corta, así que vale junto con la segunda). */
function marcaEnConcepto(proveedor, concepto) {
  const conc = normProv(concepto)
  const palabras = String(proveedor || '')
    .normalize('NFD').replace(/\p{Diacritic}/gu, '')
    .toUpperCase().split(/[^A-Z0-9]+/).filter(Boolean)
  if (palabras.length >= 2 && palabras[0].length < 5 && conc.includes(palabras[0] + palabras[1])) return true
  return palabras.some(w => w.length >= 5 && !PALABRAS_GENERICAS.has(w) && conc.includes(w))
}

// Folios que la app inventa cuando el documento no trae uno legible.
const esFolioProvisional = (k) => /^(TKT|SN|PED)/.test(k)

/* ¿El proveedor del gasto aparece en el concepto del Saldos? El Saldos casi
   nunca trae la razón social completa ("Aerovías, Envíos", "Despachos Cano,
   Ped exp…"), así que también vale su primera palabra distintiva. */
function proveedorEnConcepto(proveedor, concepto) {
  const conc = normProv(concepto)
  const prov = normProv(proveedor)
  if (prov.length >= 4 && conc.includes(prov)) return true
  const primera = String(proveedor || '')
    .normalize('NFD').replace(/\p{Diacritic}/gu, '')
    .toUpperCase().split(/[^A-Z0-9]+/).find(Boolean) || ''
  return primera.length >= 5 && !PALABRAS_GENERICAS.has(primera) && conc.includes(primera)
}

/* Total del gasto en su propia divisa: el Saldos registra el egreso en la
   moneda de la cuenta, y los CFDI en USD traen totalCFDI = 0 (el MXN se
   calcula en el Excel con el T/C), así que se compara contra el nativo. Si el
   gasto ya se prorrateó en un cotejo anterior, cuenta la factura completa. */
export const totalNativo = (g) => {
  const f = g.montosOriginales ? { ...g, ...g.montosOriginales } : g
  return Number(f.esMonedaExtranjera ? (f.montoExtranjero || f.montoUSD) : f.totalCFDI) || 0
}

/* Mes (AAAA-MM) que se está reportando: el más frecuente entre las fechas de
   factura. Cuando una factura se pagó en varias exhibiciones (anticipo en
   septiembre, liquidación en octubre; las 12 domiciliaciones de un seguro), el
   cotejo prefiere el pago que cae en este mes. */
export function mesDelReporte(lista) {
  const cuenta = new Map()
  for (const g of lista) {
    const ym = String(g.fechaFac || '').slice(0, 7)
    if (/^\d{4}-\d{2}$/.test(ym)) cuenta.set(ym, (cuenta.get(ym) || 0) + 1)
  }
  let mejor = '', n = 0
  for (const [ym, c] of cuenta) if (c > n || (c === n && ym > mejor)) { mejor = ym; n = c }
  return mejor
}

/* Puntúa un renglón del Saldos como candidato para un gasto. Decide entre
   varios renglones que traen la misma factura: folios repetidos entre
   proveedores, o la misma factura pagada en varias exhibiciones. Señales de
   más a menos decisiva:
     1. monto exacto del egreso ≈ total del gasto (±$0.01)
     2. el pago cae en el mes del reporte
     3. proveedor del gasto presente en el concepto del Saldos
     4. misma moneda (USD↔USD, MXN↔MXN)
     5. el renglón agrupa otras facturas que también están en el reporte
     6. cercanía de fecha factura↔cobro (desempate suave)
   Devuelve { score, amountMatch, provMatch } para poder marcar después si la
   colisión se resolvió por una señal fuerte (monto/proveedor) o sólo débil. */
function scoreSaldosCandidate(g, sRow, ctx = {}) {
  const gMoneda = (g.monedaCodigo || g.moneda || 'MXN').toString().toUpperCase()
  const sMoneda = (sRow.moneda || 'MXN').toString().toUpperCase()
  const gTotal  = totalNativo(g)
  const sEgreso = Number(sRow.egreso) || 0
  const amountMatch = gTotal > 0 && sEgreso > 0 && Math.abs(sEgreso - gTotal) <= 0.01
  const provMatch = proveedorEnConcepto(g.proveedor, sRow.concepto)
  const sIso = saldosFechaToIso(sRow.fecha) || ''

  const enMes = !!ctx.mes && sIso.slice(0, 7) === ctx.mes
  let score = 0
  if (amountMatch)         score += 10000
  if (enMes)               score += 6000
  if (provMatch)           score += 4000
  if (sMoneda === gMoneda) score += 1000
  score += 300 * (ctx.companeras || 0)
  const gIso = String(g.fechaFac || '').slice(0, 10)
  let dias = Infinity
  if (/^\d{4}-\d{2}-\d{2}$/.test(gIso) && /^\d{4}-\d{2}-\d{2}$/.test(sIso)) {
    const days = Math.abs(new Date(gIso + 'T00:00:00Z') - new Date(sIso + 'T00:00:00Z')) / 86400000
    if (!Number.isNaN(days)) { dias = days; score += Math.max(0, 200 - days) }
  }
  return { score, amountMatch, provMatch, enMes, dias }
}

/* Cotejo: por cada gasto busca el renglón del Saldos con la misma factura
   (o, si no, con los mismos dígitos finales + monto/proveedor), MISMO AÑO.
   Un renglón que paga varias facturas puede vincular a un gasto por cada una.
   Devuelve los matched, sin-match por ambos lados, y marca las discrepancias
   de tipo para que el usuario decida. */
export function cotejarConSaldos(saldosRows, lista) {
  // 1) Conjunto de años presentes en los gastos
  const gastoYears = new Set()
  lista.forEach(g => {
    const y = String(g.fechaFac || '').slice(0, 4)
    if (/^\d{4}$/.test(y)) gastoYears.add(y)
  })

  // 2) Filtrar Saldos: solo renglones cuyo año esté en el set de gastos.
  //    Si los gastos no tienen año detectable, cae al comportamiento previo.
  const filterByYear = gastoYears.size > 0
  const filteredSaldos = filterByYear
    ? saldosRows.filter(row => {
        const yearStr = (saldosFechaToIso(row.fecha) || '').slice(0, 4)
        return /^\d{4}$/.test(yearStr) && gastoYears.has(yearStr)
      })
    : saldosRows

  // 3) Índices por factura normalizada y por dígitos finales → { idx, f }
  //    (renglón + posición de la factura dentro del renglón). Las filas con
  //    factura 'NA' (nóminas/comisiones) no entran: el fallback de abajo las
  //    usa por proveedor + monto.
  const facturasPorRenglon = filteredSaldos.map(row => facturasDelRenglon(row.factura))
  const byFactura = new Map()
  const byDigitos = new Map()
  const largas = []   // claves de 10+ caracteres, para folios truncados

  const push = (map, k, v) => { if (!map.has(k)) map.set(k, []); map.get(k).push(v) }
  facturasPorRenglon.forEach((facturas, idx) => {
    facturas.forEach((fac, f) => {
      for (const k of fac.keys) push(byFactura, k, { idx, f })
      const dig = digitosFinales(fac.keys[fac.keys.length - 1])
      if (dig) push(byDigitos, dig, { idx, f })
      if (fac.keys[0].length >= 10) largas.push({ key: fac.keys[0], idx, f })
    })
  })

  const facturasDelReporte = new Set(lista.map(g => normFactura(g.noFactura)).filter(Boolean))
  const mes = mesDelReporte(lista)
  // Cada factura de cada renglón se consume una sola vez (`idx#f`); un renglón
  // con 3 facturas puede vincular hasta 3 gastos.
  const usados = new Set()
  const renglonUsado = new Set()

  const matched = []
  const sinMatchGastos = []

  // 4) Match eligiendo el MEJOR candidato libre. Primero por factura exacta;
  //    si no hay, por dígitos finales, y al final por folio truncado (el
  //    Saldos cortó "26 48 3450 6002815" a "26 48 3450 600"). Los dos últimos
  //    sólo cuentan con monto o proveedor (o, el truncado, con otra factura
  //    del mismo pago en el reporte).
  lista.forEach((g) => {
    const k = normFactura(g.noFactura)
    const exactos = k ? (byFactura.get(k) || []) : []
    // Estos sólo se evalúan si la factura exacta no dio (o sus candidatos se
    // descartaron: A6467 exacto estaba en un pago de agosto de otro emisor y
    // el pago real viene como "6467-1").
    const porDigitos = digitosFinales(k) ? (byDigitos.get(digitosFinales(k)) || []) : []
    const truncados = k.length >= 10
      ? largas.filter(x => x.key.length < k.length && k.startsWith(x.key)) : []

    let elegido, best = null, candidatosUsados = [], modoElegido = '', elegidoPorAlias = false
    const evaluar = (cands, modo) => {
      const vistos = new Set()
      for (const c of cands) {
        const key = `${c.idx}#${c.f}`
        if (usados.has(key) || vistos.has(key)) continue
        vistos.add(key)
        const facturas = facturasPorRenglon[c.idx]
        const companeras = facturas.filter((fac, j) =>
          j !== c.f && fac.keys.some(x => facturasDelReporte.has(x))).length
        const cand = scoreSaldosCandidate(g, filteredSaldos[c.idx], { mes, companeras })
        const fuerte = cand.amountMatch || cand.provMatch
        if (modo === 'digitos' && !fuerte) continue
        if (modo === 'truncado' && !fuerte && !companeras) continue
        if (modo === 'concepto') {
          // El folio del gasto (a menudo el PO que leyó el OCR) viene escrito
          // en el concepto del pago ("ICT, P00761 Stencil Inspection…"), o el
          // monto es exacto en la misma moneda y el concepto nombra al proveedor.
          const sRow = filteredSaldos[c.idx]
          const folioEnConcepto = k.length >= 5 && !esFolioProvisional(k) && normProv(sRow.concepto).includes(k)
          const mismaMoneda = (sRow.moneda || 'MXN') === (g.monedaCodigo || g.moneda || 'MXN').toString().toUpperCase()
          const porMarca = cand.amountMatch && mismaMoneda && marcaEnConcepto(g.proveedor, sRow.concepto)
          const porAlias = cand.amountMatch && mismaMoneda && aliasEnConcepto(g, sRow)
          if (!folioEnConcepto && !porMarca && !porAlias) continue
          if (!best || cand.score > best.score) elegidoPorAlias = porAlias && !folioEnConcepto && !porMarca
        }
        // Un renglón que agrupa varias facturas puede traer el MISMO folio de
        // otro emisor (los folios son por emisor): A6467 de IBG aparecía en un
        // pago de agosto a otro agente aduanal, dos meses antes de la factura.
        // Se acepta si además cae en el mes del reporte, cerca de la fecha de
        // la factura, o con monto/proveedor.
        if (facturas.length > 1 && !fuerte && !cand.enMes && !(cand.dias <= 45)) continue
        if (!best || cand.score > best.score) { best = cand; elegido = c }
      }
      if (elegido && !modoElegido) { candidatosUsados = cands; modoElegido = modo }
    }
    evaluar(exactos, 'exacto')
    if (!elegido) evaluar(porDigitos, 'digitos')
    if (!elegido) evaluar(truncados, 'truncado')
    // Nóminas, movimientos del banco y renglones sin factura ("N/A") no
    // entran a este último intento: se vincularían por monto + nombre y
    // tomarían como factura una referencia interna del Saldos.
    const sinFacturaPropia = g.esNomina || g.esMovimientoBanco || !k || k === 'NA'
    if (!elegido && !sinFacturaPropia) {
      // Último intento: renglones de UNA factura cuyo concepto delata al gasto.
      const porConcepto = []
      facturasPorRenglon.forEach((facturas, idx) => {
        if (facturas.length === 1) porConcepto.push({ idx, f: 0 })
      })
      evaluar(porConcepto, 'concepto')
      // Para exhibiciones sólo cuentan los renglones que pasaron el filtro.
      if (elegido) {
        const fac = facturasPorRenglon[elegido.idx][0].keys[0]
        candidatosUsados = porConcepto.filter(c => facturasPorRenglon[c.idx][0].keys[0] === fac)
      }
    }

    if (!elegido) {
      sinMatchGastos.push(g)
      return
    }
    usados.add(`${elegido.idx}#${elegido.f}`)
    renglonUsado.add(elegido.idx)
    const sRow = filteredSaldos[elegido.idx]
    // Aduana: una factura (pedimento, honorarios del agente) a menudo se paga
    // en más de un movimiento — p.ej. el pedimento 26 48 3450 6002791 va en
    // 0063230059 junto con ISSA 53460 y su diferencia de $16 en 0090831011.
    // Contabilidad pone TODAS las pólizas separadas por coma, así que se
    // suman los demás pagos de esta factura en el mismo mes, y esos renglones
    // quedan vinculados (ya no salen como sobrantes ni como movimientos).
    const polizasExtra = []
    const esAduana = (t) => sinAcentos(t) === 'ADUANA'
    if (esAduana(g.tipo) || esAduana(sRow.tipo)) {
      const ym = (saldosFechaToIso(sRow.fecha) || '').slice(0, 7)
      const vistos = new Set([elegido.idx])
      for (const c of candidatosUsados) {
        if (vistos.has(c.idx) || usados.has(`${c.idx}#${c.f}`)) continue
        vistos.add(c.idx)
        const otro = filteredSaldos[c.idx]
        if (!esAduana(otro.tipo) || (saldosFechaToIso(otro.fecha) || '').slice(0, 7) !== ym) continue
        usados.add(`${c.idx}#${c.f}`)
        renglonUsado.add(c.idx)
        const pol = String(otro.folio || '').trim()
        if (esPolizaBancaria(pol) && pol !== String(sRow.folio || '').trim() && !polizasExtra.includes(pol)) polizasExtra.push(pol)
      }
    }
    const tipoDiffers = !!sRow.tipo && !!g.tipo &&
      sRow.tipo.toLowerCase() !== g.tipo.toLowerCase()
    // Colisión = había más de un renglón del Saldos con este mismo número de
    // factura. La marcamos (y si se ancló por una señal fuerte) para que el
    // usuario pueda verificar en el modal que se vinculó la correcta.
    const renglonesCandidatos = new Set(candidatosUsados.map(c => c.idx))
    const facturaColision = renglonesCandidatos.size > 1
    const colisionResuelta = best.amountMatch || best.provMatch
    matched.push({
      gastoId: g.id, gasto: g, saldosRow: sRow, tipoDiffers, facturaColision, colisionResuelta,
      // El egreso del renglón sólo equivale al pago de ESTA factura cuando el
      // renglón no agrupa otras; si agrupa, el monto es de todo el grupo.
      multiFactura: facturasPorRenglon[elegido.idx].length > 1,
      // Cuántos pagos de SÓLO esta factura hay en el Saldos. Con 2+ es un pago
      // en exhibiciones (anticipo + liquidación, 12 domiciliaciones) y el
      // reporte lleva la parte de este pago; con uno solo, una diferencia de
      // monto es sólo eso (descuento, redondeo) y no se prorratea.
      exhibiciones: [...renglonesCandidatos].filter(i => facturasPorRenglon[i].length === 1).length,
      // Si se encontró por el concepto, el folio que leyó el OCR no era el de
      // la factura (era el PO o un provisional TKT-): se usa el del Saldos.
      // (Por alias no: el ISN conserva su folio; el Saldos lo trae con otro.)
      // Por dígitos, sólo si el Saldos trae el folio MÁS completo que el gasto
      // ("INV108378" vs el "108378" que leyó el OCR). Si lo trae más corto
      // ("1127" vs la factura "I-1127") se conserva el del CFDI.
      facturaSaldos: (() => {
        const fac = facturasPorRenglon[elegido.idx][elegido.f]
        if (!fac || /^[A-Z]+\d*\/\d{4}\//i.test(fac.raw)) return null
        if (modoElegido === 'concepto') return elegidoPorAlias ? null : fac.raw
        if (modoElegido === 'digitos' && fac.keys[0].length > k.length && fac.keys[0].endsWith(k)) return fac.raw
        return null
      })(),
      polizasExtra,
    })
  })

  // 5) FALLBACK match: para gastos que no encontraron factura en el Saldos,
  //    intenta matchear contra los renglones con factura='NA' (o vacía) por
  //    PROVEEDOR + MONTO + AÑO-MES. Cubre el caso donde el Saldos no tiene
  //    el folio de la factura pero sí registra el movimiento del banco.
  const stillSinMatch = []
  for (const g of sinMatchGastos) {
    const gProv = normProv(g.proveedor)
    const gTotal = totalNativo(g)
    const alias = ALIAS_POR_RFC[String(g.rfc || '').toUpperCase()] || []
    if (gProv.length < 8 && !(gTotal > 0 && alias.length)) { stillSinMatch.push(g); continue }
    const gYM = String(g.fechaFac || '').slice(0, 7)

    let foundIdx = -1
    for (let i = 0; i < filteredSaldos.length; i++) {
      if (renglonUsado.has(i)) continue
      const row = filteredSaldos[i]
      if (facturasPorRenglon[i].length) continue  // solo filas sin factura clara
      const rowYM = (saldosFechaToIso(row.fecha) || '').slice(0, 7)
      if (rowYM && gYM && rowYM !== gYM) continue
      const concNorm = normProv(row.concepto)
      const montoIgual = gTotal > 0 && Math.abs((Number(row.egreso) || 0) - gTotal) <= 0.01
      // Proveedor: la razón social completa en el concepto o, sólo si el monto
      // es exacto, un alias conocido ("SAT ISR Sep"). No vale la primera
      // palabra: en nóminas es el nombre de pila y hay varios "David".
      const provOk = (gProv.length >= 8 && concNorm.includes(gProv)) || (montoIgual &&
        alias.some(a => new RegExp(`\\b${a}\\b`, 'i').test(row.concepto || '')))
      if (!provOk) continue
      // Tolera diferencia de ±$0.01 para evitar problemas de redondeo.
      if (gTotal > 0 && !montoIgual) continue
      foundIdx = i
      break
    }

    if (foundIdx === -1) { stillSinMatch.push(g); continue }
    renglonUsado.add(foundIdx)
    const sRow = filteredSaldos[foundIdx]
    const tipoDiffers = !!sRow.tipo && !!g.tipo &&
      sRow.tipo.toLowerCase() !== g.tipo.toLowerCase()
    matched.push({ gastoId: g.id, gasto: g, saldosRow: sRow, tipoDiffers, multiFactura: false, exhibiciones: 1 })
  }
  sinMatchGastos.length = 0
  sinMatchGastos.push(...stillSinMatch)

  const sinMatchSaldos = filteredSaldos.filter((_, idx) => !renglonUsado.has(idx))
  return { matched, sinMatchGastos, sinMatchSaldos }
}

// Campos de monto que se prorratean cuando el banco pagó sólo una parte.
const CAMPOS_MXN = ['importe', 'iva', 'isrTrasladado', 'ishIeps', 'retencionISR',
  'retencionIVA', 'retenciones', 'totalCFDI', 'subtotal']
const CAMPOS_EXT = ['importeUSD', 'ivaUSD', 'retencionesUSD', 'montoExtranjero', 'montoUSD']
const r2 = (n) => Math.round((Number(n) || 0) * 100) / 100

/* Ajusta los montos de un gasto al pago que registró el Saldos.

   Si el renglón paga SÓLO esta factura y el egreso no coincide con su total,
   `cobroSaldos` guarda cobrado vs facturado para las columnas COBRADO /
   FACTURADO / DIFERENCIA del Excel. Si además la factura se pagó en varias
   exhibiciones (2+ pagos en el Saldos: anticipo 30% + liquidación, 12
   domiciliaciones de un seguro), el reporte lleva lo que se pagó en ESTE
   pago, así que los montos se prorratean al egreso. Con un solo pago (Total
   Play cobró 1,298 de 1,378.65) no se prorratea: sólo se marca la diferencia.

   Los montos originales se guardan en `montosOriginales`, así que volver a
   cotejar parte siempre de la factura completa (no prorratea dos veces). */
export function aplicarCobroSaldos(g, m) {
  const base = g.montosOriginales || null
  const original = { ...g, ...(base || {}) }
  const limpio = { ...original, montosOriginales: undefined, cobroSaldos: null }
  const egreso = r2(m?.saldosRow?.egreso)
  const facturado = r2(totalNativo(original))
  if (!m || m.multiFactura || egreso <= 0 || facturado <= 0 || Math.abs(egreso - facturado) <= 0.01) {
    return limpio
  }
  const ext = !!original.esMonedaExtranjera
  const moneda = (original.monedaCodigo || original.moneda || 'MXN').toString().toUpperCase()
  const exhibiciones = m.exhibiciones ?? 1
  const parcial = egreso < facturado && exhibiciones >= 2
  const cobroSaldos = { cobrado: egreso, facturado, moneda, parcial }
  if (!parcial) return { ...limpio, cobroSaldos }

  const ratio = egreso / facturado
  const campos = ext ? CAMPOS_EXT : CAMPOS_MXN
  const snapshot = {}
  const out = { ...limpio, cobroSaldos }
  for (const c of [...CAMPOS_MXN, ...CAMPOS_EXT]) {
    if (original[c] !== undefined) snapshot[c] = original[c]
  }
  for (const c of campos) {
    if (typeof original[c] === 'number') out[c] = r2(original[c] * ratio)
  }
  // El residuo del redondeo va al importe para que el TOTAL del Excel
  // (importe + IVA + IEPS − retenciones) sea exactamente el egreso.
  if (ext) {
    out.montoExtranjero = egreso
    if (original.montoUSD) out.montoUSD = egreso
    out.importeUSD = r2(egreso - (out.ivaUSD || 0) + (out.retencionesUSD || 0))
  } else {
    out.totalCFDI = egreso
    out.importe = r2(egreso - (out.iva || 0) - (out.ishIeps || 0) + (out.retenciones || 0))
  }
  out.montosOriginales = snapshot
  return out
}

// ── Movimientos del banco sin factura ──────────────────────────────────────
// Renglones del Saldos que contabilidad captura a mano en el reporte de
// Alejandro Olivar porque no traen CFDI: comisiones bancarias, pagos de
// crédito, fondo de ahorro, regalías, préstamos de nómina, no comprobados,
// IMSS, ISR, Telcel. Cada tipo del Saldos se convierte como lo hace contabilidad.
//   marcado: entra seleccionado en el modal; iva: el egreso incluye IVA 16 %.
const MOVIMIENTOS_POR_TIPO = {
  'COMISIONES':      { tipo: 'Comisiones Banco', iva: true,  marcado: true, formaPago: '99' },
  'COMISION':        { tipo: 'Comisiones Banco', iva: true,  marcado: true, formaPago: '99' },
  'PAGO PRESTAMO':   { tipo: 'Pago Crédito',     iva: false, marcado: true },
  'PAGO CREDITO':    { tipo: 'Pago Crédito',     iva: false, marcado: true },
  'FONDO DE AHORRO': { tipo: 'Fondo de Ahorro',  iva: false, marcado: true },
  'REGALIAS':        { tipo: 'Regalías',         iva: false, marcado: true },
  'REGALIA':         { tipo: 'Regalías',         iva: false, marcado: true },
  'PRESTAMO NOMINA': { tipo: 'Préstamo Nómina',  iva: false, marcado: true },
  'NO COMPROBADO':   { tipo: 'No Comprobado',    iva: false, marcado: true },
  'ISR':             { tipo: 'ISR',              iva: false, marcado: true },
  'CELULAR':         { tipo: 'Celular',          iva: true,  marcado: true },
  // Cuotas obrero-patronales: contabilidad las captura con la línea de
  // captura del Saldos como FACTURA (hoja de octubre: 186462, 232,926.47).
  'IMSS':            { tipo: 'IMSS',             iva: false, marcado: true, conFactura: true },
}
// Nunca se proponen: la nómina la agrega "Agregar Nómina"; traspasos entre
// cuentas propias, bonos y devoluciones no son gasto del reporte.
const TIPOS_EXCLUIDOS = /^(N[OÓ]MINA|TRASPASO|BONOS?|DEVOLUCI[OÓ]N|PAGO)$|^N[OÓ]MINA\b/i

const sinAcentos = (s) => String(s || '').normalize('NFD').replace(/\p{Diacritic}/gu, '').toUpperCase().trim()

// Proveedor fijo por tipo / cuenta, como lo captura contabilidad.
const BANCO_DE_CUENTA = [
  [/^BBVA/i,  { proveedor: 'BBVA BANCOMER', rfc: 'BBA830831LJ2' }],
  [/^MONEX/i, { proveedor: 'BANCO MONEX',   rfc: 'BMI9704113PA' }],
]
const ACREEDORES = [
  [/KONFIO/i, { proveedor: 'RED AMIGO DAL', rfc: 'RAD130627IH2' }],
  [/BBVA/i,   { proveedor: 'BBVA BANCOMER', rfc: 'BBA830831LJ2' }],
  [/MONEX/i,  { proveedor: 'BANCO MONEX',   rfc: 'BMI9704113PA' }],
]
const SMTO     = { proveedor: 'SMTO ENGINEERING', rfc: 'SEN1504132C9' }
const SAT      = { proveedor: 'SERVICIO DE ADMINISTRACIÓN TRIBUTARIA', rfc: 'SAT970701NN3' }
const TELCEL   = { proveedor: 'RADIOMOVIL DIPSA', rfc: 'RDI841003QJ4' }

/* Quién recibió el pago. Para comisiones y créditos es el banco; para el
   resto se busca el nombre del concepto ("David Eliseo, Préstamo de Nómina",
   "IBG International, Depósito Duplicado…", "Mediación Alejandro Olivar")
   primero en el roster de empleados y luego entre los proveedores del reporte
   (para tomar su RFC y razón social). */
function beneficiario(sRow, regla, lista, buscarEmpleado) {
  const sheet = String(sRow.sheet || '')
  const conc = String(sRow.concepto || '')
  const banco = BANCO_DE_CUENTA.find(([re]) => re.test(sheet))?.[1]
  if (regla?.tipo === 'Comisiones Banco') return banco || { proveedor: sheet.split(/\s+/)[0].toUpperCase(), rfc: '' }
  if (regla?.tipo === 'Pago Crédito') return ACREEDORES.find(([re]) => re.test(conc))?.[1] || banco || { proveedor: conc.toUpperCase(), rfc: '' }
  if (regla?.tipo === 'Fondo de Ahorro') return SMTO
  // Así lo capturó contabilidad en octubre 2026 (en junio usó al IMSS,
  // IMS421231I45): se puede corregir en el modal con "Editar".
  if (regla?.tipo === 'IMSS') return SMTO
  if (regla?.tipo === 'ISR' || /\bSAT\b/i.test(conc)) return SAT
  if (regla?.tipo === 'Celular' || /RADIOMOVIL|TELCEL/i.test(conc)) return TELCEL

  const antesDeComa = conc.split(',')[0].trim()
  const sinPrimera = conc.replace(/^\S+\s+/, '').split(',')[0].trim()
  for (const nombre of [antesDeComa, sinPrimera]) {
    const emp = nombre && buscarEmpleado ? buscarEmpleado(nombre) : null
    if (emp) return { proveedor: emp.nombre, rfc: emp.rfc }
  }
  const clave = normProv(antesDeComa)
  if (clave.length >= 4) {
    const g = lista.find(x => normProv(x.proveedor).startsWith(clave))
    if (g) return { proveedor: String(g.proveedor).toUpperCase(), rfc: g.rfc || '' }
  }
  return { proveedor: antesDeComa.toUpperCase(), rfc: '' }
}

const claveMovimiento = (r) =>
  `MOV|${r.sheet}|${saldosFechaToIso(r.fecha)}|${String(r.folio || '').trim()}|${r.egreso}|${String(r.concepto || '').trim()}`

// El "Folio" del Saldos a veces es una referencia contable interna
// ("FACTU/2026/10/0068", "BNK1/2026/00059"), no una póliza bancaria.
const esPolizaBancaria = (f) => !!f && f.toUpperCase() !== 'NA' && !/^[A-Z]+\d*\/\d{4}\//i.test(f)

/* Propone los movimientos del mes `mes` (AAAA-MM) de las cuentas de cheques
   que NO están vinculados a ningún gasto del reporte. Devuelve
   [{ key, marcado, grupo, origen, gasto }] — `gasto` ya con la forma de un
   renglón de la app (sin id). Los que ya se agregaron antes (misma clave)
   regresan con `yaAgregado: true` para no duplicarlos. */
export function movimientosSinFactura(saldosRows, lista, { mes, tcUSD = 0, buscarEmpleado } = {}) {
  const { sinMatchSaldos } = cotejarConSaldos(saldosRows, lista)
  const libres = new Set(sinMatchSaldos)
  const delMes = saldosRows.filter(r =>
    libres.has(r) &&
    (Number(r.egreso) || 0) > 0 &&
    /CHEQUES/i.test(String(r.sheet || '')) &&
    (saldosFechaToIso(r.fecha) || '').slice(0, 7) === mes &&
    !TIPOS_EXCLUIDOS.test(String(r.tipo || '').trim()))

  // Fondo de ahorro: el Saldos lo registra dos veces el mismo día — los USD que
  // salen de Monex USD y el traspaso en pesos de Monex MXN. Contabilidad lo
  // captura UNA vez: banco/póliza de la cuenta USD, importe en pesos exacto.
  const esFondo = (r) => sinAcentos(r.tipo) === 'FONDO DE AHORRO'
  const fondosMXN = delMes.filter(r => esFondo(r) && r.moneda !== 'USD')
  const usadosMXN = new Set()
  const pesosDelFondo = new Map()
  for (const r of delMes) {
    if (!esFondo(r) || r.moneda !== 'USD') continue
    const par = fondosMXN.find(x => !usadosMXN.has(x) &&
      saldosFechaToIso(x.fecha) === saldosFechaToIso(r.fecha))
    if (par) { usadosMXN.add(par); pesosDelFondo.set(r, Number(par.egreso) || 0) }
  }

  // Un mismo documento pagado en varias transferencias el mismo día (Regalías
  // 13-oct: 20,000 + 180,000 con la misma factura) va en un solo renglón.
  // Movimientos idénticos (dos comisiones de 34.80 USD el mismo día) son
  // renglones distintos: la clave lleva su número de aparición (#1, #2…), que
  // es estable entre corridas y evita duplicarlos al volver a agregar.
  const grupos = new Map()
  const vistas = new Map()
  for (const r of delMes) {
    if (usadosMXN.has(r)) continue
    const base = claveMovimiento(r)
    const n = (vistas.get(base) || 0) + 1
    vistas.set(base, n)
    r._movKey = `${base}#${n}`
    const fac = normFactura(r.factura)
    const k = fac && fac !== 'NA'
      ? `${r.sheet}|${saldosFechaToIso(r.fecha)}|${sinAcentos(r.tipo)}|${fac}`
      : r._movKey
    if (!grupos.has(k)) grupos.set(k, [])
    grupos.get(k).push(r)
  }

  const yaEnReporte = new Set(lista.map(g => g.movKey).filter(Boolean))
  const out = []
  for (const rows of grupos.values()) {
    const r = rows[0]
    const key = rows.map(x => x._movKey).join('+')
    const regla = MOVIMIENTOS_POR_TIPO[sinAcentos(r.tipo)]
    const egreso = r2(rows.reduce((s, x) => s + (Number(x.egreso) || 0), 0))
    const fecha = saldosFechaToIso(r.fecha)
    const folios = [...new Set(rows.map(x => String(x.folio || '').trim()).filter(esPolizaBancaria))]
    const { proveedor, rfc } = beneficiario(r, regla, lista, buscarEmpleado)
    const usd = r.moneda === 'USD'
    const pesos = pesosDelFondo.get(r) || 0
    const conIva = !!regla?.iva
    const base = conIva ? r2(egreso / 1.16) : egreso
    const iva = r2(egreso - base)
    const concepto = regla?.tipo === 'Comisiones Banco' && usd ? 'Comisiones pago en USD'
      : regla?.tipo === 'Préstamo Nómina' ? 'Préstamo Nómina'
      // "Pago IMSS-Infonavit Sep" → "Pago de cuotas obrero patronales Sep"
      : regla?.tipo === 'IMSS' ? `Pago de cuotas obrero patronales ${(String(r.concepto || '').match(/\b(Ene|Feb|Mar|Abr|May|Jun|Jul|Ago|Sep|Oct|Nov|Dic)\w*\s*$/i) || [''])[0]}`.trim()
      : String(r.concepto || '').trim()

    const gasto = {
      rfc, proveedor,
      tipo: regla?.tipo || String(r.tipo || '').trim(),
      noFactura: regla?.conFactura && !['', 'NA'].includes(normFactura(r.factura)) ? String(r.factura).trim() : 'N/A',
      fechaFac: fecha, fechaCobro: fecha,
      concepto,
      isrTrasladado: 0, ishIeps: 0, retencionISR: 0, retencionIVA: 0, retenciones: 0,
      propinaPorcentaje: 0, montoPropina: 0, montoPropinaOriginal: 0,
      formaPago: regla?.formaPago || '03',
      tienePDF: false, pdfFile: null, xmlFile: null,
      hizoMatch: false, validado: false, esTicket: false,
      esMovimientoBanco: true, movKey: key,
      polizaNumero: folios.join(', ') || 'N/A',
      banco: String(r.sheet || '').trim().replace(/\s+/g, ' '),
    }
    if (usd && pesos > 0) {
      // Fondo de ahorro con su traspaso en pesos: MXN exacto + USD informativo.
      Object.assign(gasto, {
        importe: pesos, iva: 0, totalCFDI: pesos, montoFacturado: pesos,
        montoUSD: egreso, montoExtranjero: 0, importeUSD: 0, ivaUSD: 0, retencionesUSD: 0,
        tipoCambio: Math.round((pesos / egreso) * 10000) / 10000,
        moneda: 'MXN', monedaCodigo: 'MXN', esMonedaExtranjera: false,
      })
    } else if (usd) {
      // En dólares: el Excel lo convierte con la celda de T/C (como un CFDI USD).
      Object.assign(gasto, {
        importe: 0, iva: 0, totalCFDI: 0, montoFacturado: egreso,
        montoUSD: egreso, montoExtranjero: egreso, importeUSD: base, ivaUSD: iva, retencionesUSD: 0,
        tipoCambio: tcUSD || 0, moneda: 'USD', monedaCodigo: 'USD', esMonedaExtranjera: true,
      })
    } else {
      Object.assign(gasto, {
        importe: base, iva, totalCFDI: egreso, montoFacturado: egreso,
        montoUSD: 0, montoExtranjero: 0, importeUSD: 0, ivaUSD: 0, retencionesUSD: 0,
        tipoCambio: 0, moneda: 'MXN', monedaCodigo: 'MXN', esMonedaExtranjera: false,
      })
    }
    out.push({
      key,
      marcado: !!regla,
      yaAgregado: yaEnReporte.has(key),
      grupo: gasto.tipo,
      origen: { sheet: r.sheet, fecha, concepto: rows.map(x => x.concepto).join(' + '), egreso, moneda: usd ? 'USD' : 'MXN', partes: rows.length },
      gasto,
    })
  }
  // Primero los que contabilidad agrega siempre, luego los opcionales; por fecha.
  return out.sort((a, b) => (b.marcado - a.marcado) || a.grupo.localeCompare(b.grupo) || a.origen.fecha.localeCompare(b.origen.fecha))
}

// ── Ingresos del mes ───────────────────────────────────────────────────────
// Depósitos de las cuentas de cheques del Saldos que contabilidad captura en la
// hoja "Ingresos" del reporte de Alejandro Olivar: cobros a clientes (la
// factura emitida viene en el concepto: "Fact N0465"), devoluciones, intereses
// y préstamos. Traspasos entre cuentas propias y venta de bonos no son ingreso.
// Clientes y RFC tal como los registra contabilidad (hojas de junio y octubre
// 2026). El primero que coincide gana: los más específicos van antes.
const CLIENTES_INGRESOS = [
  [/ANA TRADING/,                         'ANA TRADING CORP USA', 'NA'],
  [/\bBCS\b/,                             'BCS-AIS ENSAMBLES MEXICO', 'TRW851211KD0', 'Consultoría'],
  [/CARPLASTIC/,                          'CARPLASTIC', 'CAR8706226L8', 'Soldadura'],
  [/CELESTICA/,                           'CELESTICA DE MONTERREY', 'CMO980416B81'],
  [/COMPUTIME/,                           'COMPUTIME MEXICANA SOLUCIONES DE CONTROL', 'CMS210614SU8', 'Partes'],
  [/\bCODEX\b|COORDINADORA Y DISENO/,     'COORDINADORA Y DISEÑO EN SOLUCIONES DE COMERCIO EXTERIOR', 'CDS041216MS3'],
  [/COPELAND/,                            'COPELAND COMFORT CONTROL LP', 'NA', 'Consultoría'],
  [/DESPACHOS CANO/,                      'DESPACHOS CANO', 'DCA140206116'],
  [/DIEHL/,                               'DIEHL CONTROLS MEXICO', 'DCM030212ET4', 'Soldadura'],
  [/\bDIRAM\b/,                           'DIRAM', 'DIR930703GJ4', 'Partes'],
  [/ESSEMTEC/,                            'ESSEMTEC USA LLC', 'NA'],
  [/FANCORT/,                             'FANCORT INDUSTRIES INC', 'NA', 'Comisiones'],
  [/FLEX\w*\s+(MANUFACTURING\s+)?(AGUASCALIENTES|AGS)\b/, 'FLEXTRONICS MANUFACTURING AGUASCALIENTES', 'FMA000705HF9', 'Consultoría'],
  [/FLEX\w*\s+MANUFACTURING/,             'FLEXTRONICS MANUFACTURING MEX', 'FMM9803095R4', 'Consultoría'],
  [/FLEX\w*\s+TECHNOLOGIES/,              'FLEXTRONICS TECHNOLOGIES MÉXICO', 'SMM840503FQ4', 'Consultoría'],
  [/FORNEY/,                              'FORNEY CORPORATION', 'NA', 'Equipo'],
  [/FORSA/,                               'FORSA EXPRESS GUADALAJARA', 'FEG770328531'],
  [/\bGPV\b/,                             'GPV AMERICAS MEXICO', 'GAM1606067K7', 'Partes'],
  [/HOTELERA DE APODACA/,                 'HOTELERA DE APODACA', 'HAP9504215L5'],
  [/\bIBG\b/,                             'IBG INTERNATIONAL SERVICES', 'IIS150121NE2'],
  [/\bICT\b/,                             'ICT HOLDING CO LTD', 'NA', 'Consultoría'],
  [/INGRASYS/,                            'INGRASYS TECHNOLOGY MEXICO', 'ITM210713AC0', 'Consultoría'],
  [/\bISSA\b|INTEGRADORA DE SISTEMAS/,    'INTEGRADORA DE SISTEMAS Y SERVICIOS ADUANALES', 'ISS1004216Z9'],
  [/JABIL\s+(CIRCUIT\s+)?(DE\s+)?(CHIHUAHUA|CHIH)\b/, 'JABIL CIRCUIT DE CHIHUAHUA', 'JCC000904KK2'],
  [/JABIL\s+(DE\s+)?(MONTERREY|MTY)\b/,   'JABIL MONTERREY', 'JMO190130T20', 'Consultoría'],
  [/JABIL/,                               'JABIL CIRCUIT DE MEXICO', 'JCM9701315Q6'],
  [/LEVITON/,                             'LEVITON DE MEXICO', 'LME0003157U2', 'Consultoría'],
  [/LPKF/,                                'LPKF LASER & ELECTRONICS', 'NA'],
  [/MAGNA/,                               'MAGNA ELECTRONICS INC', 'NA', 'Equipo'],
  [/MARELLI/,                             'MARELLI TOLUCA MEXICO', 'MMT150304BD1', 'Partes'],
  [/MELECS/,                              'MELECS ELECTRONICS QUERETARO', 'PEQ100716IY9'],
  [/METHODE/,                             'METHODE MEXICO', 'MME0108031L3', 'Consultoría'],
  [/MEXKET/,                              'MEXKET', 'MEX201118673', 'Partes'],
  [/ML\s*&\s*S/,                          'ML&S MEXICO', 'TDU160412UL6', 'Soldadura'],
  [/MOLEX/,                               'MOLEX DE MEXICO', 'MME730507RR8', 'Partes'],
  [/MOTORES ELECTRICOS/,                  'MOTORES ELECTRICOS SUMERGIBLES DE MEXICO', 'MES0204122KA', 'Partes'],
  [/OPERADORA FALCON|XEPELIN/,            'OPERADORA FALCON', 'OFA200317L26', 'Préstamo'],
  [/\bPCE\b|PARAGON/,                     'PCE PARAGON SOLUTIONS (MEXICO)', 'PPS080118T23', 'Consultoría'],
  [/PLEXUS CORP/,                         'PLEXUS CORP', 'NA', 'Partes'],
  [/PLEXUS/,                              'PLEXUS ELECTRONICA', 'PEL000523L12', 'Consultoría'],
  [/PREEN/,                               'PREEN POWER', 'NA', 'Consultoría'],
  [/REFIEL/,                              'REFIEL', 'REF2208125E6'],
  [/ROCKWELL/,                            'ROCKWELL AUTOMATION MONTERREY MANUFACTURING', 'RAM070918578'],
  [/SANMINA/,                             'SANMINA-SCI SYSTEMS DE MEXICO', 'SSM950412Q42'],
  [/SCIENTIFIC ATLANTA/,                  'SCIENTIFIC ATLANTA DE MEXICO', 'SAM950112FU2', 'Consultoría'],
  [/SERENDIPITY/,                         'SERENDIPITY', 'NA', 'Soldadura'],
  [/SMTO INC/,                            'SMTO INC', 'NA', 'Partes'],
  [/TEKTRONIX/,                           'TEKTRONIX', 'EK800414PFA'],
  [/\bTORK\b/,                            'TORK ELECTRO SISTEMAS', 'TES8607033B6', 'Equipo'],
  [/\bUBER\b/,                            'UBER', 'N/A'],
  [/UNIVERSAL SCIENTIFIC|\bUSI\b/,        'UNIVERSAL SCIENTIFIC INDUSTRIAL DE MÉXICO', 'USI970903M23', 'Consultoría'],
  [/VALLEN/,                              'VALLEN INTEGRATED SUPPLY INC', 'NA', 'Equipo'],
  [/\bVIE TECH/,                          'VIE TECHNOLOGIES SDN BHD', 'NA', 'Comisiones'],
  [/VITROX/,                              'VITROX TECHNOLOGIES SDN BHD', 'NA'],
  // Personas que no están en el roster de empleados.
  [/GARZA CANTU/,                         'JOSE CARLOS GARZA CANTU', 'GACC640518ID1'],
  [/DUARTE MARTINEZ|HECTOR ALIM/,         'HECTOR ALIM DUARTE MARTINEZ', 'DUMH890817S35'],
  [/TISOTO/,                              'JAMES TISOTO ROLDÁN', 'TIRJ841005U2A'],
  [/\bBBVA\b|BANCOMER/,                   'BBVA BANCOMER', 'BBA830831LJ2'],
  [/MONEX/,                               'BANCO MONEX', 'BMI9704113PA'],
]
const INGRESOS_EXCLUIDOS = /^(TRASPASO|BONOS?|VENTA BONOS?)$/
export const TIPOS_INGRESO = ['Comisiones', 'Consultoría', 'Devolución', 'Equipo', 'Etiquetas', 'Intereses', 'Nota de Crédito', 'Partes', 'Préstamo', 'Renta', 'Soldadura']

const buscarCliente = (texto) => {
  const t = sinAcentos(texto)
  const hit = CLIENTES_INGRESOS.find(([re]) => re.test(t))
  return hit ? { cliente: hit[1], rfc: hit[2], tipo: hit[3] || '' } : null
}

// Recalcula lo que el usuario corrige en el modal (cliente, RFC, tipo,
// factura, concepto, fecha, monto en la moneda de la cuenta, IVA).
export function aplicarEdicionIngreso(ing, ed) {
  if (!ed) return ing
  const out = { ...ing }
  for (const k of ['cliente', 'rfc', 'tipo', 'factura', 'concepto']) {
    if (ed[k] !== undefined) out[k] = String(ed[k]).trim() || (k === 'factura' ? 'NA' : ing[k])
  }
  if (ed.fecha) out.fecha = ed.fecha
  if (ed.monto !== undefined) out.monto = r2(Number(ed.monto) || 0)
  if (ed.conIva !== undefined) out.conIva = !!ed.conIva
  return out
}

// Importe / IVA en la moneda de la cuenta (el Excel convierte USD con el T/C).
export const desgloseIngreso = (ing) => {
  const base = ing.conIva ? r2(ing.monto / 1.16) : r2(ing.monto)
  return { importe: base, iva: r2(ing.monto - base), total: r2(ing.monto) }
}

export function ingresosDelMes(saldosRows, lista, ingresosActuales = [], { mes, buscarEmpleado } = {}) {
  const { sinMatchSaldos } = cotejarConSaldos(saldosRows, lista)
  const libres = new Set(sinMatchSaldos)
  const delMes = saldosRows.filter(r =>
    libres.has(r) &&
    (Number(r.ingreso) || 0) > 0 &&
    /CHEQUES/i.test(String(r.sheet || '')) &&
    (saldosFechaToIso(r.fecha) || '').slice(0, 7) === mes &&
    !INGRESOS_EXCLUIDOS.test(sinAcentos(r.tipo)) &&
    !/^(TRASPASO|VENTA BONOS?)\b/.test(sinAcentos(r.concepto)))

  const yaKeys = new Set(ingresosActuales.map(i => i.movKey).filter(Boolean))
  // Un ingreso importado de un Excel anterior ya no trae su clave: se reconoce
  // por fecha + banco + monto, o por fecha + factura (si se corrigió el monto).
  const yaMismo = (fecha, sheet, monto, factura) => ingresosActuales.some(i =>
    i.fecha === fecha && (
      (String(i.banco || '').trim() === String(sheet || '').trim() && Math.abs((Number(i.monto) || 0) - monto) < 0.01) ||
      (factura && factura !== 'NA' && String(i.factura || '').trim().toUpperCase() === factura.toUpperCase())))

  const vistas = new Map()
  const out = []
  for (const r of delMes) {
    const monto = r2(Number(r.ingreso) || 0)
    const fecha = saldosFechaToIso(r.fecha)
    const base = `ING|${r.sheet}|${fecha}|${String(r.folio || '').trim()}|${monto}|${String(r.concepto || '').trim()}`
    const n = (vistas.get(base) || 0) + 1
    vistas.set(base, n)
    const key = `${base}#${n}`

    const tipoS = sinAcentos(r.tipo)
    const conc = String(r.concepto || '').trim()
    const concU = sinAcentos(conc)
    const fact = (conc.match(/\bFact\.?\s*([A-Z]{1,3}\d{3,6})\b/i) || [])[1]
    const antesDeComa = conc.split(',')[0].trim()
    const despuesDeComa = conc.includes(',') ? conc.slice(conc.indexOf(',') + 1).trim() : ''
    const bancoCuenta = /^MONEX/i.test(r.sheet) ? buscarCliente('MONEX') : /^BBVA/i.test(r.sheet) ? buscarCliente('BBVA') : null

    let grupo, marcado = true, tipo = '', factura = 'NA', concepto = conc, quien = null, conIva = false
    if (tipoS === 'INTERESES' || /^INTERESES?\b/.test(concU)) {
      grupo = 'Intereses'; tipo = 'Intereses'; concepto = 'Intereses'; quien = bancoCuenta
    } else if (tipoS.startsWith('DEVOLUCION')) {
      grupo = 'Devoluciones'; tipo = 'Devolución'
      concepto = /NO COMPROBADO/.test(concU) ? 'Devolución Cargos No Comprobados' : (despuesDeComa || conc)
      const emp = buscarEmpleado ? (buscarEmpleado(antesDeComa) || buscarEmpleado(antesDeComa.replace(/^DEV(OLUCION)?\s+/i, ''))) : null
      quien = emp ? { cliente: emp.nombre.toUpperCase(), rfc: emp.rfc } : buscarCliente(conc)
    } else if (tipoS.startsWith('PRESTAMO')) {
      grupo = 'Préstamos'; tipo = 'Préstamo'; quien = buscarCliente(conc)
    } else if (fact || tipoS === 'PAGO' || tipoS === 'PC') {
      grupo = 'Cobros a clientes'
      factura = fact || 'NA'
      const po = (conc.match(/\bP[O0]\.?\s*([A-Z0-9][A-Z0-9\-\/]*)/i) || [])[1]
      // Sin PO: lo que dice el concepto sin el nombre del cliente ni la factura
      // ("ViTrox, Sales Comms Sep, Fact E2087" → "Sales Comms Sep").
      const sinFact = (t) => t.replace(/,?\s*Fact\.?\s*[A-Z]{1,3}\d{3,6}.*$/i, '').replace(/,\s*$/, '').trim()
      concepto = po ? `PO ${po}` : (sinFact(despuesDeComa) || sinFact(conc) || conc)
      quien = buscarCliente(conc)
      if (!quien && buscarEmpleado) {
        const emp = buscarEmpleado(antesDeComa)
        if (emp) quien = { cliente: emp.nombre.toUpperCase(), rfc: emp.rfc }
      }
      tipo = tipoS === 'PC' ? 'Equipo'
        : /,\s*C\s*$/i.test(conc) ? 'Consultoría'
        : /\bCOMM|COMISI/.test(concU) ? 'Comisiones'
        : /CONSULT|RENTAL|\bRENTA\b|\bSMTA\b|EXPORT/.test(concU) ? 'Consultoría'
        : (quien?.tipo || '')
      // Las facturas nacionales (serie N) llevan IVA casi siempre; las de
      // exportación (serie E) no. Se corrige con "Editar" si no aplica.
      conIva = /^N/i.test(factura) && tipo !== 'Equipo'
    } else {
      grupo = 'Otros ingresos'; marcado = false; tipo = String(r.tipo || '').trim()
      quien = buscarCliente(conc)
    }
    if (!quien) quien = { cliente: antesDeComa.toUpperCase(), rfc: '' }

    out.push({
      key, marcado, grupo,
      yaAgregado: yaKeys.has(key) || yaMismo(fecha, r.sheet, monto, factura),
      origen: { sheet: r.sheet, fecha, concepto: conc, ingreso: monto, moneda: r.moneda === 'USD' ? 'USD' : 'MXN', partes: 1 },
      ingreso: {
        movKey: key, rfc: quien.rfc || '', cliente: quien.cliente, tipo, factura,
        fecha, concepto, banco: String(r.sheet || '').trim().replace(/\s+/g, ' '),
        moneda: r.moneda === 'USD' ? 'USD' : 'MXN', monto, conIva, _conceptoSaldos: conc,
      },
    })
  }
  // ── Intereses de Monex: rendimiento de bonos + intereses del mes ──
  // Monex invierte el saldo en bonos: "Compra Bonos" (egreso) y al día
  // siguiente "Venta Bonos" (ingreso) por un poco más. Cada venta menos su
  // compra (la anterior en la pestaña) es rendimiento; cuenta en el mes de la
  // venta. Contabilidad lo captura como UNA línea "Intereses" de BANCO MONEX
  // por cuenta, al último día del mes, sumando también los "Intereses" que
  // ya trae la cuenta (oct-2026: USD 18.68; MXN 4,489.51 + 2,895.77 = 7,385.28).
  const [anio, mesNum] = String(mes || '').split('-').map(Number)
  const finDeMes = anio && mesNum ? `${mes}-${String(new Date(anio, mesNum, 0).getDate()).padStart(2, '0')}` : ''
  const hojasMonex = [...new Set(saldosRows.map(r => String(r.sheet || '').trim()).filter(h => /^MONEX\b.*CHEQUES/i.test(h)))]
  for (const hoja of hojasMonex) {
    const filas = saldosRows.filter(r => String(r.sheet || '').trim() === hoja)
    let compra = null
    let rendimiento = 0
    let ventas = 0
    for (const r of filas) {
      const t = sinAcentos(`${r.tipo} ${r.concepto}`)
      if (!/\bBONOS?\b/.test(t)) continue
      if (/COMPRA/.test(t) && (Number(r.egreso) || 0) > 0) compra = Number(r.egreso)
      else if (/VENTA/.test(t) && (Number(r.ingreso) || 0) > 0) {
        if (compra != null && (saldosFechaToIso(r.fecha) || '').slice(0, 7) === mes) {
          rendimiento += Number(r.ingreso) - compra
          ventas++
        }
        compra = null
      }
    }
    // Los "Intereses" sueltos de esta cuenta se suman a la misma línea.
    const sueltos = out.filter(m => m.grupo === 'Intereses' && String(m.origen.sheet || '').trim() === hoja)
    const intereses = sueltos.reduce((a, m) => a + (Number(m.ingreso.monto) || 0), 0)
    const total = r2(rendimiento + intereses)
    if (!ventas && !sueltos.length) continue
    for (const m of sueltos) out.splice(out.indexOf(m), 1)
    const usd = /\bUSD\b/i.test(hoja)
    const key = `ING|INTERESES|${hoja}|${mes}`
    const detalle = [
      ventas ? `rendimiento de ${ventas} venta${ventas === 1 ? '' : 's'} de bonos ${usd ? 'US$' : '$'}${r2(rendimiento).toLocaleString('es-MX', { minimumFractionDigits: 2 })}` : '',
      sueltos.length ? `intereses ${usd ? 'US$' : '$'}${r2(intereses).toLocaleString('es-MX', { minimumFractionDigits: 2 })}` : '',
    ].filter(Boolean).join(' + ')
    out.push({
      key, marcado: total > 0, grupo: 'Intereses',
      yaAgregado: yaKeys.has(key) || ingresosActuales.some(i =>
        i.tipo === 'Intereses' && String(i.banco || '').trim() === hoja && String(i.fecha || '').slice(0, 7) === mes),
      origen: { sheet: hoja, fecha: finDeMes, concepto: detalle, ingreso: total, moneda: usd ? 'USD' : 'MXN', partes: 1 },
      ingreso: {
        movKey: key, rfc: 'BMI9704113PA', cliente: 'BANCO MONEX', tipo: 'Intereses', factura: 'NA',
        fecha: finDeMes, concepto: 'Intereses', banco: hoja, moneda: usd ? 'USD' : 'MXN', monto: total, conIva: false,
      },
    })
  }

  const orden = ['Cobros a clientes', 'Devoluciones', 'Intereses', 'Préstamos', 'Otros ingresos']
  return out.sort((a, b) => (b.marcado - a.marcado) || orden.indexOf(a.grupo) - orden.indexOf(b.grupo) || a.origen.fecha.localeCompare(b.origen.fecha))
}

// ── Cuentas por Cobrar ─────────────────────────────────────────────────────
// "Cuentas por Cobrar 2026.xlsx" (pestaña "Facturas") es el registro de
// facturas emitidas: Invoice, PO, Customer, RFC, Nat (E/N = serie), Type,
// Desc, Invoice Amount, Tax, Invoice Total, Invoice Date, Due Date, Pay Date,
// Status, Delayed days, Currency, Payment Complement y una nota libre (col R).
// Los números se repiten entre años (N0452 existe en 2019 y en 2026), así que
// se guardan todos los renglones de cada clave y se elige por fecha de pago.
const TIPO_CXC = {
  CONSULTING: 'Consultoría', COMMISSIONS: 'Comisiones', PARTS: 'Partes',
  EQUIPMENT: 'Equipo', SOLDER: 'Soldadura', 'CREDIT NOTE': 'Nota de Crédito',
  LABELS: 'Etiquetas', RENT: 'Renta',
}

// "N0465" → "N465", "E2061" → "E2061", "NCN43" → "NCN43".
const claveFactura = (f) => {
  const m = String(f || '').toUpperCase().replace(/\s+/g, '').match(/^([A-Z]+)0*(\d+)$/)
  return m ? `${m[1]}${m[2]}` : ''
}

export function parseCuentasPorCobrar(arrayBufferOrWb) {
  const wb = arrayBufferOrWb?.SheetNames ? arrayBufferOrWb : XLSX.read(arrayBufferOrWb, { type: 'array', cellDates: true })
  const nombre = wb.SheetNames.find(n => /factura/i.test(n)) || wb.SheetNames[0]
  const ws = wb.Sheets[nombre]
  if (!ws || !ws['!ref']) return { index: new Map(), total: 0 }
  const filas = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null })
  // Las columnas se ubican por su encabezado, no por posición: en el archivo
  // de diciembre de 2026 "Nat" pasó a la columna A e "Invoice" a la B.
  const esEnc = (r, re) => Array.isArray(r) && r.some(x => re.test(String(x || '').trim()))
  const h = filas.findIndex(r => esEnc(r, /^invoice$/i) && esEnc(r, /^customer$/i))
  if (h < 0) return { index: new Map(), total: 0 }
  const col = (re) => filas[h].findIndex(x => re.test(String(x || '').trim()))
  const cPC = col(/^payment complement$/i)
  const cNota = cPC >= 0 ? cPC + 1 : 17   // nota libre: la columna después de Payment Complement
  const C = {
    inv: col(/^invoice$/i), po: col(/^PO$/i), cliente: col(/^customer$/i), rfc: col(/^RFC$/i), nat: col(/^nat$/i),
    tipo: col(/^type$/i), desc: col(/^desc/i), importe: col(/^invoice amount$/i), iva: col(/^tax$/i),
    total: col(/^invoice total$/i), fecha: col(/^invoice date$/i), pago: col(/^pay date$/i),
    status: col(/^status$/i), moneda: col(/^currency$/i),
  }
  const index = new Map()
  let total = 0
  let prev = { nat: '', num: NaN }
  for (let i = h + 1; i < filas.length; i++) {
    const r = filas[i] || []
    const inv = r[C.inv]
    if (inv == null || r[C.cliente] == null) continue   // separadores de año / "Nacionales"
    let nat = String(r[C.nat] || '').trim().toUpperCase()
    // Renglón capturado sin serie: si su número es el consecutivo del renglón
    // anterior, es de la misma serie (N0640 → 641 es N0641).
    if (!nat && typeof inv === 'number' && prev.nat && inv === prev.num + 1) nat = prev.nat
    if (typeof inv === 'number') prev = { nat, num: inv }
    const clave = typeof inv === 'number' ? `${nat}${inv}` : claveFactura(inv)
    if (!clave) continue
    const iso = (d) => d instanceof Date && !isNaN(d) ? d.toISOString().slice(0, 10) : ''
    const fila = {
      clave, factura: typeof inv === 'number' ? `${nat}${String(inv).padStart(4, '0')}` : String(inv).trim(),
      po: String(r[C.po] ?? '').trim(), cliente: String(r[C.cliente] || '').trim().replace(/\s+/g, ' ').toUpperCase(),
      rfc: String(r[C.rfc] || '').trim(), tipoCxC: String(r[C.tipo] || '').trim(), desc: String(r[C.desc] || '').trim(),
      importe: Number(r[C.importe]) || 0, iva: Number(r[C.iva]) || 0, total: Number(r[C.total]) || 0,
      fecha: iso(r[C.fecha]), pago: iso(r[C.pago]), status: String(r[C.status] || '').trim(),
      moneda: String(r[C.moneda] || '').trim().toUpperCase(), nota: String(r[cNota] ?? '').trim(), orden: i,
    }
    if (!index.has(clave)) index.set(clave, [])
    index.get(clave).push(fila)
    total++
  }
  return { index, total }
}

const diasEntre = (a, b) => (a && b) ? Math.abs((new Date(a) - new Date(b)) / 86400000) : Infinity

// Renglón de Cuentas por Cobrar para una factura cobrada en `fecha`: el no
// cancelado cuya fecha de pago está más cerca; si ninguno la trae, el más
// reciente del archivo (el bloque del año actual va al final).
export function buscarEnCxC(cxc, factura, fecha) {
  const cands = (cxc?.index?.get(claveFactura(factura)) || []).filter(r => !/cancel/i.test(r.status) && !/cancel/i.test(r.tipoCxC))
  if (!cands.length) return null
  const conPago = cands.filter(r => r.pago).sort((x, y) => diasEntre(x.pago, fecha) - diasEntre(y.pago, fecha))
  if (conPago.length && diasEntre(conPago[0].pago, fecha) <= 45) return conPago[0]
  return cands.slice().sort((x, y) => y.orden - x.orden)[0]
}

/* Completa un ingreso con su factura de Cuentas por Cobrar.
   - Cliente, RFC, tipo e IVA salen de la factura.
   - Monto: en cuentas USD con factura en USD se usa el total facturado cuando
     la diferencia con el depósito es la comisión del banco (≤ 2 % o ≤ 50) o
     la explica una nota de crédito aplicada; si no, se deja el depósito y se
     marca para revisar. En cuentas en pesos se deja el depósito (el archivo
     guarda en dólares facturas que se cobran en pesos).
   Devuelve { ingreso, cambios, notaCredito, revisar } o null si no aparece. */
export function completarIngresoConCxC(ing, cxc) {
  if (!ing || !cxc || !ing.factura || ing.factura === 'NA') return null
  const f = buscarEnCxC(cxc, ing.factura, ing.fecha)
  if (!f) return null
  const out = { ...ing }
  const cambios = []
  const poner = (k, v, etiqueta) => {
    if (v === undefined || v === null || v === '' || String(out[k] ?? '') === String(v)) return
    out[k] = v
    cambios.push(etiqueta)
  }
  poner('cliente', f.cliente, 'cliente')
  if (f.rfc) poner('rfc', f.rfc, 'RFC')
  const tipo = TIPO_CXC[f.tipoCxC.toUpperCase()]
  if (tipo) poner('tipo', tipo, 'tipo')
  poner('conIva', Math.abs(f.iva) > 0.005, 'IVA')
  if (!/\bPO\b/i.test(out.concepto || '') && f.po && !/^NA$/i.test(f.po)) poner('concepto', `PO ${f.po}`, 'concepto')

  // Nota de crédito aplicada a este cobro ("Aplicaron NCN43…" en la nota de
  // la factura, o "NCN43 aplicada" en el concepto del Saldos).
  const refNC = (`${f.nota} ${ing._conceptoSaldos || ''}`.match(/\bNC[A-Z]?\d+\b/i) || [])[0]
  const nc = refNC ? buscarEnCxC(cxc, refNC, ing.fecha) : null
  let notaCredito = null
  let revisar = ''
  const deposito = Number(ing.monto) || 0
  if (ing.moneda === 'USD' && (f.moneda === 'USD' || !f.moneda) && f.total > 0) {
    const dif = f.total - deposito
    const ncTotal = nc ? -Math.abs(nc.total) : 0
    if (Math.abs(dif) < 0.005) {
      // igual
    } else if (nc && Math.abs(f.total + ncTotal - deposito) <= Math.max(1, f.total * 0.02)) {
      poner('monto', r2(f.total), 'monto de la factura')
      notaCredito = {
        movKey: `${ing.movKey || ''}|${nc.factura}`, rfc: nc.rfc || f.rfc, cliente: nc.cliente || f.cliente,
        tipo: 'Nota de Crédito', factura: nc.factura, fecha: ing.fecha,
        concepto: nc.desc ? `NC ${nc.desc}` : 'Nota de crédito', banco: ing.banco, moneda: ing.moneda,
        monto: r2(ncTotal), conIva: Math.abs(nc.iva) > 0.005,
      }
    } else if (Math.abs(dif) <= Math.max(50, f.total * 0.02)) {
      poner('monto', r2(f.total), 'monto de la factura')
    } else {
      const fmtU = (n) => 'US$' + r2(n).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
      // ¿Una nota de crédito del mismo cliente por la diferencia? Sólo se
      // sugiere: contabilidad decide si la aplica.
      let pista = ''
      for (const rows of cxc.index.values()) {
        const x = rows.find(n => /^NC/i.test(n.factura) && n.cliente === f.cliente && Math.abs(Math.abs(n.total) - Math.abs(dif)) < 0.05)
        if (x) { pista = ` (coincide con la nota de crédito ${x.factura}: ${x.desc})`; break }
      }
      revisar = `${f.factura}: la factura es por ${fmtU(f.total)} y en el banco entraron ${fmtU(deposito)}${pista}. Se deja lo del banco.`
    }
  }
  out.cxc = f.factura
  return { ingreso: out, cambios, notaCredito, revisar }
}
