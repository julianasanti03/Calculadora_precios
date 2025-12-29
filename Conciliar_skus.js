/******************** CONFIG ********************/
const CFG_SKU = {
  // Fuente: aquí están A..D (old sku, $old, new sku, $new)
  srcSheet: 'Limpiar_skus',

  // Destino de coincidencias (A:SKU, B:$ant, C:$nuevo)
  dstSheet: 'Semáforo',

  // No encontrados
  notFoundSheet: 'No_encontrados',

  // Dataset de reglas
  datasetSheet: 'Dataset',
  proveedorCell: 'G1', // en Limpiar_skus

  // Estructura en fuente (A..D)
  A_OLD_SKU: 1,
  B_OLD_PRICE: 2,
  C_NEW_SKU: 3,
  D_NEW_PRICE: 4,

  // Meses en Limpiar_skus
  SRC_MES_OLD_CELL: 'B1', // mes antiguo (dropdown)
  SRC_MES_NEW_CELL: 'D1', // mes nuevo (dropdown)

  // Meses en Semáforo
  DEST_MES_OLD_CELL: 'B1', // columna B header
  DEST_MES_NEW_CELL: 'C1', // columna C header

  // Semáforo: escribir desde fila 2, columnas A..C
  SEM_FIRST_ROW: 2,
  SEM_COL_SKU: 1,
  SEM_COL_OLD: 2,
  SEM_COL_NEW: 3,
};

function conciliarSKUs() {
  const ss = SpreadsheetApp.getActive();
  const shSrc = ss.getSheetByName(CFG_SKU.srcSheet);
  const shDst = ss.getSheetByName(CFG_SKU.dstSheet);

  if (!shSrc) throw new Error(`No existe la hoja fuente: "${CFG_SKU.srcSheet}"`);
  if (!shDst) throw new Error(`No existe la hoja destino: "${CFG_SKU.dstSheet}"`);

  // ✅ traer meses desde Limpiar_skus (B1 y D1) y pegarlos en Semáforo (B1 y C1)
  const mesOld = String(shSrc.getRange(CFG_SKU.SRC_MES_OLD_CELL).getDisplayValue() || '').trim();
  const mesNew = String(shSrc.getRange(CFG_SKU.SRC_MES_NEW_CELL).getDisplayValue() || '').trim();
  if (mesOld) shDst.getRange(CFG_SKU.DEST_MES_OLD_CELL).setValue(mesOld);
  if (mesNew) shDst.getRange(CFG_SKU.DEST_MES_NEW_CELL).setValue(mesNew);

  // 0) Aplicar reglas del Dataset en Limpiar_skus (descuento/multiplicar + prefijo)
  aplicarReglasDatasetEnLimpiarSkus_(ss, shSrc);

  // --- 1) Leer fuente (A2:D) como DISPLAY para respetar SKUs ya “bonitos” ---
  const last = shSrc.getLastRow();
  if (last < 2) {
    toast_(`"${CFG_SKU.srcSheet}" no tiene filas.`, 'Conciliar SKUs');
    return;
  }

  const data = shSrc.getRange(2, 1, last - 1, 4).getDisplayValues();

  // --- 2) Construir índice del "nuevo" (C->D) ---
  const newMap = Object.create(null); // skuNew -> precioNew (string)
  for (const r of data) {
    const skuNew = normSku_(r[CFG_SKU.C_NEW_SKU - 1]);
    if (!isValidSku_(skuNew)) continue;
    newMap[skuNew] = r[CFG_SKU.D_NEW_PRICE - 1];
  }

  // --- 3) Set de SKUs del antiguo ---
  const oldSet = new Set();
  for (const r of data) {
    const skuOld = normSku_(r[CFG_SKU.A_OLD_SKU - 1]);
    if (!isValidSku_(skuOld)) continue;
    oldSet.add(skuOld);
  }

  // --- 4) Generar salidas PRESERVANDO FILAS (sin dedupe) ---
  const matched = [];
  const onlyOld = [];
  const onlyNew = [];

  // 4A) Fila por fila del antiguo: matched u onlyOld
  for (const r of data) {
    const skuOld = normSku_(r[CFG_SKU.A_OLD_SKU - 1]);
    if (!isValidSku_(skuOld)) continue;

    const oldNum = toNum_(r[CFG_SKU.B_OLD_PRICE - 1]);

    if (Object.prototype.hasOwnProperty.call(newMap, skuOld)) {
      const newNum = toNum_(newMap[skuOld]);

      // Semáforo: B = precio antiguo, C = precio nuevo
      matched.push([
        skuOld,
        isFinite(oldNum) ? oldNum : '',
        isFinite(newNum) ? newNum : ''
      ]);
    } else {
      onlyOld.push([
        skuOld,
        isFinite(oldNum) ? oldNum : ''
      ]);
    }
  }

  // 4B) Fila por fila del nuevo: soloNew
  for (const r of data) {
    const skuNew = normSku_(r[CFG_SKU.C_NEW_SKU - 1]);
    if (!isValidSku_(skuNew)) continue;
    if (!oldSet.has(skuNew)) {
      const newNum = toNum_(r[CFG_SKU.D_NEW_PRICE - 1]);
      onlyNew.push([
        skuNew,
        isFinite(newNum) ? newNum : ''
      ]);
    }
  }

  // --- 5) Volcar a Semáforo sin borrar headers (solo A2:C) ---
  const first = CFG_SKU.SEM_FIRST_ROW;
  const lastSem = shDst.getLastRow();
  const clearRows = Math.max(lastSem - first + 1, matched.length);
  if (clearRows > 0) {
    shDst.getRange(first, CFG_SKU.SEM_COL_SKU, clearRows, 3).clearContent();
  }

  if (matched.length) {
    shDst.getRange(first, CFG_SKU.SEM_COL_SKU, matched.length, 3).setValues(matched);
    shDst.getRange(first, CFG_SKU.SEM_COL_OLD, matched.length, 2).setNumberFormat('$#,##0.00');
  }

  // --- 6) Volcar a No_encontrados (A:B antiguo, C:D nuevo) sin borrar headers ---
  let shNF = ss.getSheetByName(CFG_SKU.notFoundSheet);
  if (!shNF) shNF = ss.insertSheet(CFG_SKU.notFoundSheet);

  shNF.getRange(1, 1, 1, 4).setValues([[
    'Solo en antiguo (SKU)', '$ antiguo', 'Solo en nuevo (SKU)', '$ nuevo'
  ]]).setFontWeight('bold');

  const lastNF = shNF.getLastRow();
  const maxLen = Math.max(onlyOld.length, onlyNew.length, Math.max(0, lastNF - 1));
  if (maxLen > 0) {
    shNF.getRange(2, 1, maxLen, 4).clearContent();
  }

  if (onlyOld.length) {
    shNF.getRange(2, 1, onlyOld.length, 2).setValues(onlyOld);
    shNF.getRange(2, 2, onlyOld.length, 1).setNumberFormat('$#,##0.00');
  }

  if (onlyNew.length) {
    shNF.getRange(2, 3, onlyNew.length, 2).setValues(onlyNew);
    shNF.getRange(2, 4, onlyNew.length, 1).setNumberFormat('$#,##0.00');
  }

  toast_(
    `Coincidentes: ${matched.length} | Solo antiguo: ${onlyOld.length} | Solo nuevo: ${onlyNew.length}`,
    'Conciliar SKUs'
  );
}

/******************** DATASET → LIMPIAR_SKUS ********************/
function aplicarReglasDatasetEnLimpiarSkus_(ss, shSrc) {
  const ds = ss.getSheetByName(CFG_SKU.datasetSheet);
  if (!ds) {
    toast_(`No existe la hoja "${CFG_SKU.datasetSheet}". Omitiendo reglas del Dataset.`, 'Dataset');
    return;
  }

  const proveedorRaw = String(shSrc.getRange(CFG_SKU.proveedorCell).getDisplayValue() || '').trim();
  if (!proveedorRaw) {
    toast_(`No hay proveedor en ${CFG_SKU.srcSheet}!${CFG_SKU.proveedorCell}. Omitiendo reglas del Dataset.`, 'Dataset');
    return;
  }

  const rule = getDatasetRule_(ds, proveedorRaw);
  if (!rule) {
    toast_(`No encontré "${proveedorRaw}" en Dataset!A2:A. Omitiendo reglas del Dataset.`, 'Dataset');
    return;
  }

  const aplicacion = canonicalAplicacion_(rule.aplicacion);
  const prefijo = String(rule.prefijo || '').trim();

  let pct = null;
  let mult = null;
  if (aplicacion === 'DESCUENTO') pct = parsePercent_(rule.valorB);
  if (aplicacion === 'MULTIPLICAR') mult = parseMultiplier_(rule.valorB);

  const last = shSrc.getLastRow();
  if (last < 2) return;

  // Solo toca A:D desde fila 2
  const range = shSrc.getRange(2, 1, last - 1, 4);

  // ✅ FIX: leer VALORES CRUDOS (evita traer "8.07E+03" como texto)
  const rows = range.getValues();

  const out = [];
  for (const r of rows) {
    // SKU: normaliza números + notación científica (con o sin prefijo)
    let skuOld = skuToText_(r[0]);
    let skuNew = skuToText_(r[2]);

    let oldVal = r[1];
    let newVal = r[3];

    if (prefijo) {
      skuOld = addPrefixIfNeeded_(skuOld, prefijo);
      skuNew = addPrefixIfNeeded_(skuNew, prefijo);
    } else {
      // aunque no haya prefijo, igual limpia científicos si ya vienen pegados
      skuOld = skuToText_(skuOld);
      skuNew = skuToText_(skuNew);
    }

    let oldNum = toNum_(oldVal);
    let newNum = toNum_(newVal);

    if (aplicacion === 'DESCUENTO') {
      if (isFinite(oldNum) && pct !== null) oldNum = round2_(oldNum * (1 - pct));
      if (isFinite(newNum) && pct !== null) newNum = round2_(newNum * (1 - pct));
    } else if (aplicacion === 'MULTIPLICAR') {
      if (isFinite(oldNum) && mult !== null) oldNum = round2_(oldNum * mult);
      if (isFinite(newNum) && mult !== null) newNum = round2_(newNum * mult);
    }

    out.push([
      skuOld || '',
      isFinite(oldNum) ? oldNum : (oldVal != null ? oldVal : ''),
      skuNew || '',
      isFinite(newNum) ? newNum : (newVal != null ? newVal : '')
    ]);
  }

  range.setValues(out);

  // ✅ Forzar columnas SKU a TEXTO para que Sheets no “interprete” nada raro
  shSrc.getRange(2, 1, last - 1, 1).setNumberFormat('@'); // A
  shSrc.getRange(2, 3, last - 1, 1).setNumberFormat('@'); // C

  // Formato precios
  shSrc.getRange(2, 2, last - 1, 1).setNumberFormat('$#,##0.00');
  shSrc.getRange(2, 4, last - 1, 1).setNumberFormat('$#,##0.00');
}

function getDatasetRule_(dsSheet, proveedorRaw) {
  const last = dsSheet.getLastRow();
  if (last < 2) return null;

  const data = dsSheet.getRange(2, 1, last - 1, 5).getDisplayValues();
  const want = canonProv_(proveedorRaw);

  for (const r of data) {
    const prov = canonProv_(r[0]);
    if (!prov) continue;
    if (prov === want) {
      return { proveedor: r[0], valorB: r[1], aplicacion: r[3], prefijo: r[4] };
    }
  }
  return null;
}

function canonicalAplicacion_(s) {
  const t = String(s || '').trim().toUpperCase();
  if (t === 'YA APLICADO') return 'YA_APLICADO';
  if (t === 'NO TIENE') return 'NO_TIENE';
  if (t === 'DESCUENTO') return 'DESCUENTO';
  if (t === 'MULTIPLICAR') return 'MULTIPLICAR';
  return t.replace(/\s+/g, '_');
}

function addPrefixIfNeeded_(sku, prefijo) {
  let s = skuToText_(sku);
  if (!s) return '';

  const p = String(prefijo || '').trim();
  if (!p) return s;

  // Si ya trae prefijo (ignorando espacios y mayúsculas), NO lo vuelve a poner
  const re = new RegExp('^\\s*' + escapeRegex_(p), 'i');
  if (re.test(s)) return skuToText_(s); // también limpia si venía tipo "DAI-8.07E+03"

  return skuToText_(`${p}${s}`);
}

function parsePercent_(v) {
  if (typeof v === 'number') {
    if (v >= 0 && v <= 1) return v;
    if (v > 1 && v <= 100) return v / 100;
    return v / 100;
  }
  const t = String(v || '').trim();
  if (!t) return null;
  const hasPct = t.includes('%');
  const n = parseFloat(t.replace(/[^\d.-]/g, ''));
  if (!isFinite(n)) return null;
  if (hasPct) return n / 100;
  if (n >= 0 && n <= 1) return n;
  if (n > 1 && n <= 100) return n / 100;
  return n / 100;
}

function parseMultiplier_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  const t = String(v || '').trim();
  if (!t) return null;
  const n = parseFloat(t.replace(/[^\d.-]/g, ''));
  return isFinite(n) ? n : null;
}

function round2_(n) {
  return Math.round(n * 100) / 100;
}

/******************** HELPERS ********************/
function isValidSku_(sku) {
  const s = String(sku || '').trim();
  if (!s) return false;
  const u = s.toUpperCase();
  if (u === 'GRUPO' || u === 'GRUPO:' || u.endsWith(':')) return false;
  return true;
}

function normSku_(s) {
  return String(s || '')
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2010-\u2015]/g, '-')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function canonProv_(s) {
  return String(s || '')
    .trim()
    .toUpperCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .replace(/[^A-Z0-9 ]/g, '');
}

function toNum_(v) {
  if (typeof v === 'number') return v;
  const t = String(v || '').trim();
  if (!t || t.startsWith('#')) return NaN;
  const n = parseFloat(t.replace(/[^\d.-]/g, ''));
  return isNaN(n) ? NaN : n;
}

function toast_(msg, title) {
  SpreadsheetApp.getActive().toast(msg, title || 'Info', 5);
}

/*************** SKU FIX: quitar notación científica ***************/
function skuToText_(val) {
  if (val === null || val === undefined) return '';

  // Si viene como número real, ya la libramos: a string normal
  if (typeof val === 'number') {
    if (!isFinite(val)) return '';
    // SKU normalmente entero
    const intish = Math.round(val);
    return String(intish);
  }

  let s = String(val).trim();
  if (!s) return '';

  // Caso: ya trae prefijo y lo de después es científico (DAI-8.07E+03)
  const m = s.match(/^([A-Z]+\-\s*)(.+)$/i);
  if (m) {
    const head = m[1];
    const tail = m[2].trim();
    const fixedTail = unsci_(tail);
    return (fixedTail !== null) ? (head.replace(/\s+/g, '') + fixedTail) : s;
  }

  // Caso: solo científico
  const fixed = unsci_(s);
  return (fixed !== null) ? fixed : s;
}

function unsci_(txt) {
  const t = String(txt || '').trim();
  if (!t) return null;

  // Detecta notación científica típica
  if (!/[eE][+\-]?\d+/.test(t)) return null;

  const n = Number(t);
  if (!isFinite(n)) return null;

  // SKU casi siempre entero
  return String(Math.round(n));
}

function escapeRegex_(s) {
  return String(s || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
