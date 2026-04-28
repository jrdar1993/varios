/**
 * Convierte un PDF de "Antigüedad de Saldos con Detalle de Recibos" a Excel.
 * - Sin encabezados en la salida
 * - La columna "# Recibo / No. Pago" se divide en: Nombre, # Recibo, No. Pago
 * - Fecha va en columna separada
 *
 * Uso: node pdf-to-excel.js <archivo.pdf> [salida.xlsx]
 */

const PDFParser = require('pdf2json');
const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

const inputPdf = process.argv[2];
if (!inputPdf) {
  console.error('Uso: node pdf-to-excel.js <archivo.pdf> [salida.xlsx]');
  process.exit(1);
}
if (!fs.existsSync(inputPdf)) {
  console.error(`Archivo no encontrado: ${inputPdf}`);
  process.exit(1);
}

const outputExcel = process.argv[3] || inputPdf.replace(/\.pdf$/i, '') + '.xlsx';

// ── Helpers de detección de tipo de texto ────────────────────────────────────

function isReceiptNum(text) {
  // Patrones: 001-2024-00012345, 0001-2024-12345, números separados por guiones
  return /^\d{3,4}-\d{4}-\d+$/.test(text.trim());
}

function isDate(text) {
  return /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(text.trim());
}

function isMoney(text) {
  const t = text.trim();
  return /^-?[\d,]+\.\d{2}$/.test(t);
}

function isPageHeader(text) {
  return /antigüedad|saldos|detalle|recibos|universales|agente|póliza|p[oó]liza/i.test(text);
}

function isColumnHeader(text) {
  return /^(#|No\.|Recibo|Pago|Fecha|Monto|Total|1\s*a\s*30|31\s*a\s*60|61\s*a\s*90|91\s*a|Saldo)/i.test(text.trim());
}

function isBlank(text) {
  return /^\s*$/.test(text);
}

// ── Parseo del PDF ────────────────────────────────────────────────────────────

function parsePdf(filePath) {
  return new Promise((resolve, reject) => {
    const parser = new PDFParser(null, 1);
    parser.on('pdfParser_dataError', reject);
    parser.on('pdfParser_dataReady', resolve);
    parser.loadPDF(filePath);
  });
}

function extractTexts(page) {
  const items = [];
  if (!page.Texts) return items;
  for (const t of page.Texts) {
    const text = decodeURIComponent(t.R.map(r => r.T).join('')).trim();
    if (text) items.push({ x: t.x, y: t.y, text });
  }
  return items;
}

function groupByRow(items, tol = 0.35) {
  const rows = [];
  for (const item of items) {
    const row = rows.find(r => Math.abs(r.y - item.y) <= tol);
    if (row) row.items.push(item);
    else rows.push({ y: item.y, items: [item] });
  }
  rows.sort((a, b) => a.y - b.y);
  rows.forEach(r => r.items.sort((a, b) => a.x - b.x));
  return rows;
}

// ── Detección automática de columnas desde cabecera ───────────────────────────

/**
 * Busca la fila que contiene los encabezados de columna y devuelve los límites X.
 * Si no la encuentra, usa defaults razonables.
 */
function detectColumnBounds(allPageRows) {
  for (const rows of allPageRows) {
    for (const row of rows) {
      const texts = row.items.map(i => i.text.toLowerCase());
      if (texts.some(t => /recibo|pago/.test(t)) && texts.some(t => /fecha|total|30|60|90/.test(t))) {
        // Esta es la fila de cabecera - usamos las posiciones X para inferir límites
        const sorted = [...row.items].sort((a, b) => a.x - b.x);
        const bounds = {};
        for (let i = 0; i < sorted.length; i++) {
          const next = sorted[i + 1];
          bounds[i] = { x: sorted[i].x, right: next ? (sorted[i].x + next.x) / 2 : 999 };
        }
        return sorted.map(i => i.x);
      }
    }
  }
  return null;
}

// ── Lógica principal de extracción ───────────────────────────────────────────

async function main() {
  console.log(`Procesando: ${inputPdf}`);
  const data = await parsePdf(inputPdf);
  const pages = data.formImage.Pages;

  // Recolectar todas las filas de todas las páginas
  const allPageRows = pages.map(page => {
    const texts = extractTexts(page);
    return groupByRow(texts);
  });

  // Detectar posiciones X de las columnas de montos (las últimas columnas del encabezado)
  const headerXs = detectColumnBounds(allPageRows);
  // Los montos son las últimas 5 columnas: 1-30, 31-60, 61-90, 91+, Total
  // Si detectamos posiciones, los últimos 5 items del header son las columnas de montos
  let montoColXs = null;
  if (headerXs && headerXs.length >= 5) {
    montoColXs = headerXs.slice(-5); // [x_1a30, x_31a60, x_61a90, x_91mas, x_total]
  }

  const outputRows = [];

  for (const rows of allPageRows) {
    let i = 0;
    while (i < rows.length) {
      const row = rows[i];
      const lineText = row.items.map(t => t.text).join(' ');

      // Saltar cabeceras, títulos, líneas vacías
      if (isBlank(lineText) || isPageHeader(lineText) || isColumnHeader(lineText)) {
        i++;
        continue;
      }

      // Saltar líneas de totales globales (ej: "TOTAL GENERAL 0.00 0.00 ...")
      if (/total\s+general|subtotal|gran\s+total/i.test(lineText)) {
        i++;
        continue;
      }

      // ¿Esta fila contiene montos? → es una fila de datos
      const moneyItems = row.items.filter(it => isMoney(it.text));
      const receiptItems = row.items.filter(it => isReceiptNum(it.text));
      const dateItems = row.items.filter(it => isDate(it.text));

      if (moneyItems.length === 0 && receiptItems.length === 0 && dateItems.length === 0) {
        i++;
        continue;
      }

      // ── Construir el registro ──
      const record = {
        num: '',
        nombre: '',
        recibo: '',
        noPago: '',
        fecha: '',
        c1_30: '',
        c31_60: '',
        c61_90: '',
        c91mas: '',
        total: '',
      };

      // Recolectar esta línea y la siguiente si es una sub-línea del mismo registro
      // (la sub-línea tiene menos items y no tiene montos propios o es el nombre)
      const blockItems = [...row.items];
      let j = i + 1;
      while (j < rows.length) {
        const nextRow = rows[j];
        const nextMoney = nextRow.items.filter(it => isMoney(it.text));
        const nextLine = nextRow.items.map(t => t.text).join(' ');
        // La siguiente fila es sub-línea si no tiene montos y no es una nueva cabecera
        if (nextMoney.length === 0 && !isPageHeader(nextLine) && !isColumnHeader(nextLine) && !isBlank(nextLine)) {
          blockItems.push(...nextRow.items);
          j++;
        } else {
          break;
        }
      }

      // Separar items por tipo
      for (const item of blockItems) {
        const t = item.text;
        if (isReceiptNum(t)) {
          if (!record.recibo) record.recibo = t;
          else if (!record.noPago) record.noPago = t;
        } else if (isDate(t)) {
          if (!record.fecha) record.fecha = t;
        } else if (isMoney(t)) {
          assignMonto(record, item, montoColXs);
        } else {
          // Texto plano → nombre o número de fila
          // Si está muy a la izquierda y es corto (ej "52 01 050") → num
          if (item.x < 5 && !record.num) {
            record.num = t;
          } else {
            record.nombre = record.nombre ? record.nombre + ' ' + t : t;
          }
        }
      }

      record.nombre = record.nombre.trim();

      // Solo agregar si tiene contenido útil
      if (record.nombre || record.recibo || record.total) {
        outputRows.push([
          record.num,
          record.nombre,
          record.recibo,
          record.noPago,
          record.fecha,
          record.c1_30,
          record.c31_60,
          record.c61_90,
          record.c91mas,
          record.total,
        ]);
      }

      i = j;
    }
  }

  if (outputRows.length === 0) {
    console.warn('No se pudieron extraer filas. Generando diagnóstico...');
    generateDiagnostic(allPageRows, outputExcel.replace('.xlsx', '_diagnostico.xlsx'));
    return;
  }

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(outputRows);
  XLSX.utils.book_append_sheet(wb, ws, 'Datos');
  XLSX.writeFile(wb, outputExcel);
  console.log(`✓ Excel generado: ${outputExcel}  (${outputRows.length} filas)`);
}

/**
 * Asigna un monto a la columna correcta según su posición X.
 * Si tenemos posiciones detectadas del encabezado, las usamos;
 * si no, usamos el orden de aparición (izquierda a derecha).
 */
function assignMonto(record, item, montoColXs) {
  const x = item.x;
  const t = item.text;
  const cols = ['c1_30', 'c31_60', 'c61_90', 'c91mas', 'total'];

  if (montoColXs) {
    // Asignar a la columna cuyo X de cabecera es más cercano
    let best = 0;
    let bestDist = Math.abs(x - montoColXs[0]);
    for (let k = 1; k < montoColXs.length; k++) {
      const d = Math.abs(x - montoColXs[k]);
      if (d < bestDist) { bestDist = d; best = k; }
    }
    if (!record[cols[best]]) record[cols[best]] = t;
    return;
  }

  // Sin cabecera detectada: asignar en orden
  for (const col of cols) {
    if (!record[col]) { record[col] = t; return; }
  }
}

/** Genera un Excel de diagnóstico con todas las coordenadas para calibración manual */
function generateDiagnostic(allPageRows, outFile) {
  const rows = [['Página', 'Y', 'X', 'Texto']];
  allPageRows.forEach((pageRows, pi) => {
    for (const row of pageRows) {
      for (const item of row.items) {
        rows.push([pi + 1, item.y.toFixed(3), item.x.toFixed(3), item.text]);
      }
    }
  });
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'Diagnostico');
  XLSX.writeFile(wb, outFile);
  console.log(`Diagnóstico generado: ${outFile}`);
  console.log('Úsalo para ver las coordenadas X de cada columna y ajustar el script.');
}

main().catch(err => {
  console.error('Error:', err.message);
  console.error(err.stack);
  process.exit(1);
});
