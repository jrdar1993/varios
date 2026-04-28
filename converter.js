const PDFParser = require('pdf2json');
const XLSX = require('xlsx');
const fs = require('fs');

function isReceiptNum(text) {
  return /^\d{3,4}-\d{4}-\d+$/.test(text.trim());
}

function isDate(text) {
  return /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(text.trim());
}

function isMoney(text) {
  return /^-?[\d,]+\.\d{2}$/.test(text.trim());
}

function isPageHeader(text) {
  return /antigüedad|saldos|detalle|recibos|universales|agente|póliza|p[oó]liza/i.test(text);
}

function isColumnHeader(text) {
  return /^(#|No\.|Recibo|Pago|Fecha|Monto|Total|1\s*a\s*30|31\s*a\s*60|61\s*a\s*90|91\s*a|Saldo)/i.test(text.trim());
}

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

function detectMontoColumns(allPageRows) {
  for (const rows of allPageRows) {
    for (const row of rows) {
      const texts = row.items.map(i => i.text.toLowerCase());
      if (texts.some(t => /recibo|pago/.test(t)) && texts.some(t => /fecha|total|30|60|90/.test(t))) {
        const sorted = [...row.items].sort((a, b) => a.x - b.x);
        if (sorted.length >= 5) return sorted.slice(-5).map(i => i.x);
      }
    }
  }
  return null;
}

function assignMonto(record, item, montoColXs) {
  const cols = ['c1_30', 'c31_60', 'c61_90', 'c91mas', 'total'];
  if (montoColXs) {
    let best = 0, bestDist = Math.abs(item.x - montoColXs[0]);
    for (let k = 1; k < montoColXs.length; k++) {
      const d = Math.abs(item.x - montoColXs[k]);
      if (d < bestDist) { bestDist = d; best = k; }
    }
    if (!record[cols[best]]) record[cols[best]] = item.text;
    return;
  }
  for (const col of cols) {
    if (!record[col]) { record[col] = item.text; return; }
  }
}

async function convertPdfToExcel(pdfPath, outputPath) {
  const data = await parsePdf(pdfPath);
  const pages = data.formImage.Pages;
  const allPageRows = pages.map(page => groupByRow(extractTexts(page)));
  const montoColXs = detectMontoColumns(allPageRows);
  const outputRows = [];

  for (const rows of allPageRows) {
    let i = 0;
    while (i < rows.length) {
      const row = rows[i];
      const lineText = row.items.map(t => t.text).join(' ');

      if (!lineText.trim() || isPageHeader(lineText) || isColumnHeader(lineText) ||
          /total\s+general|subtotal|gran\s+total/i.test(lineText)) {
        i++; continue;
      }

      const moneyItems = row.items.filter(it => isMoney(it.text));
      const receiptItems = row.items.filter(it => isReceiptNum(it.text));
      const dateItems = row.items.filter(it => isDate(it.text));

      if (moneyItems.length === 0 && receiptItems.length === 0 && dateItems.length === 0) {
        i++; continue;
      }

      const record = { num: '', nombre: '', recibo: '', noPago: '', fecha: '',
                       c1_30: '', c31_60: '', c61_90: '', c91mas: '', total: '' };

      const blockItems = [...row.items];
      let j = i + 1;
      while (j < rows.length) {
        const nextRow = rows[j];
        const nextMoney = nextRow.items.filter(it => isMoney(it.text));
        const nextLine = nextRow.items.map(t => t.text).join(' ');
        if (nextMoney.length === 0 && !isPageHeader(nextLine) && !isColumnHeader(nextLine) && nextLine.trim()) {
          blockItems.push(...nextRow.items);
          j++;
        } else break;
      }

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
          if (item.x < 5 && !record.num) record.num = t;
          else record.nombre = record.nombre ? record.nombre + ' ' + t : t;
        }
      }

      record.nombre = record.nombre.trim();
      if (record.nombre || record.recibo || record.total) {
        outputRows.push([record.num, record.nombre, record.recibo, record.noPago,
                         record.fecha, record.c1_30, record.c31_60, record.c61_90,
                         record.c91mas, record.total]);
      }

      i = j;
    }
  }

  if (outputRows.length === 0) throw new Error('No se encontraron datos en el PDF. Verifica que sea el formato correcto.');

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(outputRows);
  XLSX.utils.book_append_sheet(wb, ws, 'Datos');
  XLSX.writeFile(wb, outputPath);
  return outputRows.length;
}

module.exports = { convertPdfToExcel };
