const { PDFParse } = require('pdf-parse');

const NIT_RE = /^([\d,]+)\s+(?:000\s+)?(.+?)\s+TELS/;
const CATEGORIA_RE = /^\d{6,10}\s+(NACIONALES|OTROS|TRANSPORTES FLETES)\b/;
const DOC_RE = /^([A-Za-z0-9]+[A-Za-z0-9 ]*-\d+-\d+)\s+(\d{4}\/\d{2}\/\d{2})\s+(\d{4}\/\d{2}\/\d{2})\s*\|\s*([^|]+?)\s*\|/;

const CATEGORIA_LABELS = {
  NACIONALES: 'Proveedores Nacionales',
  OTROS: 'Otros',
  'TRANSPORTES FLETES': 'Transportes Fletes',
};

function parseValor(raw) {
  const neg = raw.trim().endsWith('-');
  let v = raw.trim().replace(/-$/, '').replace(/,/g, '');
  const num = parseFloat(v);
  if (Number.isNaN(num)) return null;
  return neg ? -num : num;
}

/**
 * Parses raw extracted text from a "cartera" (EDADES CUENTAS POR PAGAR) SIIGO PDF.
 * Returns { recognized: bool, rows: [...] }
 */
function parseCarteraText(text) {
  const lines = text.split('\n');
  let currentNit = null;
  let currentName = null;
  let currentCategoria = null;
  const rows = [];
  let sawAnyMarker = false;

  for (const line of lines) {
    const nitMatch = line.match(NIT_RE);
    if (nitMatch) {
      currentNit = nitMatch[1].trim();
      currentName = nitMatch[2].trim();
      sawAnyMarker = true;
      continue;
    }
    const catMatch = line.match(CATEGORIA_RE);
    if (catMatch) {
      currentCategoria = CATEGORIA_LABELS[catMatch[1]] || catMatch[1];
      sawAnyMarker = true;
      continue;
    }
    const docMatch = line.match(DOC_RE);
    if (docMatch) {
      const [, docNum, fecha, vence, valorRaw] = docMatch;
      const valor = parseValor(valorRaw);
      if (valor === null) continue;
      rows.push({
        categoria: currentCategoria || 'Sin categoría',
        nit: currentNit,
        nombre: currentName,
        numero_documento: docNum.trim(),
        fecha_vencimiento: vence,
        valor,
      });
      sawAnyMarker = true;
    }
  }

  // Heuristic: a real "cartera" report always has the header phrase.
  const isCarteraFormat = /EDADES CUENTAS POR PAGAR/i.test(text) && sawAnyMarker;

  return { recognized: isCarteraFormat && rows.length > 0, rows };
}

async function extractTextFromBuffer(buffer) {
  const parser = new PDFParse({ data: buffer });
  const result = await parser.getText();
  await parser.destroy();
  return result.text;
}

module.exports = { parseCarteraText, extractTextFromBuffer };
