/**
 * Lector ligero y nativo de archivos Excel (.xlsx) para navegador.
 * Sin dependencias externas: usa el Central Directory del ZIP + DecompressionStream + DOMParser.
 * Compatible con archivos guardados desde Microsoft Excel, LibreOffice Calc y Google Sheets.
 */

const XlsxReader = (() => {
  const decoder = new TextDecoder('utf-8');

  /**
   * Encuentra el registro End of Central Directory (EOCD) desde el final del archivo ZIP.
   */
  function findEocdOffset(bytes) {
    const minOffset = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minOffset; i--) {
      if (
        bytes[i] === 0x50 &&
        bytes[i + 1] === 0x4b &&
        bytes[i + 2] === 0x05 &&
        bytes[i + 3] === 0x06
      ) {
        return i;
      }
    }
    throw new Error('El archivo no es un ZIP/.xlsx válido (no se encontró EOCD).');
  }

  /**
   * Descomprime un buffer deflate-raw usando la API nativa DecompressionStream.
   */
  async function inflateRaw(compressedBytes) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Tu navegador no soporta DecompressionStream. Actualiza el navegador para leer archivos .xlsx.');
    }
    const stream = new Blob([compressedBytes])
      .stream()
      .pipeThrough(new DecompressionStream('deflate-raw'));
    const buffer = await new Response(stream).arrayBuffer();
    return new Uint8Array(buffer);
  }

  /**
   * Extrae todas las entradas del archivo ZIP (.xlsx) leyendo el Central Directory.
   * Devuelve un Map<rutaNormalizada, Uint8Array>.
   */
  async function unzipEntries(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(arrayBuffer);
    const eocdOffset = findEocdOffset(bytes);

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    const cdOffset = view.getUint32(eocdOffset + 16, true);

    const files = new Map();
    let offset = cdOffset;

    for (let i = 0; i < totalEntries; i++) {
      const sig = view.getUint32(offset, true);
      if (sig !== 0x02014b50) {
        break;
      }

      const compressionMethod = view.getUint16(offset + 10, true);
      const compressedSize = view.getUint32(offset + 20, true);
      const fileNameLength = view.getUint16(offset + 28, true);
      const extraFieldLength = view.getUint16(offset + 30, true);
      const commentLength = view.getUint16(offset + 32, true);
      const localHeaderOffset = view.getUint32(offset + 42, true);

      const fileNameBytes = bytes.subarray(offset + 46, offset + 46 + fileNameLength);
      const fileName = decoder.decode(fileNameBytes).replace(/^\/+/, '');

      offset += 46 + fileNameLength + extraFieldLength + commentLength;

      // Omitir carpetas
      if (fileName.endsWith('/')) continue;

      // Leer cabecera local para ubicar el inicio real de los datos
      const localSig = view.getUint32(localHeaderOffset, true);
      if (localSig !== 0x04034b50) continue;

      const localNameLen = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      const rawData = bytes.subarray(dataStart, dataStart + compressedSize);

      if (compressionMethod === 0) {
        files.set(fileName, rawData);
      } else if (compressionMethod === 8) {
        const inflated = await inflateRaw(rawData);
        files.set(fileName, inflated);
      }
    }

    return files;
  }

  function parseXml(files, path) {
    const entry = files.get(path);
    if (!entry) return null;
    const text = decoder.decode(entry);
    return new DOMParser().parseFromString(text, 'application/xml');
  }

  function getElementsByLocalName(root, localName) {
    if (!root) return [];
    const all = root.getElementsByTagName('*');
    const result = [];
    for (let i = 0; i < all.length; i++) {
      if (all[i].localName === localName) {
        result.push(all[i]);
      }
    }
    return result;
  }

  function getDirectChildrenByLocalName(parent, localName) {
    const result = [];
    if (!parent) return result;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const node = parent.childNodes[i];
      if (node.nodeType === 1 && node.localName === localName) {
        result.push(node);
      }
    }
    return result;
  }

  /**
   * Convierte una referencia de columna Excel ("A", "B", "AA") a índice base 0.
   */
  function colLettersToIndex(letters) {
    let index = 0;
    for (let i = 0; i < letters.length; i++) {
      index = index * 26 + (letters.charCodeAt(i) - 64);
    }
    return index - 1;
  }

  /**
   * Extrae la tabla de cadenas compartidas (xl/sharedStrings.xml).
   */
  function parseSharedStrings(files) {
    const doc = parseXml(files, 'xl/sharedStrings.xml');
    if (!doc) return [];

    const siNodes = getElementsByLocalName(doc, 'si');
    return siNodes.map((si) => {
      const tNodes = getElementsByLocalName(si, 't');
      return tNodes.map((t) => t.textContent || '').join('');
    });
  }

  /**
   * Resuelve una ruta relativa de relación OOXML respecto a `xl/`.
   */
  function resolveXlTarget(target) {
    const clean = target.replace(/^\/+/, '');
    if (clean.startsWith('xl/')) return clean;
    if (clean.startsWith('../')) return clean.replace(/^\.\.\//, '');
    return `xl/${clean}`;
  }

  /**
   * Lee la lista de hojas y sus rutas reales desde workbook.xml y workbook.xml.rels.
   */
  function parseWorkbookSheets(files) {
    const workbookDoc = parseXml(files, 'xl/workbook.xml');
    const relsDoc = parseXml(files, 'xl/_rels/workbook.xml.rels');

    if (!workbookDoc) {
      throw new Error('No se encontró xl/workbook.xml dentro del archivo Excel.');
    }

    const relMap = new Map();
    if (relsDoc) {
      const relNodes = getElementsByLocalName(relsDoc, 'Relationship');
      for (const rel of relNodes) {
        const id = rel.getAttribute('Id');
        const target = rel.getAttribute('Target');
        if (id && target) {
          relMap.set(id, resolveXlTarget(target));
        }
      }
    }

    const sheetNodes = getElementsByLocalName(workbookDoc, 'sheet');
    return sheetNodes.map((sheet, idx) => {
      const name = sheet.getAttribute('name') || `Hoja${idx + 1}`;
      const rId =
        sheet.getAttribute('r:id') ||
        sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const path = (rId && relMap.get(rId)) || `xl/worksheets/sheet${idx + 1}.xml`;
      return { name, path };
    });
  }

  /**
   * Convierte una hoja XML en matriz de filas (Array<Array<string>>).
   */
  function parseSheetRows(sheetDoc, sharedStrings) {
    if (!sheetDoc) return [];
    const sheetData = getElementsByLocalName(sheetDoc, 'sheetData')[0];
    if (!sheetData) return [];

    const rowNodes = getDirectChildrenByLocalName(sheetData, 'row');
    const rows = [];

    for (const rowNode of rowNodes) {
      const cells = getDirectChildrenByLocalName(rowNode, 'c');
      const rowValues = [];
      let fallbackCol = 0;

      for (const cell of cells) {
        const ref = cell.getAttribute('r') || '';
        const match = ref.match(/^([A-Z]+)/i);
        const colIdx = match ? colLettersToIndex(match[1].toUpperCase()) : fallbackCol;
        fallbackCol = colIdx + 1;

        const type = cell.getAttribute('t') || '';
        let value = '';

        if (type === 's') {
          const vNode = getDirectChildrenByLocalName(cell, 'v')[0];
          const strIdx = vNode ? parseInt(vNode.textContent || '', 10) : NaN;
          value = Number.isFinite(strIdx) && sharedStrings[strIdx] !== undefined ? sharedStrings[strIdx] : '';
        } else if (type === 'inlineStr') {
          const isNode = getDirectChildrenByLocalName(cell, 'is')[0];
          const tNodes = getElementsByLocalName(isNode, 't');
          value = tNodes.map((t) => t.textContent || '').join('');
        } else if (type === 'b') {
          const vNode = getDirectChildrenByLocalName(cell, 'v')[0];
          value = vNode && vNode.textContent === '1' ? 'Sí' : 'No';
        } else {
          const vNode = getDirectChildrenByLocalName(cell, 'v')[0];
          value = vNode ? vNode.textContent || '' : '';
        }

        rowValues[colIdx] = value;
      }

      // Normalizar huecos undefined a ""
      for (let i = 0; i < rowValues.length; i++) {
        if (rowValues[i] === undefined) rowValues[i] = '';
      }

      if (rowValues.some((v) => String(v).trim() !== '')) {
        rows.push(rowValues);
      }
    }

    return rows;
  }

  /**
   * Lee un ArrayBuffer de un archivo .xlsx y devuelve { sheetNames, sheets: { [nombre]: rows[][] } }.
   */
  async function parseArrayBuffer(arrayBuffer) {
    const files = await unzipEntries(arrayBuffer);
    const sharedStrings = parseSharedStrings(files);
    const sheetDefs = parseWorkbookSheets(files);

    const sheets = {};
    const sheetNames = [];

    for (const def of sheetDefs) {
      const sheetDoc = parseXml(files, def.path);
      sheets[def.name] = parseSheetRows(sheetDoc, sharedStrings);
      sheetNames.push(def.name);
    }

    return { sheetNames, sheets };
  }

  /**
   * Convierte una matriz de filas (con fila 0 como encabezados) a objetos clave-valor.
   */
  function rowsToObjects(rows) {
    if (!rows || rows.length < 2) return [];
    const headers = rows[0].map((h) => String(h || '').trim());
    const items = [];

    for (let r = 1; r < rows.length; r++) {
      const row = rows[r];
      const obj = {};
      let hasData = false;

      for (let c = 0; c < headers.length; c++) {
        const key = headers[c];
        if (!key) continue;
        const val = row[c] !== undefined ? String(row[c]).trim() : '';
        obj[key] = val;
        if (val !== '') hasData = true;
      }

      if (hasData) items.push(obj);
    }

    return items;
  }

  return {
    parseArrayBuffer,
    rowsToObjects,
  };
})();
