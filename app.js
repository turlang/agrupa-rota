async function descompactarDeflate(bytes) {
  const ds = new DecompressionStream('deflate-raw');
  const writer = ds.writable.getWriter();
  writer.write(bytes);
  writer.close();
  const buf = await new Response(ds.readable).arrayBuffer();
  return new TextDecoder('utf-8').decode(buf);
}

async function lerXLSXOffline(arrayBuffer) {
  const view = new DataView(arrayBuffer);
  const bytes = new Uint8Array(arrayBuffer);
  const decoder = new TextDecoder('utf-8');
  const arquivos = new Map();

  let eocdOffset = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocdOffset = i; break; }
  }
  if (eocdOffset === -1) throw new Error("Arquivo Excel inválido.");

  const cdOffset = view.getUint32(eocdOffset + 16, true);
  const totalEntries = view.getUint16(eocdOffset + 10, true);
  let pos = cdOffset;

  for (let i = 0; i < totalEntries; i++) {
    if (view.getUint32(pos, true) !== 0x02014b50) break;
    const compMethod = view.getUint16(pos + 10, true);
    const compSize = view.getUint32(pos + 20, true);
    const nameLen = view.getUint16(pos + 28, true);
    const extraLen = view.getUint16(pos + 30, true);
    const commentLen = view.getUint16(pos + 32, true);
    const localHeaderOffset = view.getUint32(pos + 42, true);
    const fileName = decoder.decode(bytes.slice(pos + 46, pos + 46 + nameLen));
    pos += 46 + nameLen + extraLen + commentLen;

    if (fileName.endsWith('.xml')) {
      const lNameLen = view.getUint16(localHeaderOffset + 26, true);
      const lExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + lNameLen + lExtraLen;
      const compData = bytes.slice(dataStart, dataStart + compSize);
      if (compMethod === 0) arquivos.set(fileName, decoder.decode(compData));
      else if (compMethod === 8) arquivos.set(fileName, await descompactarDeflate(compData));
    }
  }
  const sharedStrings = [];
  if (arquivos.has('xl/sharedStrings.xml')) {
    const xmlDoc = new DOMParser().parseFromString(arquivos.get('xl/sharedStrings.xml'), 'text/xml');
    const sis = xmlDoc.getElementsByTagName('si');
    for (let i = 0; i < sis.length; i++) {
      const ts = sis.item(i).getElementsByTagName('t');
      let texto = '';
      for (let j = 0; j < ts.length; j++) texto += ts.item(j).textContent;
      sharedStrings.push(texto);
    }
  }

  const sheetKey = Array.from(arquivos.keys()).find(k => k.startsWith('xl/worksheets/sheet')) || 'xl/worksheets/sheet1.xml';
  if (!arquivos.has(sheetKey)) throw new Error("Planilha não encontrada dentro do Excel.");

  const sheetDoc = new DOMParser().parseFromString(arquivos.get(sheetKey), 'text/xml');
  const rowNodes = sheetDoc.getElementsByTagName('row');
  const matriz = [];

  function colParaIndice(ref) {
    const letras = ref.replace(/[0-9]/g, '');
    let idx = 0;
    for (let i = 0; i < letras.length; i++) idx = idx * 26 + (letras.charCodeAt(i) - 64);
    return idx - 1;
  }

  for (let i = 0; i < rowNodes.length; i++) {
    const cells = rowNodes.item(i).getElementsByTagName('c');
    const linhaMap = new Map();
    let maxCol = 0;
    for (let j = 0; j < cells.length; j++) {
      const c = cells.item(j);
      const ref = c.getAttribute('r') || '';
      const colIdx = ref ? colParaIndice(ref) : j;
      if (colIdx > maxCol) maxCol = colIdx;
      const tipo = c.getAttribute('t');
      const vNode = c.getElementsByTagName('v').item(0);
      const isNode = c.getElementsByTagName('is').item(0);
      let valor = '';
      if (tipo === 's' && vNode) valor = sharedStrings.at(parseInt(vNode.textContent, 10)) ?? '';
      else if (tipo === 'inlineStr' && isNode) valor = isNode.textContent;
      else if (vNode) valor = vNode.textContent;
      linhaMap.set(colIdx, valor);
    }
    const linha = [];
    for (let k = 0; k <= maxCol; k++) linha.push(linhaMap.get(k) ?? '');
    matriz.push(linha);
  }
  return matriz;
}
function parseCSV(text) {
  const primeiraLinha = text.split(/\r?\n/).at(0) || '';
  const sep = (primeiraLinha.match(/;/g) || []).length > (primeiraLinha.match(/,/g) || []).length ? ';' : ',';
  const rows = [];
  let row = [], field = '', inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const c = text.charAt(i), next = text.charAt(i + 1);
    if (inQuotes) {
      if (c === '"' && next === '"') { field += '"'; i++; }
      else if (c === '"') { inQuotes = false; }
      else { field += c; }
    } else {
      if (c === '"') { inQuotes = true; }
      else if (c === sep) { row.push(field); field = ''; }
      else if (c === '\r' && next === '\n') { row.push(field); rows.push(row); row = []; field = ''; i++; }
      else if (c === '\n' || c === '\r') { row.push(field); rows.push(row); row = []; field = ''; }
      else { field += c; }
    }
  }
  if (field.length > 0 || row.length > 0) { row.push(field); rows.push(row); }
  return rows.filter(r => r.length > 1);
}

function separarPartesEndereco(endereco) {
  const texto = String(endereco || '').trim();
  const match = texto.match(/^([^\d,]+?)[,\s]+(\d+[A-Za-z]?)\b[,\s]*(.*)$/);
  if (match) return { rua: match.at(1).trim(), numero: match.at(2).trim(), complemento: match.at(3).trim() };
  const partes = texto.split(',');
  return {
    rua: (partes.at(0) || '').trim(),
    numero: (partes.at(1) || '').trim(),
    complemento: partes.slice(2).map(p => p.trim()).filter(Boolean).join(', ')
  };
}

function extrairNumeroPorta(endereco) {
  const { numero } = separarPartesEndereco(endereco);
  const match = numero.toUpperCase().match(/\d+/);
  return match ? String(parseInt(match.at(0), 10)) : (numero.toUpperCase().replace(/^(N|NUM|NUMERO|SN|S\/N)\b/g, '').trim() || 'SN');
}

