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
function separarPartesEndereco(endereco) {
  const texto = String(endereco || '').trim();
  const match = texto.match(/^([^\d,]+?)[,\s]+(\d+[A-Za-z]?)\b[,\s]*(.*)$/);
  if (match) {
    return {
      rua: match.at(1).trim(),
      numero: match.at(2).trim(),
      complemento: match.at(3).trim()
    };
  }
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
  if (match) return String(parseInt(match.at(0), 10));
  return numero.toUpperCase().replace(/^(N|NUM|NUMERO|SN|S\/N)\b/g, '').trim() || 'SN';
}

function gerarChaveEndereco(endereco) {
  if (!endereco) return "";
  const { rua: ruaRaw } = separarPartesEndereco(endereco);
  let rua = ruaRaw.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
  rua = rua.replace(/[^\w\s]/g, ' ');
  rua = rua.replace(/\b(R|RUA|AV|AVENIDA|AL|ALAMEDA|PC|PRACA|TV|TRAVESSA|EST|ESTRADA|ROD|RODOVIA|VL|VIELA|LG|LARGO|PTE|PONTE|VD|VIADUTO|PCA)\b/g, ' ');
  rua = rua.replace(/\b(DE|DA|DO|DOS|DAS|E)\b/g, ' ');

  const mapa = new Map([
    [/\bCON\b/g, 'CONEGO'], [/\bCONEGO\b/g, 'CONEGO'],
    [/\bPRF\b/g, 'PROFESSOR'], [/\bPROF\b/g, 'PROFESSOR'], [/\bPROFA\b/g, 'PROFESSORA'],
    [/\bCONS\b/g, 'CONSELHEIRO'], [/\bDES\b/g, 'DESEMBARGADOR'], [/\bDESEMB\b/g, 'DESEMBARGADOR'],
    [/\bDR\b/g, 'DOUTOR'], [/\bDRA\b/g, 'DOUTORA'], [/\bDRS\b/g, 'DOUTORES'],
    [/\bENG\b/g, 'ENGENHEIRO'], [/\bENGO\b/g, 'ENGENHEIRO'], [/\bENGA\b/g, 'ENGENHEIRA'],
    [/\bCEL\b/g, 'CORONEL'], [/\bTEN\b/g, 'TENENTE'], [/\bCAP\b/g, 'CAPITAO'],
    [/\bMAJ\b/g, 'MAJOR'], [/\bSARG\b/g, 'SARGENTO'], [/\bSGT\b/g, 'SARGENTO'],
    [/\bGEN\b/g, 'GENERAL'], [/\bMAL\b/g, 'MARECHAL'], [/\bBRIG\b/g, 'BRIGADEIRO'],
    [/\bALM\b/g, 'ALMIRANTE'], [/\bPRES\b/g, 'PRESIDENTE'], [/\bGOV\b/g, 'GOVERNADOR'],
    [/\bPREF\b/g, 'PREFEITO'], [/\bSEN\b/g, 'SENADOR'], [/\bDEP\b/g, 'DEPUTADO'],
    [/\bVER\b/g, 'VEREADOR'], [/\bMIN\b/g, 'MINISTRO'], [/\bEMB\b/g, 'EMBAIXADOR'],
    [/\bCOM\b/g, 'COMENDADOR'], [/\bCOMEND\b/g, 'COMENDADOR'], [/\bBAR\b/g, 'BARAO'],
    [/\bVISC\b/g, 'VISCONDE'], [/\bMARQ\b/g, 'MARQUES'], [/\bCONDE\b/g, 'CONDE'],
    [/\bPE\b/g, 'PADRE'], [/\bFR\b/g, 'FREI'], [/\bMONS\b/g, 'MONSENHOR'],
    [/\bCARD\b/g, 'CARDEAL'], [/\bBPO\b/g, 'BISPO'], [/\bMME\b/g, 'MADAME'],
    [/\bSTA\b/g, 'SANTA'], [/\bSTO\b/g, 'SANTO'], [/\bS\b/g, 'SAO'],
    [/\bNS\b/g, 'NOSSA SENHORA'], [/\bN\s+SRA\b/g, 'NOSSA SENHORA'],
    [/\bJD\b/g, 'JARDIM'], [/\bPQ\b/g, 'PARQUE'], [/\bCH\b/g, 'CHACARA'],
    [/\bRES\b/g, 'RESIDENCIAL'], [/\bCOND\b/g, 'CONDOMINIO'], [/\bED\b/g, 'EDIFICIO']
  ]);

  mapa.forEach((troca, regex) => { rua = rua.replace(regex, troca); });
  rua = rua.replace(/\b[A-Z]\b/g, ' ').replace(/\s+/g, ' ').trim();
  return `${rua} | ${extrairNumeroPorta(endereco)}`;
}

function formatarAddressLine1(endereco) {
  let { rua, numero } = separarPartesEndereco(endereco);
  rua = rua.replace(/^(R\.|R|Rua)\s+/i, 'Rua ').replace(/^(Av\.|Av|Avenida)\s+/i, 'Avenida ')
           .replace(/^(Al\.|Al|Alameda)\s+/i, 'Alameda ').replace(/^(Pç\.|Pc\.|Pc|Praça|Praca)\s+/i, 'Praça ')
           .replace(/\bCon\.?\b/gi, 'Cônego').replace(/\bCard\.?\b/gi, 'Cardeal')
           .replace(/\bPrf\.?\b/gi, 'Professor').replace(/\bProf\.?\b/gi, 'Professor')
           .replace(/\bCons\.?\b/gi, 'Conselheiro').replace(/\bDes\.?\b/gi, 'Desembargador')
           .replace(/\bBrig\.?\b/gi, 'Brigadeiro').replace(/\bEng\.?\b/gi, 'Engenheiro')
           .replace(/\bDr\.?\b/gi, 'Doutor').replace(/\bDra\.?\b/gi, 'Doutora');
  return numero ? `${rua}, ${numero}` : rua;
}

function extrairComplemento(endereco) {
  return separarPartesEndereco(endereco).complemento;
}


