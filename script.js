function parseCSV(text) {
  const rows = [];
  let row = [], field = '', inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const c = text[i], next = text[i + 1];
    if (inQuotes) {
      if (c === '"' && next === '"') {
        field += '"';
        i++;
      } else if (c === '"') {
        inQuotes = false;
      } else {
        field += c;
      }
    } else {
      if (c === '"') {
        inQuotes = true;
      } else if (c === ',') {
        row.push(field);
        field = '';
      } else if (c === '\r' && next === '\n') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
        i++;
      } else if (c === '\n' || c === '\r') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
      } else {
        field += c;
      }
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  return rows.filter(r => r.length > 1);
}

function gerarChaveEndereco(endereco) {
  if (!endereco) return "";
  const partes = endereco.split(',');
  let base = partes.length >= 2 ? partes[0] + ' ' + partes[1] : partes[0];
  
  base = base.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
  base = base.replace(/[^\w\s]/g, ' ');

  const mapa = [
    [/\bR\b/g, 'RUA'], [/\bAV\b/g, 'AVENIDA'], [/\bAL\b/g, 'ALAMEDA'],
    [/\bPC\b/g, 'PRACA'], [/\bTV\b/g, 'TRAVESSA'], [/\bEST\b/g, 'ESTRADA'],
    [/\bROD\b/g, 'RODOVIA'], [/\bPRF\b/g, 'PROFESSOR'], [/\bPROF\b/g, 'PROFESSOR'],
    [/\bCONS\b/g, 'CONSELHEIRO'], [/\bDES\b/g, 'DESEMBARGADOR'],
    [/\bDR\b/g, 'DOUTOR'], [/\bDRA\b/g, 'DOUTORA'], [/\bENG\b/g, 'ENGENHEIRO'],
    [/\bCEL\b/g, 'CORONEL'], [/\bGEN\b/g, 'GENERAL'], [/\bMAL\b/g, 'MARECHAL'],
    [/\bBRIG\b/g, 'BRIGADEIRO'], [/\bPRES\b/g, 'PRESIDENTE'],
    [/\bSTA\b/g, 'SANTA'], [/\bSTO\b/g, 'SANTO'], [/\bS\b/g, 'SAO'],
    [/\bJD\b/g, 'JARDIM'], [/\bVL\b/g, 'VILA'], [/\bPQ\b/g, 'PARQUE'],
    [/\b(N|NUM|NUMERO)\b/g, '']
  ];

  for (const [regex, troca] of mapa) {
    base = base.replace(regex, troca);
  }

  base = base.replace(/\s+/g, ' ').trim();

  if (!/^(RUA|AVENIDA|ALAMEDA|PRACA|TRAVESSA|VIELA|ESTRADA|RODOVIA|LARGO)\b/.test(base)) {
    base = 'RUA ' + base;
  }

  base = base.replace(/\b0+(\d+)\b/g, '$1');
  return base;
}

function formatarAddressLine1(endereco) {
  const partes = endereco.split(',');
  let rua = (partes[0] || '').trim();
  let num = (partes[1] || '').trim();

  rua = rua.replace(/^(R\.|R|Rua)\s+/i, 'Rua ')
           .replace(/^(Av\.|Av|Avenida)\s+/i, 'Avenida ')
           .replace(/^(Al\.|Al|Alameda)\s+/i, 'Alameda ')
           .replace(/^(Pç\.|Pc\.|Pc|Praça|Praca)\s+/i, 'Praça ');

  return num ? `${rua}, ${num}` : rua;
}

function extrairComplemento(endereco) {
  const partes = endereco.split(',');
  if (partes.length > 2) {
    return partes.slice(2).map(p => p.trim()).filter(Boolean).join(', ');
  }
  return '';
}

function escaparCSV(valor) {
  const str = String(valor ?? '');
  if (str.includes(',') || str.includes('"') || str.includes('\n')) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

document.getElementById('csvInput').addEventListener('change', function(e) {
  const divErro = document.getElementById('erro');
  const divRes = document.getElementById('resultado');
  divErro.style.display = 'none';
  divRes.style.display = 'none';

  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function(event) {
    try {
      const linhas = parseCSV(event.target.result);
      if (linhas.length < 2) {
        divErro.textContent = "Arquivo vazio ou inválido.";
        divErro.style.display = 'block';
        return;
      }

      const cabecalho = linhas[0].map(h => h.replace(/^\uFEFF/, '').trim());
      const idxSeq = cabecalho.indexOf('Sequence');
      const idxAddr = cabecalho.indexOf('Destination Address');
      const idxBairro = cabecalho.indexOf('Bairro');
      const idxCity = cabecalho.indexOf('City');
      const idxZip = cabecalho.indexOf('Zipcode/Postal code');

      if (idxAddr === -1 || idxSeq === -1) {
        divErro.textContent = "Colunas não encontradas. Verifique se enviou o CSV da Shopee.";
        divErro.style.display = 'block';
        return;
      }

      const registros = linhas.slice(1).map(cols => {
        const seqRaw = (cols[idxSeq] || '').trim();
        const seqNum = parseInt(seqRaw, 10);
        return {
          seqRaw,
          seqNum: isNaN(seqNum) ? 0 : seqNum,
          addr: (cols[idxAddr] || '').trim(),
          bairro: (cols[idxBairro] || '').trim(),
          city: (cols[idxCity] || '').trim(),
          zip: (cols[idxZip] || '').trim()
        };
      }).sort((a, b) => a.seqNum - b.seqNum);

      const grupos = new Map();
      for (const item of registros) {
        const chave = gerarChaveEndereco(item.addr);
        if (!grupos.has(chave)) {
          grupos.set(chave, {
            addr1: formatarAddressLine1(item.addr),
            comps: [],
            bairro: item.bairro,
            city: item.city,
            zip: item.zip,
            seqs: []
          });
        }
        const g = grupos.get(chave);
        const comp = extrairComplemento(item.addr);
        if (comp && !g.comps.includes(comp)) g.comps.push(comp);
        if (item.seqRaw) g.seqs.push(item.seqRaw);
      }

      const saidaLinhas = [
        ['Address Line 1', 'Address Line 2', 'Bairro', 'City', 'Postal Code', 'Pacotes Na Parada'].join(',')
      ];

      grupos.forEach(g => {
        let pacotesStr = g.seqs.join(', ');
        if (g.seqs.length >= 5) {
          pacotesStr += `; Total: ${g.seqs.length} pacotes.`;
        }
        const linhaCSV = [
          escaparCSV(g.addr1),
          escaparCSV(g.comps.join(' / ')),
          escaparCSV(g.bairro),
          escaparCSV(g.city),
          escaparCSV(g.zip),
          escaparCSV(pacotesStr)
        ].join(',');
        saidaLinhas.push(linhaCSV);
      });

      const csvFinal = '\uFEFF' + saidaLinhas.join('\n');
      const blob = new Blob([csvFinal], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);

      const btnDownload = document.getElementById('btnDownload');
      btnDownload.href = url;
      document.getElementById('resDetalhes').textContent = 
        `${registros.length} pacotes agrupados em ${grupos.size} paradas.`;
      divRes.style.display = 'block';

      btnDownload.click();
    } catch (err) {
      divErro.textContent = "Erro ao processar: " + err.message;
      divErro.style.display = 'block';
    }
  };
  reader.readAsText(file, 'UTF-8');
});
