// planilhas-pro — ingestao de planilha CSV: recebe o texto, devolve estrutura,
// resumo estatistico, series prontas para grafico e resumo para relatorio.
// Sem banco, sem KV, sem coleta externa: processa e devolve, nada fica guardado.
// Leitura publica sem chave; escrita e exclusao recusadas com 405.
// POST /api/planilhas/analisar e processamento com corpo (nada e salvo),
// no mesmo desenho do POST de gerar da pdf-pro/danfe-pro.
// XLSX entrou no lote 2 (2026-12-25): leitor proprio de OOXML (ZIP pelo diretorio
// central + DecompressionStream + XML), sem dependencia. A grade de cada aba e
// convertida e passa pelo MESMO pipeline de analise do CSV.
const VERSAO = "1.1.0";
const SERVICO = "planilhas-pro";

// Limites declarados da ingestao (por chamada)
const MAX_BYTES = 262144;      // 256 KB de texto CSV
const MAX_LINHAS = 5000;       // linhas de dados (sem o cabecalho)
const MAX_COLUNAS = 100;
const MAX_PONTOS_SERIE = 1000; // teto dos pontos devolvidos em graficos.series

// ---- limitador interno por pontos, por isolate e por IP (contagem aproximada) ----
// Analisar custa 5 pontos; rotas leves custam 1. Mesmo desenho de pontos da danfe-pro.
const LIM_PONTOS_MIN = 300;
const CUSTO_ANALISAR = 5;
const buckets = new Map();
function limitar(ip, custo) {
  const agora = Date.now();
  let b = buckets.get(ip);
  if (!b) b = { inicioMin: agora, pontos: 0 };
  if (agora - b.inicioMin > 60000) { b.inicioMin = agora; b.pontos = 0; }
  b.pontos += custo;
  buckets.set(ip, b);
  if (buckets.size > 5000) buckets.clear();
  const restante = Math.max(0, LIM_PONTOS_MIN - b.pontos);
  const excedeu = b.pontos > LIM_PONTOS_MIN;
  const retry = excedeu ? Math.max(1, Math.ceil((b.inicioMin + 60000 - agora) / 1000)) : 0;
  return { excedeu, restante, retry };
}

// ---- utilidades ----
const r4 = (n) => Math.round(n * 10000) / 10000;
function json(corpo, status = 200, extra = {}) {
  const texto = JSON.stringify(corpo, null, 2);
  return new Response(texto, {
    status,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      "Content-Length": String(new TextEncoder().encode(texto).length),
      "Access-Control-Allow-Origin": "*",
      "Access-Control-Allow-Methods": "GET, HEAD, POST, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type, Authorization, x-api-key, If-None-Match",
      ...extra
    }
  });
}
function erro(status, codigo, mensagem, extra = {}) {
  return json({ ok: false, erro: codigo, mensagem, ...extra }, status);
}

// ---- numero no formato brasileiro e internacional ----
// Aceita: 1234.56 | 1234,56 | 1.234,56 | 1.234 | R$ 1.234,56 | 12% (vira 0.12)
// Devolve { valor, percentual } ou null quando nao e numero.
function parseNumero(bruto) {
  if (typeof bruto !== "string") return null;
  let s = bruto.trim().replace(/^R\$\s*/, "").replace(/\s+/g, "");
  if (s === "") return null;
  let percentual = false;
  if (s.endsWith("%")) { percentual = true; s = s.slice(0, -1); }
  let v = null;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) v = Number(s.replace(/\./g, "").replace(",", "."));
  else if (/^-?\d+(,\d+)?$/.test(s)) v = Number(s.replace(",", "."));
  else if (/^-?\d+(\.\d+)?$/.test(s)) v = Number(s);
  if (v === null || !Number.isFinite(v)) return null;
  if (percentual) v = v / 100;
  return { valor: v, percentual };
}
function ehData(s) {
  let m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m) { const mo = +m[2], d = +m[3]; return mo >= 1 && mo <= 12 && d >= 1 && d <= 31; }
  m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
  if (m) { const d = +m[1], mo = +m[2]; return mo >= 1 && mo <= 12 && d >= 1 && d <= 31; }
  return false;
}

// ---- parser CSV proprio (RFC 4180): aspas, aspas escapadas, quebra dentro de aspas ----
function dividirLinha(linha, delim) {
  const campos = [];
  let atual = "", dentroAspas = false;
  for (let i = 0; i < linha.length; i++) {
    const c = linha[i];
    if (dentroAspas) {
      if (c === '"') {
        if (linha[i + 1] === '"') { atual += '"'; i++; }
        else dentroAspas = false;
      } else atual += c;
    } else if (c === '"') dentroAspas = true;
    else if (c === delim) { campos.push(atual); atual = ""; }
    else atual += c;
  }
  campos.push(atual);
  return campos;
}
// Quebra o texto em registros respeitando aspas (quebra de linha dentro de aspas nao separa)
function registros(texto) {
  const regs = [];
  let atual = "", dentroAspas = false;
  for (let i = 0; i < texto.length; i++) {
    const c = texto[i];
    if (c === '"') {
      if (dentroAspas && texto[i + 1] === '"') { atual += '""'; i++; continue; }
      dentroAspas = !dentroAspas; atual += c; continue;
    }
    if (!dentroAspas && (c === "\n" || c === "\r")) {
      if (c === "\r" && texto[i + 1] === "\n") i++;
      regs.push(atual); atual = ""; continue;
    }
    atual += c;
  }
  if (atual !== "" || texto.endsWith("\n") || texto.endsWith("\r")) regs.push(atual);
  return regs;
}
function detectarDelimitador(texto) {
  const candidatos = [",", ";", "\t", "|"];
  const amostra = registros(texto).filter(l => l.trim() !== "").slice(0, 5);
  if (!amostra.length) return ",";
  let melhor = ",", melhorPontos = -1;
  for (const d of candidatos) {
    const contagens = amostra.map(l => dividirLinha(l, d).length);
    const base = contagens[0];
    if (base <= 1) continue;
    const consistentes = contagens.filter(c => c === base).length;
    const pontos = consistentes * 100 + base;
    if (pontos > melhorPontos) { melhorPontos = pontos; melhor = d; }
  }
  return melhor;
}

// ---- analise da planilha ----
function analisarCSV(textoBruto, opcoes = {}) {
  let texto = textoBruto;
  if (texto.charCodeAt(0) === 0xFEFF) texto = texto.slice(1); // BOM
  const bytes = new TextEncoder().encode(texto).length;
  if (bytes > MAX_BYTES) return { falha: erro(413, "LIMITE_EXCEDIDO", `CSV com ${bytes} bytes; o limite por chamada e ${MAX_BYTES} bytes (256 KB). Divida a planilha ou reduza as colunas.`) };
  if (texto.trim() === "") return { falha: erro(400, "CSV_VAZIO", "O corpo esta vazio. Envie o texto CSV no corpo do POST ou no parametro ?csv=.") };

  const delim = opcoes.delimitador && [",", ";", "\t", "|"].includes(opcoes.delimitador)
    ? opcoes.delimitador : detectarDelimitador(texto);
  const regs = registros(texto).filter(l => l.trim() !== "");
  if (!regs.length) return { falha: erro(400, "CSV_VAZIO", "Nenhuma linha aproveitavel no CSV.") };

  const grade = regs.map(l => dividirLinha(l, delim).map(c => c.trim()));
  const temCabecalho = opcoes.cabecalho !== false;
  let nomesBrutos, dados;
  if (temCabecalho) { nomesBrutos = grade[0]; dados = grade.slice(1); }
  else { nomesBrutos = grade[0].map((_, i) => `coluna_${i + 1}`); dados = grade; }

  if (nomesBrutos.length > MAX_COLUNAS) return { falha: erro(413, "LIMITE_EXCEDIDO", `${nomesBrutos.length} colunas; o limite e ${MAX_COLUNAS}.`) };
  if (dados.length > MAX_LINHAS) return { falha: erro(413, "LIMITE_EXCEDIDO", `${dados.length} linhas de dados; o limite por chamada e ${MAX_LINHAS}.`) };

  // nomes unicos: vazio vira coluna_N; repetido ganha sufixo _2, _3...
  const vistos = new Map();
  const nomes = nomesBrutos.map((n, i) => {
    let nome = n === "" ? `coluna_${i + 1}` : n;
    const k = (vistos.get(nome) || 0) + 1;
    vistos.set(nome, k);
    if (k > 1) nome = `${nome}_${k}`;
    return nome;
  });
  const nCol = nomes.length;

  // erros de contagem de campos por linha (a linha e ajustada: falta vira vazio, sobra e cortada)
  const erros = [];
  const linhasGrade = dados.map((campos, idx) => {
    if (campos.length !== nCol) {
      erros.push({ linha: idx + (temCabecalho ? 2 : 1), esperado: nCol, encontrado: campos.length, ajuste: campos.length < nCol ? "completada com vazios" : "excedente cortado" });
      const a = campos.slice(0, nCol);
      while (a.length < nCol) a.push("");
      return a;
    }
    return campos;
  });

  // tipagem por coluna e estatistica
  const colunas = nomes.map((nome, ci) => {
    const celulas = linhasGrade.map(l => l[ci]);
    const naoVazias = celulas.filter(c => c !== "");
    const vazios = celulas.length - naoVazias.length;
    const numeros = [], datas = [];
    let percentuais = 0;
    for (const c of naoVazias) {
      const p = parseNumero(c);
      if (p) { numeros.push(p.valor); if (p.percentual) percentuais++; }
      else if (ehData(c)) datas.push(c);
    }
    let tipo;
    if (naoVazias.length === 0) tipo = "vazia";
    else if (numeros.length === naoVazias.length) tipo = "numero";
    else if (datas.length === naoVazias.length) tipo = "data";
    else if (numeros.length / naoVazias.length >= 0.8) tipo = "numero";
    else if (numeros.length > 0 || datas.length > 0) tipo = "misto";
    else tipo = "texto";
    const col = { indice: ci, nome, tipo, valores: naoVazias.length, vazios };
    if (tipo === "numero" && numeros.length) {
      const ordenados = [...numeros].sort((a, b) => a - b);
      const soma = numeros.reduce((a, b) => a + b, 0);
      const meio = Math.floor(ordenados.length / 2);
      col.estatistica = {
        contagem: numeros.length,
        soma: r4(soma),
        media: r4(soma / numeros.length),
        minimo: ordenados[0],
        maximo: ordenados[ordenados.length - 1],
        mediana: ordenados.length % 2 ? ordenados[meio] : r4((ordenados[meio - 1] + ordenados[meio]) / 2)
      };
      if (percentuais > 0) col.estatistica.percentuais_lidos = percentuais;
    }
    if (tipo === "data" && datas.length) {
      const chave = (d) => { const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(d); return m ? `${m[3]}-${m[2]}-${m[1]}` : d; };
      const ordenadas = [...datas].sort((a, b) => chave(a) < chave(b) ? -1 : 1);
      col.periodo = { de: ordenadas[0], ate: ordenadas[ordenadas.length - 1] };
    }
    return col;
  });

  // linhas tipadas (numero vira numero, vazio vira null, resto fica texto)
  const linhas = linhasGrade.map(campos => {
    const obj = {};
    campos.forEach((c, ci) => {
      if (c === "") { obj[nomes[ci]] = null; return; }
      const col = colunas[ci];
      if (col.tipo === "numero") { const p = parseNumero(c); obj[nomes[ci]] = p ? p.valor : c; }
      else obj[nomes[ci]] = c;
    });
    return obj;
  });

  // series prontas para a graficos-pro: rotulos + uma serie por coluna numerica
  const colRotulo = colunas.find(c => c.tipo === "texto") || colunas.find(c => c.tipo === "data") || colunas[0];
  const colsNum = colunas.filter(c => c.tipo === "numero");
  const truncado = linhas.length > MAX_PONTOS_SERIE;
  const base = truncado ? linhas.slice(0, MAX_PONTOS_SERIE) : linhas;
  const graficos = {
    rotulos_coluna: colRotulo ? colRotulo.nome : null,
    rotulos: colRotulo ? base.map(l => l[colRotulo.nome]) : [],
    series: colsNum.map(c => ({ coluna: c.nome, valores: base.map(l => (typeof l[c.nome] === "number" ? l[c.nome] : null)) })),
    pontos: base.length,
    truncado
  };
  // serie x/y explicita quando pedida
  let serieXY = null;
  if (opcoes.x && opcoes.y) {
    const cx = colunas.find(c => c.nome === opcoes.x), cy = colunas.find(c => c.nome === opcoes.y);
    if (!cx || !cy) return { falha: erro(400, "COLUNA_NAO_ENCONTRADA", `Coluna x ou y nao existe. Colunas: ${nomes.join(", ")}.`, { parametro: !cx ? "x" : "y" }) };
    if (cy.tipo !== "numero") return { falha: erro(400, "COLUNA_NAO_NUMERICA", `A coluna y (${opcoes.y}) precisa ser numerica; o tipo dela e ${cy.tipo}.`, { parametro: "y" }) };
    serieXY = { x: cx.nome, y: cy.nome, pontos: base.map(l => ({ x: l[cx.nome], y: typeof l[cy.nome] === "number" ? l[cy.nome] : null })) };
  }

  // resumo pronto para relatorio (relatorios-pro consome dado estruturado assim)
  const resumo = {
    total_linhas: linhas.length,
    total_colunas: nCol,
    colunas: colunas.map(c => ({ nome: c.nome, tipo: c.tipo })),
    totais: Object.fromEntries(colunas.filter(c => c.estatistica).map(c => [c.nome, c.estatistica.soma])),
    medias: Object.fromEntries(colunas.filter(c => c.estatistica).map(c => [c.nome, c.estatistica.media]))
  };
  const colData = colunas.find(c => c.tipo === "data" && c.periodo);
  if (colData) resumo.periodo = { coluna: colData.nome, ...colData.periodo };

  return {
    corpo: {
      ok: true,
      formato: "csv",
      delimitador: delim === "\t" ? "tab" : delim,
      cabecalho: temCabecalho,
      estrutura: { colunas, total_linhas: linhas.length, total_colunas: nCol },
      linhas,
      graficos,
      ...(serieXY ? { serie_xy: serieXY } : {}),
      resumo,
      erros,
      calculo: {
        metodo: "parser CSV proprio (RFC 4180: aspas e aspas escapadas); delimitador detectado entre , ; tab | pela primeira linha e consistencia das seguintes; numero aceita 1.234,56, 1234,56, 1234.56 e R$; tipo da coluna pela maioria das celulas nao vazias (>=80% numeros = numero)",
        fatores: { bytes_recebidos: bytes, linhas_brutas: regs.length, colunas: nCol }
      },
      aviso: "A API processa e devolve: nada do CSV fica guardado. Estatistica e calculada sobre as celulas numericas da coluna; celula vazia nao entra na conta e aparece em vazios."
    }
  };
}

const CSV_EXEMPLO = "produto,quantidade,preco\ncaneta,10,2.50\nlapis,5,1.20\ncaderno,3,15.00";


// ---- leitor XLSX proprio (OOXML/ECMA-376), sem dependencia ----
// ZIP lido pelo diretorio central; entradas descomprimidas com DecompressionStream
// (deflate-raw) ou guardadas (stored). XML lido com extrator proprio, so dos
// elementos do formato: workbook, relationships, sharedStrings, styles, worksheet.
// Erros viram excecao { statusHttp, codigo, mensagem } e a rota responde honesto:
// nada de leitura parcial silenciosa.
function falhaXLSX(statusHttp, codigo, mensagem) { const e = new Error(mensagem); e.statusHttp = statusHttp; e.codigo = codigo; return e; }
const _u16 = (b, o) => b[o] | (b[o + 1] << 8);
const _u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;

async function _inflar(dados, metodo) {
  if (metodo === 0) return dados;
  if (metodo !== 8) throw falhaXLSX(415, "XLSX_COMPACTACAO_NAO_SUPORTADA", `Entrada do ZIP com metodo de compactacao ${metodo}; esta API le stored (0) e deflate (8), os dois que Excel, LibreOffice e Google Sheets gravam.`);
  try {
    const ds = new DecompressionStream("deflate-raw");
    const buf = await new Response(new Blob([dados]).stream().pipeThrough(ds)).arrayBuffer();
    return new Uint8Array(buf);
  } catch { throw falhaXLSX(400, "XLSX_CORROMPIDO", "Uma entrada do ZIP nao descomprimiu (deflate invalido). O arquivo parece corrompido."); }
}
async function abrirZip(bytes) {
  let eocd = -1;
  const inicio = Math.max(0, bytes.length - 65557);
  for (let i = bytes.length - 22; i >= inicio; i--) { if (_u32(bytes, i) === 0x06054b50) { eocd = i; break; } }
  if (eocd < 0) throw falhaXLSX(400, "XLSX_CORROMPIDO", "Assinatura ZIP presente, mas o diretorio central (fim do arquivo) nao foi achado. O arquivo parece truncado ou corrompido.");
  const total = _u16(bytes, eocd + 10);
  let off = _u32(bytes, eocd + 16);
  const dec = new TextDecoder();
  const entradas = new Map();
  for (let n = 0; n < total; n++) {
    if (off + 46 > bytes.length || _u32(bytes, off) !== 0x02014b50) throw falhaXLSX(400, "XLSX_CORROMPIDO", "Diretorio central do ZIP inconsistente. O arquivo parece corrompido.");
    const metodo = _u16(bytes, off + 10);
    const tamComp = _u32(bytes, off + 20);
    const tamNome = _u16(bytes, off + 28), tamExtra = _u16(bytes, off + 30), tamComent = _u16(bytes, off + 32);
    const offLocal = _u32(bytes, off + 42);
    const nome = dec.decode(bytes.subarray(off + 46, off + 46 + tamNome));
    if (offLocal + 30 > bytes.length || _u32(bytes, offLocal) !== 0x04034b50) throw falhaXLSX(400, "XLSX_CORROMPIDO", `Cabecalho local da entrada ${nome} invalido. O arquivo parece corrompido.`);
    const nl = _u16(bytes, offLocal + 26), el = _u16(bytes, offLocal + 28);
    const ini = offLocal + 30 + nl + el;
    entradas.set(nome, { metodo, dados: bytes.subarray(ini, ini + tamComp) });
    off += 46 + tamNome + tamExtra + tamComent;
  }
  return {
    nomes: [...entradas.keys()],
    async texto(nome) {
      const e = entradas.get(nome);
      if (!e) return null;
      return dec.decode(await _inflar(e.dados, e.metodo));
    }
  };
}
// XML minimo: entidades, atributos e elementos sem aninhamento do mesmo nome
// (si, c, row, sheet, xf, numFmt, Relationship nao se aninham no OOXML de planilha).
function xmlDec(s) {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&amp;/g, "&");
}
function xmlAttrs(s) {
  const a = {}; const re = /([\w:.-]+)="([^"]*)"/g; let m;
  while ((m = re.exec(s || "")) !== null) a[m[1]] = xmlDec(m[2]);
  return a;
}
function xmlElementos(xml, nome) {
  const res = [];
  const re = new RegExp(`<${nome}(\\s[^>]*?)?(/?)>`, "g");
  let m;
  while ((m = re.exec(xml)) !== null) {
    const attrs = xmlAttrs(m[1] || "");
    if (m[2] === "/") { res.push({ attrs, inner: "" }); continue; }
    const fecha = `</${nome}>`;
    const fim = xml.indexOf(fecha, re.lastIndex);
    if (fim < 0) break;
    res.push({ attrs, inner: xml.slice(re.lastIndex, fim) });
    re.lastIndex = fim + fecha.length;
  }
  return res;
}
function xmlTextosT(inner) {
  return xmlElementos(inner, "t").map(e => xmlDec(e.inner)).join("");
}
// ---- estilos: classe de cada formato (numero, data, moeda, percentual) ----
const FMT_DATA_IDS = new Set([14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 57]);
const FMT_PCT_IDS = new Set([9, 10]);
const FMT_MOEDA_IDS = new Set([5, 6, 7, 8, 42, 43, 44]);
function classeCodigoFormato(codigo) {
  if (!codigo) return "numero";
  if (codigo.includes("%")) return "percentual";
  const semLiteral = codigo.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
  if (/(^|[^a-zA-Z])(yyyy|yy|dd|mm|hh|ss)([^a-zA-Z]|$)/i.test(semLiteral) || /[ymdhs]/i.test(semLiteral) && /[/\-:]/.test(semLiteral)) return "data";
  if (/[$€£¥]/.test(codigo) || /R\$/i.test(codigo)) return "moeda";
  return "numero";
}
function lerEstilos(xml) {
  if (!xml) return { classes: ["numero"], custom: new Map() };
  const custom = new Map();
  const blocoNF = /<numFmts[\s>][\s\S]*?<\/numFmts>/.exec(xml);
  if (blocoNF) for (const el of xmlElementos(blocoNF[0], "numFmt")) custom.set(Number(el.attrs.numFmtId), el.attrs.formatCode || "");
  const blocoXfs = /<cellXfs[\s>][\s\S]*?<\/cellXfs>/.exec(xml);
  const classes = ["numero"];
  if (blocoXfs) {
    const xfs = xmlElementos(blocoXfs[0], "xf");
    classes.length = 0;
    for (const xf of xfs) {
      const id = Number(xf.attrs.numFmtId || 0);
      if (custom.has(id)) classes.push(classeCodigoFormato(custom.get(id)));
      else if (FMT_DATA_IDS.has(id)) classes.push("data");
      else if (FMT_PCT_IDS.has(id)) classes.push("percentual");
      else if (FMT_MOEDA_IDS.has(id)) classes.push("moeda");
      else classes.push("numero");
    }
    if (!classes.length) classes.push("numero");
  }
  return { classes, custom };
}
function serialParaISO(serial, data1904) {
  const base = data1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  const ms = base + Math.round(serial * 86400000);
  const d = new Date(ms);
  const p2 = (n) => String(n).padStart(2, "0");
  const data = `${d.getUTCFullYear()}-${p2(d.getUTCMonth() + 1)}-${p2(d.getUTCDate())}`;
  if (d.getUTCHours() === 0 && d.getUTCMinutes() === 0 && d.getUTCSeconds() === 0) return data;
  return `${data}T${p2(d.getUTCHours())}:${p2(d.getUTCMinutes())}:${p2(d.getUTCSeconds())}`;
}
function colunaDaRef(ref) {
  const m = /^([A-Z]+)/.exec(ref || "");
  if (!m) return -1;
  let n = 0;
  for (const ch of m[1]) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
// Le uma worksheet e devolve { grade, meta }: grade de textos de exibicao
// (numero cru do XML, data em ISO, percentual como "12,5%"-> fracao via pipeline,
// texto resolvido), pronta para o mesmo pipeline do CSV.
function lerAba(xml, ctx) {
  const meta = { celulas: 0, formulas_com_valor_salvo: 0, formulas_sem_valor_salvo: 0, datas_convertidas: 0, moedas: 0, percentuais: 0 };
  const linhasMap = new Map();
  let maxLinha = -1, maxCol = -1;
  const rows = xmlElementos(xml, "row");
  rows.forEach((rowEl, ri) => {
    const rAttr = Number(rowEl.attrs.r);
    const linhaIdx = Number.isFinite(rAttr) && rAttr >= 1 ? rAttr - 1 : ri;
    for (const cel of xmlElementos(rowEl.inner, "c")) {
      const ref = cel.attrs.r || "";
      let col = colunaDaRef(ref);
      if (col < 0) col = (linhasMap.get(linhaIdx) || []).length;
      const tipo = cel.attrs.t || "n";
      const estiloIdx = cel.attrs.s !== undefined ? Number(cel.attrs.s) : 0;
      const classe = ctx.estilos.classes[estiloIdx] || "numero";
      const temFormula = /<f(\s[^>]*)?(\/>|>)/.test(cel.inner);
      const vEl = xmlElementos(cel.inner, "v")[0];
      const vBruto = vEl ? xmlDec(vEl.inner).trim() : null;
      let texto = null;
      if (tipo === "s") {
        if (vBruto === null || vBruto === "") texto = null;
        else {
          const idx = Number(vBruto);
          if (!Number.isInteger(idx) || idx < 0 || idx >= ctx.strings.length) throw falhaXLSX(400, "XLSX_INVALIDO", `Celula ${ref || "?"} aponta para a string compartilhada ${vBruto}, que nao existe (total ${ctx.strings.length}). Arquivo inconsistente.`);
          texto = ctx.strings[idx];
        }
      } else if (tipo === "inlineStr") {
        const is = xmlElementos(cel.inner, "is")[0];
        texto = is ? xmlTextosT(is.inner) : "";
      } else if (tipo === "b") {
        texto = vBruto === "1" ? "VERDADEIRO" : vBruto === "0" ? "FALSO" : null;
      } else if (tipo === "e") {
        texto = vBruto;
      } else if (tipo === "str") {
        texto = vBruto;
      } else {
        if (vBruto === null || vBruto === "") texto = null;
        else if (classe === "data") {
          const num = Number(vBruto);
          if (Number.isFinite(num)) { texto = serialParaISO(num, ctx.data1904); meta.datas_convertidas++; }
          else texto = vBruto;
        } else if (classe === "percentual") {
          const num = Number(vBruto);
          if (Number.isFinite(num)) { texto = `${r4(num * 100)}%`; meta.percentuais++; }
          else texto = vBruto;
        } else {
          texto = vBruto;
          if (classe === "moeda") meta.moedas++;
        }
      }
      if (temFormula) { if (texto !== null) meta.formulas_com_valor_salvo++; else meta.formulas_sem_valor_salvo++; }
      if (texto === null) continue;
      meta.celulas++;
      if (!linhasMap.has(linhaIdx)) linhasMap.set(linhaIdx, []);
      const arr = linhasMap.get(linhaIdx);
      while (arr.length <= col) arr.push("");
      arr[col] = texto;
      if (linhaIdx > maxLinha) maxLinha = linhaIdx;
      if (col > maxCol) maxCol = col;
    }
  });
  const grade = [];
  for (let i = 0; i <= maxLinha; i++) {
    const arr = linhasMap.get(i) || [];
    while (arr.length <= maxCol) arr.push("");
    grade.push(arr);
  }
  return { grade, meta, vazia: meta.celulas === 0 };
}
function gradeParaCSV(grade) {
  const esc = (c) => (/[",\n\r]/.test(c) ? `"${c.replace(/"/g, '""')}"` : c);
  return grade.map(l => l.map(esc).join(",")).join("\n");
}
async function analisarXLSX(bytes, opcoes = {}) {
  if (bytes.length > MAX_BYTES) return { falha: erro(413, "LIMITE_EXCEDIDO", `Arquivo com ${bytes.length} bytes; o limite por chamada e ${MAX_BYTES} bytes (256 KB).`) };
  let zip;
  try { zip = await abrirZip(bytes); }
  catch (e) { if (e.codigo) return { falha: erro(e.statusHttp, e.codigo, e.message) }; throw e; }
  const wbXml = await zip.texto("xl/workbook.xml");
  if (!wbXml) return { falha: erro(415, "ZIP_SEM_PLANILHA_XLSX", "O ZIP nao tem xl/workbook.xml: nao e um XLSX (ODS e outro formato e nao e suportado; exporte como XLSX ou CSV).") };
  const data1904 = /<workbookPr[^>]*date1904="1"/.test(wbXml);
  const relsXml = await zip.texto("xl/_rels/workbook.xml.rels");
  const alvoPorId = new Map();
  if (relsXml) for (const rel of xmlElementos(relsXml, "Relationship")) {
    if (rel.attrs.Id && rel.attrs.Target) alvoPorId.set(rel.attrs.Id, rel.attrs.Target);
  }
  const folhas = xmlElementos(wbXml, "sheet").map(sh => {
    const alvo = alvoPorId.get(sh.attrs["r:id"]) || "";
    let caminho = "";
    if (alvo.startsWith("/")) caminho = alvo.slice(1);
    else if (alvo) caminho = "xl/" + alvo.replace(/^\.\//, "");
    return { nome: sh.attrs.name || "aba", caminho };
  }).filter(f => f.caminho);
  if (!folhas.length) return { falha: erro(400, "XLSX_SEM_PLANILHA", "O workbook nao declara nenhuma aba legivel (sheet com relationship).") };
  let strings = [];
  const ssXml = await zip.texto("xl/sharedStrings.xml");
  if (ssXml) strings = xmlElementos(ssXml, "si").map(si => xmlTextosT(si.inner));
  const estilos = lerEstilos(await zip.texto("xl/styles.xml"));
  const ctx = { strings, estilos, data1904 };

  const abas = [];
  let totalLinhasDados = 0;
  for (let i = 0; i < folhas.length; i++) {
    const f = folhas[i];
    const xml = await zip.texto(f.caminho);
    if (xml === null) return { falha: erro(400, "XLSX_INVALIDO", `A aba "${f.nome}" aponta para ${f.caminho}, que nao esta no arquivo. Arquivo inconsistente.`) };
    let lida;
    try { lida = lerAba(xml, ctx); }
    catch (e) { if (e.codigo) return { falha: erro(e.statusHttp, e.codigo, e.message) }; throw e; }
    if (lida.vazia) { abas.push({ nome: f.nome, indice: i, vazia: true, aviso: "Aba sem nenhuma celula com valor; nada para analisar nela." }); continue; }
    const nColsAba = lida.grade[0] ? lida.grade[0].length : 0;
    if (nColsAba > MAX_COLUNAS) return { falha: erro(413, "LIMITE_EXCEDIDO", `A aba "${f.nome}" tem ${nColsAba} colunas; o limite e ${MAX_COLUNAS} por aba.`) };
    const csvGrade = gradeParaCSV(lida.grade);
    if (new TextEncoder().encode(csvGrade).length > MAX_BYTES) return { falha: erro(413, "LIMITE_EXCEDIDO", `A aba "${f.nome}" expandida passa de ${MAX_BYTES} bytes de grade; divida a planilha.`) };
    const r = analisarCSV(csvGrade, { ...opcoes, delimitador: "," });
    if (r.falha) return { falha: r.falha };
    totalLinhasDados += r.corpo.estrutura.total_linhas;
    if (totalLinhasDados > MAX_LINHAS) return { falha: erro(413, "LIMITE_EXCEDIDO", `A soma das linhas de dados das abas passa de ${MAX_LINHAS}; o limite e por chamada, somando todas as abas.`) };
    const avisos = [];
    if (lida.meta.formulas_com_valor_salvo > 0) avisos.push(`${lida.meta.formulas_com_valor_salvo} celula(s) com formula: foi usado o valor salvo pela planilha ao gravar o arquivo; a API nao recalcula formula.`);
    if (lida.meta.formulas_sem_valor_salvo > 0) avisos.push(`${lida.meta.formulas_sem_valor_salvo} celula(s) com formula SEM valor salvo no arquivo: entraram como vazias, porque nao ha valor para ler e a API nao inventa.`);
    if (lida.meta.datas_convertidas > 0) avisos.push(`${lida.meta.datas_convertidas} celula(s) de data convertidas do serial do Excel para ISO (epoca ${data1904 ? "1904" : "1900"}).`);
    const analise = { ...r.corpo };
    delete analise.ok; delete analise.formato; delete analise.delimitador; delete analise.calculo; delete analise.aviso;
    abas.push({ nome: f.nome, indice: i, analise, celulas_lidas: lida.meta.celulas, avisos });
  }
  const comDados = abas.filter(a => !a.vazia);
  if (!comDados.length) return { falha: erro(400, "XLSX_SEM_DADOS", "Nenhuma aba tem celula com valor. Nada para analisar.") };
  const primeira = comDados[0].analise;
  return {
    corpo: {
      ok: true,
      formato: "xlsx",
      cabecalho: opcoes.cabecalho !== false,
      abas_total: abas.length,
      abas,
      estrutura: primeira.estrutura,
      linhas: primeira.linhas,
      graficos: primeira.graficos,
      ...(primeira.serie_xy ? { serie_xy: primeira.serie_xy } : {}),
      resumo: primeira.resumo,
      erros: primeira.erros,
      calculo: {
        metodo: "leitor XLSX proprio (OOXML): ZIP pelo diretorio central, deflate via DecompressionStream, abas na ordem do workbook.xml resolvida pelos relationships, textos de sharedStrings.xml ou inline, celula posicionada pela referencia (celula ausente nao desloca coluna), data pelo estilo (serial convertido para ISO, epoca 1899-12-30; no sistema 1904, epoca 1904-01-01), percentual e moeda pelo estilo; formula vale o valor salvo no arquivo, nunca recalculado. A grade de cada aba passa pelo mesmo pipeline do CSV (tipagem por coluna, estatistica, series). Os campos estrutura/linhas/graficos/resumo do topo sao os da primeira aba com dados; as demais abas estao completas em abas[].",
        fatores: { bytes_recebidos: bytes.length, abas: abas.length, sistema_datas: data1904 ? "1904" : "1900", linhas_dados_total: totalLinhasDados }
      },
      aviso: "A API processa e devolve: nada do XLSX fica guardado. Limites por chamada somando as abas: arquivo de 256 KB e 5000 linhas de dados; 100 colunas por aba. Linha inteiramente vazia e ignorada, como no CSV."
    }
  };
}

// ---- paginas e spec ----
const ROTAS = [
  { metodo: "POST", caminho: "/api/planilhas/analisar", descricao: "Recebe CSV (corpo text/csv ou JSON {csv}) ou XLSX (corpo binario ou JSON {xlsx_base64}) e devolve estrutura, linhas tipadas, estatistica por coluna, series para grafico e resumo para relatorio; no XLSX, cada aba vem analisada em abas[] e o topo traz a primeira aba com dados. Tambem aceita GET com ?csv= para textos pequenos." },
  { metodo: "GET", caminho: "/api/planilhas/exemplo", descricao: "CSV de exemplo pequeno com a analise dele, para testar sem arquivo." },
  { metodo: "GET", caminho: "/health", descricao: "Saude do servico." },
  { metodo: "GET", caminho: "/openapi.json", descricao: "Especificacao OpenAPI." },
  { metodo: "GET", caminho: "/fontes", descricao: "Como a leitura CSV e XLSX e feita, limites e limitacoes declaradas." }
];
function spec() {
  const resp = {
    "200": { description: "Analise da planilha com a conta aberta no campo calculo." },
    "400": { description: "CSV vazio, coluna x/y inexistente ou y nao numerica." },
    "405": { description: "Metodo de escrita ou exclusao recusado (PUT, PATCH, DELETE)." },
    "413": { description: "CSV acima do limite declarado (256 KB, 5000 linhas ou 100 colunas)." },
    "415": { description: "Formato nao suportado: ODS, XLS binario antigo e ZIP sem workbook de planilha." },
    "429": { description: "Cota por IP excedida (300 pontos/min, analisar custa 5; contagem aproximada por isolate).", headers: { "Retry-After": { schema: { type: "integer" } } } }
  };
  return {
    openapi: "3.0.3",
    info: {
      title: "Planilhas Pro API",
      version: VERSAO,
      description: "Ingestao de planilha CSV: recebe o texto CSV e devolve a estrutura (colunas e tipos detectados), as linhas tipadas, estatistica por coluna numerica (contagem, soma, media, minimo, maximo, mediana), series prontas para a graficos-pro e um resumo pronto para a relatorios-pro. E a perna de entrada da cadeia planilha -> grafico/relatorio/PDF: a graficos-pro, a relatorios-pro e a pdf-pro consomem dado pronto e nenhuma delas le CSV. Parser proprio, sem dependencia e sem fonte externa em tempo de uso; nada e guardado (sem KV, sem banco). Limites por chamada: 256 KB, 5000 linhas, 100 colunas. XLSX e lido por leitor proprio de OOXML (ZIP + XML, sem dependencia): abas na ordem do workbook, data/moeda/percentual pelo estilo, formula pelo valor salvo. Leitura publica sem chave; PUT/PATCH/DELETE recusados com 405. Cota: 300 pontos por minuto por IP (analisar custa 5 pontos), contagem aproximada por isolate."
    },
    servers: [{ url: "/" }],
    paths: {
      "/health": { get: { summary: "Saude do servico", responses: resp } },
      "/api/planilhas": { get: { summary: "Indice das rotas de planilha", responses: resp } },
      "/api/planilhas/exemplo": { get: { summary: "CSV de exemplo com a analise", responses: resp } },
      "/api/planilhas/analisar": {
        post: {
          summary: "Analisa um CSV enviado no corpo",
          requestBody: { required: true, content: {
            "text/csv": { schema: { type: "string" } },
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": { schema: { type: "string", format: "binary" } },
            "application/octet-stream": { schema: { type: "string", format: "binary", description: "XLSX binario (assinatura ZIP detectada no corpo)." } },
            "application/json": { schema: { type: "object", properties: { csv: { type: "string" }, xlsx_base64: { type: "string", description: "XLSX codificado em base64 (alternativa ao corpo binario)." }, delimitador: { type: "string" }, cabecalho: { type: "boolean" }, x: { type: "string" }, y: { type: "string" } } } }
          } },
          responses: resp
        },
        get: {
          summary: "Analisa um CSV pequeno passado em ?csv=",
          parameters: [
            { name: "csv", in: "query", required: true, description: "Texto CSV codificado na URL (so para textos pequenos).", schema: { type: "string" } },
            { name: "delimitador", in: "query", required: false, description: ", ; tab | ou vazio para detectar.", schema: { type: "string" } },
            { name: "cabecalho", in: "query", required: false, description: "false quando a primeira linha ja e dado.", schema: { type: "string" } },
            { name: "x", in: "query", required: false, description: "Coluna do eixo x da serie_xy.", schema: { type: "string" } },
            { name: "y", in: "query", required: false, description: "Coluna numerica do eixo y da serie_xy.", schema: { type: "string" } }
          ],
          responses: resp
        }
      }
    }
  };
}
function pagina(titulo, corpo) {
  return `<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>${titulo}</title>
<style>body{font-family:system-ui,sans-serif;margin:0;background:#0e1512;color:#e8ece9}main{max-width:860px;margin:0 auto;padding:24px 16px 48px}a{color:#7fd08c}code{background:#1a2420;padding:2px 6px;border-radius:4px}li{margin:6px 0}.back{display:inline-block;margin-bottom:16px}pre{background:#1a2420;padding:12px;border-radius:6px;overflow:auto}</style></head>
<body><main><a class="back nav-link" href="https://ponteshub.com.br/#catalogo">← Voltar ao catálogo</a>${corpo}</main></body></html>`;
}
function paginaRaiz() {
  const itens = ROTAS.map(r => `<li><code>${r.metodo} ${r.caminho}</code> — ${r.descricao}</li>`).join("");
  return pagina("planilhas-pro", `
<h1>planilhas-pro</h1>
<p>Le planilha CSV e XLSX e devolve dado estruturado: colunas e tipos, linhas tipadas, estatistica por coluna, series prontas para grafico e resumo pronto para relatorio. No XLSX, todas as abas sao analisadas. E a entrada da cadeia planilha → grafico → relatorio → PDF. Sem chave; nada fica guardado.</p>
<h2>O que faz</h2><ul>${itens}</ul>
<h2>O que nao faz</h2>
<ul><li>Nao le ODS nem XLS binario antigo: esses formatos voltam 415 declarado. XLSX (o .xlsx atual) e lido.</li>
<li>Nao recalcula formula: celula com formula vale o valor que a planilha salvou no arquivo, e a resposta avisa quantas celulas sao assim; formula sem valor salvo entra como vazia, avisada tambem.</li>
<li>Nao executa macro (arquivo .xlsm e lido pelos valores, a macro nao roda), nao le grafico, imagem nem comentario da planilha, e celula mesclada vale pela celula do canto superior esquerdo.</li>
<li>Nao guarda a planilha nem o resultado: processa e devolve, sem banco, sem KV, sem historico.</li>
<li>Nao avalia formula de celula: CSV exportado ja traz o valor calculado por quem exportou.</li>
<li>Nao monta o grafico nem o relatorio: quem monta e a graficos-pro e a relatorios-pro, com a saida daqui.</li></ul>
<h2>Como usar</h2>
<p>Envie o CSV no corpo: <code>POST /api/planilhas/analisar</code> com <code>Content-Type: text/csv</code>, ou em JSON <code>{"csv": "..."}</code>. Para texto pequeno, <code>GET /api/planilhas/analisar?csv=...</code>. Delimitador e detectado (virgula, ponto e virgula, tab ou |); numero brasileiro (1.234,56) e reconhecido. Para XLSX, envie o arquivo binario no corpo do POST (Content-Type da planilha ou octet-stream) ou em JSON <code>{"xlsx_base64": "..."}</code>; as opcoes cabecalho, x e y vao na query. Veja um caso pronto em <a href="/api/planilhas/exemplo">/api/planilhas/exemplo</a>.</p>
<pre>produto,quantidade,preco
caneta,10,2.50
lapis,5,1.20
caderno,3,15.00</pre>
<h2>Como não usar</h2>
<ul><li>Nao envie planilha acima do limite: 256 KB de arquivo, 5000 linhas de dados somando as abas ou 100 colunas por aba volta 413. Divida em partes.</li>
<li>Nao trate a estatistica como auditoria: ela resume as celulas numericas lidas; celula vazia nao entra na conta.</li>
<li>PUT, PATCH e DELETE sao recusados com 405; a cota e 300 pontos/min por IP e analisar custa 5 pontos.</li></ul>
<p><a href="/fontes">Fontes e limites</a> · <a href="/health">Health</a> · <a href="/openapi.json">OpenAPI</a></p>`);
}
function paginaFontes() {
  return pagina("planilhas-pro — fontes", `
<h1>Fontes e limites</h1>
<h2>Leitura (algoritmo proprio)</h2>
<ul><li>Parser CSV escrito para esta API, no formato RFC 4180: campo entre aspas pode ter delimitador e quebra de linha; aspas dobradas viram uma aspa.</li>
<li>Delimitador detectado entre virgula, ponto e virgula, tab e |, pela contagem de campos da primeira linha e pela consistencia das linhas seguintes. Da para forcar com o parametro delimitador.</li>
<li>Tipo da coluna sai das celulas nao vazias: todas numero = numero; todas data (aaaa-mm-dd ou dd/mm/aaaa) = data; 80% ou mais numeros = numero; mistura = misto; resto = texto.</li>
<li>Numero aceita 1.234,56, 1234,56, 1234.56, prefixo R$ e sufixo % (que vira fracao). Estatistica: contagem, soma, media, minimo, maximo e mediana sobre as celulas numericas.</li>
<li>Desenho inspirado no comportamento publico de parsers conhecidos (deteccao de delimitador, linha de cabecalho, tipagem dinamica, erros por linha): ideia reaproveitada, codigo proprio, nenhuma dependencia.</li></ul>
<h2>Limites por chamada</h2>
<ul><li>CSV: 256 KB de texto, 5000 linhas de dados, 100 colunas. XLSX: 256 KB de arquivo, 5000 linhas de dados somando as abas, 100 colunas por aba. Acima disso, 413 com o limite declarado.</li>
<li>Series de grafico devolvem ate ${MAX_PONTOS_SERIE} pontos; acima disso a resposta marca truncado: true.</li>
<li>Cota: 300 pontos por minuto por IP (contagem aproximada por isolate); analisar custa 5 pontos, o resto custa 1.</li></ul>
<h2>XLSX (leitor proprio, sem dependencia)</h2>
<ul><li>XLSX e um ZIP de XML (formato aberto OOXML, ECMA-376). A leitura abre o ZIP pelo diretorio central, descompacta cada entrada com DecompressionStream (deflate) ou le direto (stored) e monta a grade: xl/workbook.xml da os nomes e a ordem das abas, resolvidos pelos relationships (o nome do arquivo da aba nao segue a ordem das abas, e a leitura respeita a ordem do workbook); xl/sharedStrings.xml resolve os textos compartilhados; texto inline (inlineStr) tambem e lido; xl/styles.xml diz o formato de cada celula.</li>
<li>Celula e posicionada pela referencia dela (C3 = coluna 3, linha 3): celula ausente no XML nao desloca as seguintes. Linha inteiramente vazia e ignorada, como no CSV.</li>
<li>Numero entra pelo valor gravado. Data e numero com estilo de data: o serial do Excel e convertido para ISO pela epoca 1899-12-30 (sistema 1900) ou 1904-01-01 (sistema 1904, lido do workbook). No sistema 1900, o serial 60 cai em 28/02/1900: o 29/02/1900 que o Excel mostra nao existe no calendario, e a conversao nao inventa esse dia. Percentual e moeda sao reconhecidos pelo estilo (codigos padrao e os customizados comuns); formato exotico nao reconhecido entra como numero puro, sem o rotulo.</li>
<li>Formula: vale o valor salvo pela planilha ao gravar o arquivo, e a resposta conta quantas celulas sao formula com valor salvo. Formula sem valor salvo entra como vazia e tambem e contada. A API nunca recalcula nem inventa valor de formula.</li>
<li>Todas as abas sao analisadas e vem em abas[]; os campos do topo (estrutura, linhas, graficos, resumo) sao os da primeira aba com dados. Aba sem nenhuma celula com valor vem marcada vazia, sem analise.</li>
<li>Limites do XLSX: arquivo de ate 256 KB; linhas de dados somadas de todas as abas ate 5000; ate 100 colunas por aba. Acima, 413 nomeando o limite.</li>
<li>Erros honestos: ZIP truncado ou corrompido volta 400 XLSX_CORROMPIDO; ZIP sem xl/workbook.xml (ex.: ODS) volta 415; referencia quebrada dentro do arquivo volta 400 XLSX_INVALIDO. Nada de leitura parcial em silencio.</li>
<li>Fora da leitura: macros nao executam (o .xlsm e lido pelos valores), graficos, imagens e comentarios nao sao lidos, celula mesclada vale pela celula do canto, e XLS binario antigo (o .xls pre-2007) volta 415.</li>
<li>Nenhuma dependencia nova: o leitor e codigo desta API, testado contra fixtures que imitam a gravacao de Excel, LibreOffice e Google Sheets (texto compartilhado, texto inline, estilos, abas fora de ordem de arquivo, celula vazia no meio da linha, formula com e sem valor salvo, arquivo corrompido).</li></ul>
<h2>O que nao e fonte desta API</h2>
<ul><li>Nenhum dado externo e consultado em tempo de uso. A planilha analisada e a que quem chama enviou.</li></ul>`);
}

// ---- roteador ----
async function tratar(req) {
  const url = new URL(req.url);
  const caminho = url.pathname.replace(/\/+$/, "") || "/";
  const metodo = req.method.toUpperCase();

  if (metodo === "OPTIONS") {
    return new Response(null, {
      status: 204,
      headers: {
        "Access-Control-Allow-Origin": "*",
        "Access-Control-Allow-Methods": "GET, HEAD, POST, OPTIONS",
        "Access-Control-Allow-Headers": "Content-Type, Authorization, x-api-key, If-None-Match",
        "X-RateLimit-Limit": String(LIM_PONTOS_MIN),
        "X-RateLimit-Policy": `${LIM_PONTOS_MIN};w=60`,
        "X-RateLimit-Scope": "per-isolate-ip"
      }
    });
  }
  const ehAnalisar = caminho === "/api/planilhas/analisar";
  if (metodo === "PUT" || metodo === "PATCH" || metodo === "DELETE" ||
      (metodo === "POST" && !ehAnalisar) ||
      (metodo !== "GET" && metodo !== "HEAD" && metodo !== "POST")) {
    return json({ ok: false, erro: "METODO_NAO_PERMITIDO", mensagem: "API de leitura e processamento: escrita e exclusao sao recusadas. O unico POST e /api/planilhas/analisar, que processa e devolve sem guardar nada." }, 405, { Allow: "GET, HEAD, POST, OPTIONS" });
  }

  const ip = req.headers.get("cf-connecting-ip") || "local";
  const custo = (ehAnalisar && (metodo === "POST" || url.searchParams.has("csv"))) ? CUSTO_ANALISAR : 1;
  const lim = limitar(ip, custo);
  const headersLim = {
    "X-RateLimit-Limit": String(LIM_PONTOS_MIN),
    "X-RateLimit-Policy": `${LIM_PONTOS_MIN};w=60`,
    "X-RateLimit-Scope": "per-isolate-ip",
    "X-RateLimit-Remaining": String(lim.restante),
    "X-RateLimit-Remaining-Estimated": "true"
  };
  if (lim.excedeu) {
    return json({ ok: false, erro: "RATE_LIMIT_EXCEEDED", mensagem: "Cota por IP excedida (300 pontos/min; analisar custa 5). Contagem aproximada por isolate." }, 429, { ...headersLim, "Retry-After": String(lim.retry) });
  }

  let resp;
  if (caminho === "/health") {
    resp = json({ ok: true, servico: SERVICO, status: "operacional", version: VERSAO, semChave: true, limiteSemChave: "300 pontos/min por IP (aproximado, por isolate); analisar custa 5 pontos", limites: { max_bytes: MAX_BYTES, max_linhas: MAX_LINHAS, max_colunas: MAX_COLUNAS }, formatos: ["csv", "xlsx"], descricao: "Ingestao de planilha CSV e XLSX: estrutura, linhas tipadas, estatistica por coluna, series para grafico e resumo para relatorio. Leitor XLSX proprio (OOXML), sem dependencia. Sem banco, sem KV e sem fonte externa; nada fica guardado." }, 200, headersLim);
  } else if (caminho === "/openapi.json") {
    const corpo = JSON.stringify(spec(), null, 2);
    const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(corpo));
    const hex = [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, "0")).join("");
    const etag = `W/"planilhas-openapi-${hex.slice(0, 16)}"`;
    if (req.headers.get("if-none-match") === etag) {
      resp = new Response(null, { status: 304, headers: { ETag: etag, "Access-Control-Allow-Origin": "*" } });
    } else {
      resp = new Response(corpo, { status: 200, headers: { "Content-Type": "application/json; charset=utf-8", "Content-Length": String(new TextEncoder().encode(corpo).length), ETag: etag, "Access-Control-Allow-Origin": "*", "Access-Control-Allow-Headers": "Content-Type, If-None-Match", ...headersLim } });
    }
  } else if (caminho === "/fontes") {
    const html = paginaFontes();
    resp = new Response(html, { status: 200, headers: { "Content-Type": "text/html; charset=utf-8", "Content-Length": String(new TextEncoder().encode(html).length), "Access-Control-Allow-Origin": "*", ...headersLim } });
  } else if (caminho === "/") {
    if ((req.headers.get("accept") || "").includes("text/html")) {
      const html = paginaRaiz();
      resp = new Response(html, { status: 200, headers: { "Content-Type": "text/html; charset=utf-8", "Content-Length": String(new TextEncoder().encode(html).length), "Access-Control-Allow-Origin": "*", ...headersLim } });
    } else {
      resp = json({ ok: true, servico: SERVICO, version: VERSAO, rotas: ROTAS, fontes: "/fontes", spec: "/openapi.json" }, 200, headersLim);
    }
  } else if (caminho === "/api/planilhas") {
    resp = json({ ok: true, rotas: ROTAS }, 200, headersLim);
  } else if (caminho === "/api/planilhas/exemplo") {
    const r = analisarCSV(CSV_EXEMPLO, {});
    resp = r.falha ? r.falha : json({ ok: true, csv_exemplo: CSV_EXEMPLO, analise: r.corpo }, 200, headersLim);
  } else if (ehAnalisar) {
    let texto = null, opcoes = {};
    if (metodo === "POST") {
      const bruto = await req.arrayBuffer();
      const bytes = new Uint8Array(bruto);
      const ct = (req.headers.get("content-type") || "").toLowerCase();
      const ehZip = bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4B;
      const ehOle = bytes.length >= 4 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
      if (bytes.length > MAX_BYTES) {
        resp = erro(413, "LIMITE_EXCEDIDO", `Corpo com ${bytes.length} bytes; o limite por chamada e ${MAX_BYTES} bytes (256 KB).`);
      } else if (ehOle) {
        resp = erro(415, "FORMATO_NAO_SUPORTADO", "O corpo comeca com a assinatura do XLS binario antigo (pre-2007), que nao e OOXML. Salve a planilha como .xlsx ou exporte como CSV e envie de novo.");
      } else if (ct.includes("application/json") && !ehZip) {
        const txt = new TextDecoder().decode(bruto);
        let j = null;
        try { j = JSON.parse(txt); } catch { j = null; }
        if (j && typeof j.xlsx_base64 === "string") {
          let b2 = null;
          try {
            const bin = atob(j.xlsx_base64.replace(/\s/g, ""));
            b2 = new Uint8Array(bin.length);
            for (let i = 0; i < bin.length; i++) b2[i] = bin.charCodeAt(i);
          } catch { b2 = null; }
          if (b2 === null) {
            resp = erro(400, "BASE64_INVALIDO", "O campo xlsx_base64 nao e base64 valido.");
          } else {
            const r = await analisarXLSX(b2, { cabecalho: j.cabecalho, x: j.x, y: j.y });
            resp = r.falha ? r.falha : json(r.corpo, 200, headersLim);
          }
        } else if (!j || typeof j.csv !== "string") {
          resp = erro(400, "CORPO_INVALIDO", "JSON precisa trazer o campo csv (string) ou o campo xlsx_base64. Ou envie o CSV cru com Content-Type: text/csv, ou o XLSX binario no corpo.");
        } else {
          texto = j.csv;
          opcoes = { delimitador: j.delimitador, cabecalho: j.cabecalho, x: j.x, y: j.y };
        }
      } else if (ehZip) {
        const r = await analisarXLSX(bytes, {
          cabecalho: url.searchParams.get("cabecalho") === "false" ? false : undefined,
          x: url.searchParams.get("x") || undefined,
          y: url.searchParams.get("y") || undefined
        });
        resp = r.falha ? r.falha : json(r.corpo, 200, headersLim);
      } else {
        texto = new TextDecoder().decode(bruto);
      }
    } else {
      texto = url.searchParams.get("csv");
      if (texto === null) {
        resp = erro(400, "CSV_AUSENTE", "Passe o CSV em ?csv= (textos pequenos) ou faca POST com o corpo.");
      } else {
        const d = url.searchParams.get("delimitador");
        opcoes = {
          delimitador: d === "tab" ? "\t" : (d || undefined),
          cabecalho: url.searchParams.get("cabecalho") === "false" ? false : undefined,
          x: url.searchParams.get("x") || undefined,
          y: url.searchParams.get("y") || undefined
        };
      }
    }
    if (texto !== null) {
      const r = analisarCSV(texto, opcoes);
      resp = r.falha ? r.falha : json(r.corpo, 200, headersLim);
    }
  } else {
    resp = json({ ok: false, erro: "ROTA_NAO_ENCONTRADA", caminho }, 404, headersLim);
  }
  if (resp && resp.headers.get("X-RateLimit-Limit") === null && resp.status !== 304) {
    for (const [k, v] of Object.entries(headersLim)) if (!resp.headers.has(k)) resp.headers.set(k, v);
  }

  if (metodo === "HEAD") {
    const corpo = await resp.text();
    const h = new Headers(resp.headers);
    h.set("Content-Length", String(new TextEncoder().encode(corpo).length));
    return new Response(null, { status: resp.status, headers: h });
  }
  return resp;
}

// --- lote Content-Language (2026-12-28): Content-Language pt-BR ---
// Wrapper mais externo: carimba Content-Language: pt-BR em toda resposta
// que ainda nao traz o header. Corpo, status e demais headers intactos;
// 204/304 sem corpo; em erro, devolve a resposta original.
async function __planilhasCLFetch(request, env, ctx) {
  const res = await tratar(request, env, ctx);
  try {
    if (res.headers.get("Content-Language")) return res;
    const headers = new Headers(res.headers);
    headers.set("Content-Language", "pt-BR");
    if (res.status === 204 || res.status === 304) {
      return new Response(null, { status: res.status, statusText: res.statusText, headers });
    }
    return new Response(res.body, { status: res.status, statusText: res.statusText, headers });
  } catch (e) { /* qualquer erro aqui devolve a resposta original */ }
  return res;
}
export default { fetch: __planilhasCLFetch };
