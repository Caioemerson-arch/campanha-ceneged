'use strict';

"use strict";
/* =====================================================================
   UTILIDADES
   ===================================================================== */
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const S = v => v === null || v === undefined ? '' : String(v);           // valor como texto, sem alterar
const NORM = v => S(v).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().trim(); // só para comparar
const brl = v => (Number(v) || 0).toLocaleString('pt-BR', {style:'currency', currency:'BRL'});
const n0 = v => (Number(v) || 0).toLocaleString('pt-BR');
const pct = v => v === '' || v === null || isNaN(v) ? '' : (v * 100).toLocaleString('pt-BR', {minimumFractionDigits:1, maximumFractionDigits:4}) + '%';
const hoje = () => new Date().toLocaleString('pt-BR');
const isNum = v => v !== '' && v !== null && v !== undefined && !isNaN(Number(String(v).replace(',', '.')));
const toNum = v => Number(String(v).replace(',', '.'));
const uid = () => Math.random().toString(36).slice(2, 10);
function toast(t, ruim) { const el = $('#toast'); el.textContent = t; el.className = 'on' + (ruim ? ' bad' : ''); clearTimeout(toast._t); toast._t = setTimeout(() => el.className = '', ruim ? 4500 : 1500); }
const loading = (on, txt) => { const l = $('#load'); l.classList.toggle('on', on); l.textContent = txt || 'Processando…'; };
const fx = (t, html) => `<button class="btn-fx" type="button" aria-label="Ver fórmula">fx<span class="fx-tooltip"><strong>${t}</strong>${html}</span></button>`;

/* =====================================================================
   LEITURA E ESCRITA DE .XLSX (sem bibliotecas externas)
   ===================================================================== */
const XLSX = (() => {
  async function inflate(u8) {
    const s = new Blob([u8]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }
  async function unzip(buf) {
    const dv = new DataView(buf), u8 = new Uint8Array(buf), td = new TextDecoder();
    let e = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65558); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
    if (e < 0) throw new Error('O arquivo não é um Excel (.xlsx) válido.');
    const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const files = {};
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('Arquivo .xlsx corrompido.');
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true),
            xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
      files[td.decode(u8.subarray(p + 46, p + 46 + nl))] = {method, csize, off};
      p += 46 + nl + xl + cl;
    }
    return async name => {
      const f = files[name]; if (!f) return null;
      const nl = dv.getUint16(f.off + 26, true), xl = dv.getUint16(f.off + 28, true), ini = f.off + 30 + nl + xl;
      const data = u8.subarray(ini, ini + f.csize);
      return td.decode(f.method === 0 ? data : await inflate(data));
    };
  }
  const xml = t => new DOMParser().parseFromString(t, 'application/xml');
  const colIdx = ref => { let c = 0; for (const ch of ref.replace(/\d+/g, '')) c = c * 26 + ch.charCodeAt(0) - 64; return c - 1; };
  async function read(buf, onProg) {
    const get = await unzip(buf);
    const wb = xml(await get('xl/workbook.xml') || '');
    const rels = xml(await get('xl/_rels/workbook.xml.rels') || '<r/>');
    const relMap = {}; for (const r of rels.getElementsByTagName('Relationship')) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    const sh = wb.getElementsByTagName('sheet')[0]; if (!sh) throw new Error('Planilha sem abas.');
    let tgt = relMap[sh.getAttribute('r:id')] || 'worksheets/sheet1.xml';
    tgt = tgt.startsWith('/') ? tgt.slice(1) : 'xl/' + tgt.replace(/^\.\//, '');
    const sst = []; const ss = await get('xl/sharedStrings.xml');
    if (ss) for (const si of xml(ss).getElementsByTagName('si'))
      sst.push([...si.getElementsByTagName('t')].filter(t => t.parentNode.nodeName !== 'rPh').map(t => t.textContent).join(''));
    const dateXf = new Set(); const st = await get('xl/styles.xml');
    if (st) {
      const d = xml(st), custom = {};
      for (const f of d.getElementsByTagName('numFmt')) custom[f.getAttribute('numFmtId')] = f.getAttribute('formatCode');
      const xfs = d.getElementsByTagName('cellXfs')[0];
      if (xfs) [...xfs.getElementsByTagName('xf')].forEach((x, i) => {
        const id = +x.getAttribute('numFmtId'); const code = custom[id] || '';
        if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47) || /[dmy]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]/g, ''))) dateXf.add(String(i));
      });
    }
    // leitura rápida da aba (varredura de texto, em partes, sem travar a tela)
    if (onProg) onProg('Descompactando…', 0);
    const txt = await get(tgt); const rows = [];
    const ent = x => x.indexOf('&') < 0 ? x : x.replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-f]+);/gi, (m, e) => ({lt: '<', gt: '>', amp: '&', quot: '"', apos: "'"}[e.toLowerCase()] ?? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1))));
    const re = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    const reT = / t="([^"]+)"/, reS = / s="(\d+)"/, reV = /<v>([^<]*)<\/v>/, reIS = /<t[^>]*>([^<]*)<\/t>/g;
    let m, k = 0;
    while ((m = re.exec(txt))) {
      const ri = +m[2] - 1, ci = colIdx(m[1]), at = m[3], inner = m[4] || '';
      const t = (reT.exec(at) || [])[1], vm = reV.exec(inner), v = vm ? vm[1] : undefined; let val = null;
      if (t === 's') val = sst[+v] ?? '';
      else if (t === 'inlineStr') { let x, out = ''; reIS.lastIndex = 0; while ((x = reIS.exec(inner))) out += x[1]; val = ent(out); }
      else if (t === 'str') val = v === undefined ? '' : ent(v);
      else if (t === 'b') val = v === '1';
      else if (t === 'e') val = v ?? '#ERRO';
      else if (v !== undefined) {
        val = Number(v);
        const sm = reS.exec(at); if (sm && dateXf.has(sm[1])) val = new Date(Math.round((val - 25569) * 864e5)).toISOString().slice(0, 10);
      }
      (rows[ri] || (rows[ri] = []))[ci] = val;
      if (onProg && ++k % 200000 === 0) { onProg('Lendo planilha…', re.lastIndex / txt.length); await new Promise(r => setTimeout(r, 0)); }
    }
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    return rows;
  }
  // ---------- escrita (zip sem compressão) ----------
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = u8 => { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  function zip(files) {
    const te = new TextEncoder(), parts = [], cen = []; let off = 0;
    for (const f of files) {
      const name = te.encode(f.name), data = te.encode(f.data), crc = crc32(data);
      const h = new DataView(new ArrayBuffer(30));
      [[0, 0x04034b50, 4], [4, 20, 2], [6, 0x0800, 2], [8, 0, 2], [10, 0, 2], [12, 0, 2], [14, crc, 4], [18, data.length, 4], [22, data.length, 4], [26, name.length, 2], [28, 0, 2]]
        .forEach(([o, v, s]) => s === 4 ? h.setUint32(o, v, true) : h.setUint16(o, v, true));
      parts.push(new Uint8Array(h.buffer), name, data);
      const c = new DataView(new ArrayBuffer(46));
      [[0, 0x02014b50, 4], [4, 20, 2], [6, 20, 2], [8, 0x0800, 2], [10, 0, 2], [12, 0, 2], [14, 0, 2], [16, crc, 4], [20, data.length, 4], [24, data.length, 4], [28, name.length, 2], [30, 0, 2], [32, 0, 2], [34, 0, 2], [36, 0, 2], [38, 0, 4], [42, off, 4]]
        .forEach(([o, v, s]) => s === 4 ? c.setUint32(o, v, true) : c.setUint16(o, v, true));
      cen.push(new Uint8Array(c.buffer), name);
      off += 30 + name.length + data.length;
    }
    const csz = cen.reduce((s, a) => s + a.length, 0), e = new DataView(new ArrayBuffer(22));
    [[0, 0x06054b50, 4], [4, 0, 2], [6, 0, 2], [8, files.length, 2], [10, files.length, 2], [12, csz, 4], [16, off, 4], [20, 0, 2]]
      .forEach(([o, v, s]) => s === 4 ? e.setUint32(o, v, true) : e.setUint16(o, v, true));
    return new Blob([...parts, ...cen, new Uint8Array(e.buffer)], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  }
  const xe = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  const colName = i => { let s = ''; i++; while (i) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  function write(sheets, nome) {
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const files = [];
    sheets.forEach((sh, si) => {
      const bold = new Set(sh.bold || []);
      const body = sh.rows.map((r, ri) => {
        const cells = (r || []).map((v, ci) => {
          if (v === null || v === undefined || v === '') return '';
          const st = sh.style ? sh.style(ri, ci) : bold.has(ri) ? 1 : 0, ref = colName(ci) + (ri + 1), s = st ? ` s="${st}"` : '';
          return typeof v === 'number' && isFinite(v) ? `<c r="${ref}"${s}><v>${v}</v></c>` : `<c r="${ref}" t="inlineStr"${s}><is><t xml:space="preserve">${xe(v)}</t></is></c>`;
        }).join('');
        return `<row r="${ri + 1}">${cells}</row>`;
      }).join('');
      const cols = sh.widths ? `<cols>${sh.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>` : '';
      files.push({name: `xl/worksheets/sheet${si + 1}.xml`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${NS}">${cols}<sheetData>${body}</sheetData>${sh.merges ? `<mergeCells count="${sh.merges.length}">${sh.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''}</worksheet>`});
    });
    files.push({name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`});
    files.push({name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RNS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`});
    files.push({name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${NS}" xmlns:r="${RNS}"><sheets>${sheets.map((s, i) => `<sheet name="${xe(s.name.replace(/[\[\]:*?\/\\]/g, '').slice(0, 31))}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`});
    files.push({name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="${RNS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rIdS" Type="${RNS}/styles" Target="styles.xml"/></Relationships>`});
    files.push({name: 'xl/styles.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${NS}"><numFmts count="2"><numFmt numFmtId="164" formatCode="${xe('_-"R$"\\ * #,##0.00_-;\\-"R$"\\ * #,##0.00_-;_-"R$"\\ * "-"??_-;_-@_-')}"/><numFmt numFmtId="165" formatCode="#,##0.0"/></numFmts><fonts count="2"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="8"><xf fontId="0"/><xf fontId="1" applyFont="1"/><xf fontId="0" numFmtId="164" applyNumberFormat="1"/><xf fontId="0" numFmtId="9" applyNumberFormat="1"/><xf fontId="0" numFmtId="10" applyNumberFormat="1"/><xf fontId="0" numFmtId="4" applyNumberFormat="1"/><xf fontId="0" numFmtId="165" applyNumberFormat="1"/><xf fontId="1" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs></styleSheet>`});
    const a = document.createElement('a'); a.href = URL.createObjectURL(zip(files)); a.download = nome; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }
  return {read, write};
})();

/* =====================================================================
   ARMAZENAMENTO LOCAL (IndexedDB)
   ===================================================================== */
const DEF = JSON.parse(document.getElementById('defaults').textContent);
const novoEstado = () => ({
  versao: 2,
  pessoal: {MA: {rows: [], carga: null}, PI: {rows: [], carga: null}},
  criterios: JSON.parse(JSON.stringify(DEF.criterios)),
  faixas: JSON.parse(JSON.stringify(DEF.faixas)),
  bonus: JSON.parse(JSON.stringify(DEF.bonus)),
  servIndex: [],
  dias: {}
});
let state;

/* =====================================================================
   REGRAS DE NEGÓCIO
   ===================================================================== */
const STATUS_LISTA = ['ATIVO', 'INATIVO', 'FÉRIAS', 'AFASTADO', 'LICENÇA MATERNIDADE', 'INSS', 'APOSENTADO'];
const STATUS_ACOMP = s => { const n = NORM(s); return n === 'FERIAS' || n === 'AFASTADO' || n.startsWith('LICEN') || n === 'INSS' || n === 'APOSENTADO'; };
const FUNCOES_LEITURISTA = ['AGENTE COMER LEITURISTA A PE', 'AG.COMER LEITURISTA/MOTOCICLIS', 'AG COMERCIAL CADASTR LEITURIST', 'LEITURISTA'];
const ehLeiturista = f => FUNCOES_LEITURISTA.includes(NORM(f));
const REG_ALIAS = r => { const n = NORM(r); return n === 'NORTE' ? 'PARNAIBA' : n; }; // PI: PARNAIBA = NORTE
const SEM_INFO = v => /^SEM INFORMA/.test(NORM(v));
const TATE_PLACEHOLDER = v => /^NAO POSSUI/.test(NORM(v)) || SEM_INFO(v);
const TATE_OK = v => /^(?:[A-Z]\d{5,8}|TCEN\d{4,6}|TDIN\d{5})$/.test(S(v));
const PES_COLS = [
  ['cod', 'Cod_ Agente'], ['tate', 'Matrícula TATE'], ['cng', 'Matrícula CNG'], ['nome', 'Nome Completo'], ['status', 'Status Contrato'],
  ['setor', 'Setor'], ['funcao', 'Função'], ['perimetro', 'Perímetro'], ['seccional', 'Seccional'], ['regional', 'Regional'], ['uf', 'UF']];
function parseBonus(v) {           // "+ 30%" → 0.30 ; 0.3 → 0.3 ; ilegível → null
  if (typeof v === 'number') return v;
  const m = S(v).replace(/\s/g, '').replace(',', '.').match(/^\+?(\d+(?:\.\d+)?)%?$/);
  return m ? Number(m[1]) / (S(v).includes('%') || Number(m[1]) > 1 ? 100 : 1) : null;
}
function faixaDe(uf, pontos) {
  const fx = state.faixas.rows.filter(f => f.uf === uf && isNum(f.qtd)).sort((a, b) => toNum(a.qtd) - toNum(b.qtd));
  let i = -1; fx.forEach((f, k) => { if (pontos >= toNum(f.qtd)) i = k; });
  return {faixa: fx[i] || null, prox: fx[i + 1] || null};
}

/* ---------- pendências (mini painéis) ---------- */
function issuesPessoal(uf) {
  const rows = state.pessoal[uf].rows, out = [];
  const conta = (campo) => { const m = {}; rows.forEach(r => { const v = S(r[campo]).trim(); if (v && !TATE_PLACEHOLDER(v)) (m[v] = m[v] || []).push(r); }); return m; };
  const dT = conta('tate'), dC = conta('cng');
  rows.forEach(r => {
    const add = (nivel, msg) => out.push({nivel, msg, r});
    const t = S(r.tate);
    if (t.trim() && !TATE_PLACEHOLDER(t) && dT[t.trim()].length > 1) add('crit', 'Matrícula TATE repetida');
    if (S(r.cng).trim() && !SEM_INFO(r.cng) && dC[S(r.cng).trim()].length > 1) add('crit', 'Matrícula CNG repetida');
    if (!t.trim()) add('alert', 'Sem Matrícula TATE');
    else if (TATE_PLACEHOLDER(t)) add('alert', `Matrícula TATE sem dado ("${t}")`);
    const falt = [['nome', 'Nome'], ['status', 'Status'], ['funcao', 'Função'], ['setor', 'Setor'], ['seccional', 'Seccional'], ['regional', 'Regional']]
      .filter(([k]) => !S(r[k]).trim() || SEM_INFO(r[k])).map(([, l]) => l);
    if (falt.length) add('alert', 'Dado ausente: ' + falt.join(', '));
    if (t.trim() && !TATE_PLACEHOLDER(t) && !TATE_OK(t.trim())) add('aten', `Matrícula TATE fora do padrão ("${t}")`);
    const c = S(r.cng);
    if (c && !SEM_INFO(c) && !(uf === 'MA' ? /^\d{6}$/ : /^\d{4,6}$/).test(c)) add('aten', `Matrícula CNG fora do padrão ("${c}")`);
    if (S(r.status).trim() && !SEM_INFO(r.status) && !STATUS_LISTA.includes(S(r.status).trim())) add('aten', `Status com grafia diferente ("${S(r.status)}")`);
    const esp = PES_COLS.filter(([k]) => S(r[k]) !== S(r[k]).trim()).map(([, l]) => l);
    if (esp.length) add('aten', 'Espaço sobrando: ' + esp.join(', '));
    if (r.ausente) add('aten', 'Não veio na última carga');
  });
  return out;
}
function dupIssues(arr, key, val, rotulo, out, bloco) {
  const m = {}; arr.forEach((r, i) => { const k = key(r); if (k) (m[k] = m[k] || []).push(i); });
  Object.entries(m).forEach(([k, is]) => { if (is.length < 2) return;
    const difere = new Set(is.map(i => S(val(arr[i])))).size > 1;
    out.push({nivel: difere ? 'crit' : 'aten', msg: `${rotulo} "${k.replace(/\|/g, ' · ')}" repetido ${is.length}× ${difere ? 'com valores diferentes' : '(mesmo valor)'}`, bloco});
  });
}
function sn(v, ok, rot, bloco, out) {   // compara sem alterar: maiúscula/minúscula diferente = ATENÇÃO
  if (ok.includes(S(v))) return;
  if (ok.map(x => x.toUpperCase()).includes(NORM(v))) out.push({nivel: 'aten', msg: `${rot} "${S(v)}" com maiúscula/minúscula diferente do padrão (${ok.join('/')})`, bloco});
  else out.push({nivel: 'alert', msg: `${rot} vazia ou diferente de ${ok.join('/')}`, bloco});
}
function issuesCriterios() {
  const c = state.criterios, out = [];
  dupIssues(c.A1, r => S(r.sigla), r => r.valido, 'Tipo', out, 'A1');
  c.A1.forEach(r => { sn(r.valido, ['S', 'N'], `A1 · ${S(r.sigla) || '(sem sigla)'}: validade`, 'A1', out); if (!S(r.sigla).trim()) out.push({nivel: 'alert', msg: 'A1 · linha sem sigla', bloco: 'A1'}); });
  dupIssues(c.A2, r => r.uf + '|' + r.sigla, r => r.peso, 'Peso', out, 'A2');
  c.A2.forEach(r => { if (!(isNum(r.peso) || S(r.peso) === '**')) out.push({nivel: 'alert', msg: `A2 · ${r.uf} ${S(r.sigla)}: peso vazio ou inválido`, bloco: 'A2'});
    if (S(r.sigla) && !c.A1.some(a => S(a.sigla) === S(r.sigla))) out.push({nivel: 'aten', msg: `A2 · ${r.uf} ${S(r.sigla)}: tipo não existe na A1`, bloco: 'A2'}); });
  dupIssues(c.A21, r => r.uf + '|' + r.per + '|' + r.sec, r => r.peso, 'Peso por região', out, 'A21');
  c.A21.forEach(r => { if (!isNum(r.peso)) out.push({nivel: 'alert', msg: `A2.1 · ${r.uf} ${S(r.per)} ${S(r.sec) || '(padrão)'}: peso vazio ou inválido`, bloco: 'A21'});
    if (!['R', 'U'].includes(S(r.per))) out.push({nivel: 'alert', msg: `A2.1 · ${r.uf} ${S(r.sec)}: perímetro diferente de R/U`, bloco: 'A21'}); });
  dupIssues(c.B1, r => S(r.nota), r => r.valido, 'Nota', out, 'B1');
  c.B1.forEach(r => sn(r.valido, ['s', 'n'], `B1 · ${S(r.nota)}: validade`, 'B1', out));
  dupIssues(c.B11, r => S(r.retorno), r => r.prod, 'Retorno', out, 'B11');
  c.B11.forEach(r => sn(r.prod, ['s', 'n'], `B1.1 · ${S(r.retorno)}: produtividade`, 'B11', out));
  return out;
}
function issuesFaixas() {
  const out = [];
  ['MA', 'PI'].forEach(uf => {
    const fx = state.faixas.rows.filter(f => f.uf === uf);
    dupIssues(fx, r => S(r.faixa), r => r.qtd, uf + ' · Faixa', out);
    fx.forEach(f => {
      if (!isNum(f.qtd)) out.push({nivel: 'alert', msg: `${uf} · ${S(f.faixa) || '(sem nome)'}: quantidade vazia`});
      if (!isNum(f.fator)) out.push({nivel: 'alert', msg: `${uf} · ${S(f.faixa) || '(sem nome)'}: Fator K vazio`});
      else if (Math.round(toNum(f.fator) * 100) / 100 !== toNum(f.fator)) out.push({nivel: 'alert', msg: `${uf} · ${S(f.faixa)}: Fator K com mais de 2 casas`});
    });
    const ord = fx.filter(f => isNum(f.qtd)).slice().sort((a, b) => S(a.faixa).localeCompare(S(b.faixa)));
    ord.forEach((f, i) => { if (!i) return; const p = ord[i - 1];
      if (toNum(f.qtd) <= toNum(p.qtd)) out.push({nivel: 'crit', msg: `${uf} · ${S(f.faixa)} tem quantidade menor ou igual à ${S(p.faixa)}`});
      if (isNum(f.fator) && isNum(p.fator) && toNum(f.fator) < toNum(p.fator)) out.push({nivel: 'aten', msg: `${uf} · ${S(f.faixa)} tem Fator K menor que a ${S(p.faixa)}`}); });
  });
  return out;
}
function issuesBonus() {
  const out = [], b = state.bonus;
  ['D1', 'D2', 'D3'].forEach(d => {
    dupIssues(b[d], r => r.uf + '|' + S(r.chave), r => r.valor, d, out);
    b[d].forEach(r => {
      if (parseBonus(r.bonus) === null) out.push({nivel: 'alert', msg: `${d} · ${r.uf} ${S(r.chave)}: bônus vazio ou ilegível ("${S(r.bonus)}")`});
      if (!isNum(r.valor)) out.push({nivel: 'alert', msg: `${d} · ${r.uf} ${S(r.chave)}: ${d === 'D1' ? 'meta' : 'quantidade'} vazia`});
    });
  });
  ['MA', 'PI'].forEach(uf => {
    const metas = new Set(b.D1.filter(r => r.uf === uf).map(r => REG_ALIAS(r.chave)));
    const regs = new Set(state.pessoal[uf].rows.filter(r => ehLeiturista(r.funcao) && S(r.regional).trim() && !SEM_INFO(r.regional) && NORM(r.regional) !== 'INATIVO').map(r => REG_ALIAS(r.regional)));
    regs.forEach(rg => { if (!metas.has(rg)) out.push({nivel: 'aten', msg: `D1 · ${uf}: regional ${rg} tem Leituristas na d_Pessoal e não tem meta CNL`}); });
    state.faixas.rows.filter(f => f.uf === uf).forEach(f => ['D2', 'D3'].forEach(d => {
      if (!b[d].some(r => r.uf === uf && S(r.chave) === S(f.faixa))) out.push({nivel: 'aten', msg: `${d} · ${uf}: ${S(f.faixa)} existe em Faixas e não tem limite`});
    }));
  });
  return out;
}
const conta = (arr, n) => arr.filter(x => x.nivel === n).length;

/* =====================================================================
   NAVEGAÇÃO E ESTADO DE TELA
   ===================================================================== */
const VIEWS = {painel: 'Painel Principal', importar: 'Importar dados', base: 'Tabelas Base', erros: 'Erros e alertas', usuarios: 'Usuários'};
const SUBS = [['pesMA', 'd_Pessoal MA'], ['pesPI', 'd_Pessoal PI'], ['cri', 'Critérios e Pesos'], ['fai', 'Faixas e Fator'], ['bon', 'Bônus Cenira']];
const ui = {view: 'painel', sub: 'pesMA', bloco: 'A1', uf: 'MA', sel: null,
  pes: {MA: {q: '', st: '', rg: '', fn: '', pg: 0, nivel: ''}, PI: {q: '', st: '', rg: '', fn: '', pg: 0, nivel: ''}},
  sim: {pontos: 10500, leit: true, d1: true, d2: true, d3: true, reg: ''}};

/* ---------- mini painel genérico ---------- */
function miniPainel(iss, resumo, chave) {
  const lista = ui.sel && ui.sel.k === chave ? iss.filter(i => i.nivel === ui.sel.n) : null;
  const card = (n, rot, desc) => `<button class="pc ${n}${ui.sel && ui.sel.k === chave && ui.sel.n === n ? ' sel' : ''}" data-act="selPend" data-k="${chave}" data-n="${n}"><div class="t">${rot}</div><div class="n">${conta(iss, n)}</div><div class="d">${desc}</div></button>`;
  let html = `<div class="pend">${card('crit', 'CRÍTICO', 'Duplicados ou fora de ordem')}${card('alert', 'ALERTA', 'Dados ausentes ou inválidos')}${card('aten', 'ATENÇÃO', 'Formato ou grafia diferente')}${resumo}</div><p class="hint" style="margin:-2px 0 10px"><button class="lnk" data-view="erros">Ver todas as pendências em Erros e alertas</button></p>`;
  if (lista) {
    const lim = lista.slice(0, 300);
    html += `<div class="lista">${lista.length ? `<div class="tbox"><table><thead><tr><th>Pendência</th>${lim[0].r ? '<th>Mat. TATE</th><th>Mat. CNG</th><th>Nome</th><th>Status</th>' : ''}</tr></thead><tbody>${lim.map(i => `<tr><td class="wrap">${esc(i.msg)}</td>${i.r ? `<td>${esc(i.r.tate)}</td><td>${esc(i.r.cng)}</td><td>${esc(i.r.nome)}</td><td>${esc(i.r.status)}</td>` : ''}</tr>`).join('')}</tbody></table></div>${lista.length > 300 ? `<p class="hint">Mostrando 300 de ${lista.length}.</p>` : ''}` : '<div class="alerta al-ok">Nenhuma pendência neste nível.</div>'}</div>`;
  }
  return html;
}

/* =====================================================================
   TELAS
   ===================================================================== */
function vBase() {
  const corpo = {pesMA: () => vPessoal('MA'), pesPI: () => vPessoal('PI'), cri: vCriterios, fai: vFaixas, bon: vBonus}[ui.sub]();
  return `<div class="chips">${SUBS.map(([k, l]) => `<button class="chip ${k === ui.sub ? 'on' : ''}" data-sub="${k}">${l}</button>`).join('')}</div>${corpo}`;
}

/* ---------- d_Pessoal ---------- */
function vPessoal(uf) {
  const P = state.pessoal[uf], f = ui.pes[uf], iss = issuesPessoal(uf);
  const nivelDe = new Map(); const ord = {crit: 3, alert: 2, aten: 1};
  iss.forEach(i => { if ((ord[i.nivel] || 0) > (ord[nivelDe.get(i.r)] || 0)) nivelDe.set(i.r, i.nivel); });
  const acomp = P.rows.filter(r => STATUS_ACOMP(r.status));
  const statusCard = `<button class="pc info" data-act="selPend" data-k="pes${uf}" data-n="info"><div class="t">STATUS</div><div class="n">${acomp.length}</div><div class="d">Férias, afastado, licença, INSS, aposentado</div></button>`;
  const issCom = iss.concat(acomp.map(r => ({nivel: 'info', msg: 'Em acompanhamento: ' + S(r.status), r})));
  const q = NORM(f.q);
  let rows = P.rows.filter(r => (!q || NORM([r.tate, r.cng, r.cod, r.nome].join(' ')).includes(q)) && (!f.st || S(r.status) === f.st) && (!f.rg || S(r.regional) === f.rg) && (!f.fn || S(r.funcao) === f.fn) && (!f.nivel || nivelDe.get(r) === f.nivel));
  const pags = Math.max(1, Math.ceil(rows.length / 50)); if (f.pg >= pags) f.pg = pags - 1;
  const page = rows.slice(f.pg * 50, f.pg * 50 + 50);
  const opts = (k, sel) => [...new Set(P.rows.map(r => S(r[k])))].sort().map(v => `<option value="${esc(v)}" ${v === sel ? 'selected' : ''}>${esc(v || '(vazio)')}</option>`).join('');
  const stSel = r => { const lst = STATUS_LISTA.includes(S(r.status)) ? STATUS_LISTA : [S(r.status), ...STATUS_LISTA];
    return `<select class="ed" data-act-change="status" data-uf="${uf}" data-id="${r.id}">${lst.map(s => `<option ${s === S(r.status) ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select>`; };
  const desde = r => r.hist && r.hist.length ? r.hist[r.hist.length - 1].data.split(' ')[0] : '—';
  const cls = r => nivelDe.has(r) ? 'r-' + nivelDe.get(r) : '';
  const carga = P.carga ? `Carregada em ${esc(P.carga.data)} · ${esc(P.carga.arquivo)}` : 'Ainda não carregada';
  return `
  <div class="bar"><span class="hint">${n0(P.rows.length)} pessoas · ${carga}</span>
    <span class="row"><button class="btn btn-vd" data-act="carregar" data-tipo="pes${uf}">Carregar planilha</button><button class="btn btn-s" data-act="extrairPes" data-uf="${uf}" ${P.rows.length ? '' : 'disabled'}>Extrair base</button></span></div>
  ${miniPainel(issCom, statusCard, 'pes' + uf)}
  <div class="sec">Base de pessoal ${uf}</div>
  <div class="row" style="margin-bottom:8px">
    <input id="pesQ" data-uf="${uf}" placeholder="Buscar nome, TATE, CNG ou código" value="${esc(f.q)}" style="width:250px">
    <select data-act-change="pesF" data-uf="${uf}" data-f="st"><option value="">Status: todos</option>${opts('status', f.st)}</select>
    <select data-act-change="pesF" data-uf="${uf}" data-f="rg"><option value="">Regional: todas</option>${opts('regional', f.rg)}</select>
    <select data-act-change="pesF" data-uf="${uf}" data-f="fn"><option value="">Função: todas</option>${opts('funcao', f.fn)}</select>
    <select data-act-change="pesF" data-uf="${uf}" data-f="nivel"><option value="">Pendência: todas</option><option value="crit" ${f.nivel === 'crit' ? 'selected' : ''}>Crítico</option><option value="alert" ${f.nivel === 'alert' ? 'selected' : ''}>Alerta</option><option value="aten" ${f.nivel === 'aten' ? 'selected' : ''}>Atenção</option></select>
  </div>
  <div class="tbox"><table><thead><tr><th>Mat. TATE</th><th>Mat. CNG</th><th>Cód.</th><th>Nome</th><th>Função</th><th>Regional</th><th>Seccional</th><th>Status</th><th>Desde</th><th></th></tr></thead><tbody>
  ${page.map(r => `<tr class="${cls(r)}"><td>${esc(r.tate) || '<span class="pill p-alert">vazio</span>'}</td><td>${esc(r.cng)}</td><td>${esc(r.cod)}</td><td>${esc(r.nome)}</td><td>${esc(r.funcao)}</td><td>${esc(r.regional)}</td><td>${esc(r.seccional)}</td><td>${stSel(r)}</td><td>${desde(r)}</td><td><button class="lnk" data-act="hist" data-uf="${uf}" data-id="${r.id}">Histórico</button></td></tr>`).join('') || `<tr><td colspan="10" class="vazio">${P.rows.length ? 'Nenhuma pessoa encontrada.' : 'Carregue a planilha da d_Pessoal ' + uf + ' para começar.'}</td></tr>`}
  <tr class="add" data-act="addPes" data-uf="${uf}"><td colspan="10">+ Cadastrar agente</td></tr>
  </tbody></table></div>
  <div class="pag"><span>${n0(rows.length)} de ${n0(P.rows.length)} pessoas</span><span class="row"><button class="btn btn-s btn-sm" data-act="pg" data-uf="${uf}" data-d="-1" ${f.pg ? '' : 'disabled'}>‹ Anterior</button> Página ${f.pg + 1} de ${pags} <button class="btn btn-s btn-sm" data-act="pg" data-uf="${uf}" data-d="1" ${f.pg < pags - 1 ? '' : 'disabled'}>Próxima ›</button></span></div>`;
}

/* ---------- tabela editável genérica ---------- */
// col: {k, l, t:'txt'|'num'|'fator'|'pct'|'peso'|'sel', o:[opções], ed:true, w}
function tabela(bloco, arr, cols, filtro, addLbl) {
  const idx = arr.map((r, i) => i).filter(i => !filtro || filtro(arr[i]));
  const cell = (r, i, c) => {
    const v = r[c.k];
    if (!c.ed) return `<td class="${c.t === 'num' || c.t === 'pct' || c.t === 'fator' ? 'num' : ''}">${c.t === 'pct' ? pct(v) : c.t === 'fator' ? (isNum(v) ? brl(v) : '') : esc(v)}</td>`;
    const da = `data-b="${bloco}" data-i="${i}" data-k="${c.k}" data-t="${c.t}"`;
    if (c.t === 'sel') { const o = c.o.includes(S(v)) ? c.o : [S(v), ...c.o]; return `<td><select class="ed" ${da}>${o.map(x => `<option ${x === S(v) ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></td>`; }
    const shown = c.t === 'pct' ? (isNum(v) ? (+(toNum(v) * 100).toPrecision(12)).toLocaleString('pt-BR', {minimumFractionDigits: 1, maximumFractionDigits: 4, useGrouping: false}) : S(v)) : c.t === 'fator' ? (isNum(v) ? toNum(v).toFixed(2).replace('.', ',') : S(v)) : S(v).replace(/^(\d+)\.(\d+)$/, '$1,$2');
    return `<td class="${c.t !== 'txt' ? 'num' : ''}"><input class="ed ${c.t !== 'txt' ? 'ed-num' : ''}" ${da} value="${esc(shown)}" ${c.w ? `style="width:${c.w}px"` : ''}>${c.t === 'pct' ? ' %' : ''}</td>`;
  };
  return `<div class="tbox"><table><thead><tr>${cols.map(c => `<th class="${['num', 'pct', 'fator', 'peso'].includes(c.t) ? 'num' : ''}">${c.l}</th>`).join('')}<th></th></tr></thead><tbody>
    ${idx.map(i => `<tr>${cols.map(c => cell(arr[i], i, c)).join('')}<td>${arr[i]._novo ? `<button class="lnk" data-act="delLinha" data-b="${bloco}" data-i="${i}">remover</button>` : ''}</td></tr>`).join('') || `<tr><td colspan="${cols.length + 1}" class="vazio">Sem linhas</td></tr>`}
    <tr class="add" data-act="addLinha" data-b="${bloco}"><td colspan="${cols.length + 1}">+ ${addLbl}</td></tr></tbody></table></div>`;
}
const blocos = () => ({A1: state.criterios.A1, A2: state.criterios.A2, A21: state.criterios.A21, B1: state.criterios.B1, B11: state.criterios.B11, FX: state.faixas.rows, D1: state.bonus.D1, D2: state.bonus.D2, D3: state.bonus.D3});
const ufChips = () => `<span class="row">${['MA', 'PI'].map(u => `<button class="chip ${ui.uf === u ? 'on' : ''}" data-act="uf" data-uf="${u}">${u}</button>`).join('')}</span>`;

/* ---------- Critérios e Pesos ---------- */
function vCriterios() {
  const c = state.criterios, iss = issuesCriterios();
  const contam = c.A1.filter(r => NORM(r.valido) === 'S').length;
  const resumo = `<div class="pc ok" style="cursor:default"><div class="t">RESUMO</div><div class="n">${contam}/${c.A1.length}</div><div class="d">Tipos de serviço que contam</div></div>`;
  const B = ui.bloco;
  const def = {
    A1: () => tabela('A1', c.A1, [{k: 'sigla', l: 'Sigla', t: 'txt', ed: !!0}, {k: 'tipo', l: 'Tipo de serviço'}, {k: 'setor', l: 'Setor'}, {k: 'valido', l: 'Serviço válido', t: 'sel', o: ['S', 'N'], ed: true}], null, 'Novo tipo de serviço'),
    A2: () => tabela('A2', c.A2, [{k: 'uf', l: 'Estado'}, {k: 'sigla', l: 'Sigla'}, {k: 'tipo', l: 'Tipo de serviço'}, {k: 'setor', l: 'Setor'}, {k: 'peso', l: 'Peso', t: 'peso', ed: true, w: 90}], r => r.uf === ui.uf, 'Novo peso de serviço'),
    A21: () => tabela('A21', c.A21, [{k: 'uf', l: 'Estado'}, {k: 'per', l: 'Perímetro'}, {k: 'regional', l: 'Regional'}, {k: 'sec', l: 'Seccional'}, {k: 'peso', l: 'Peso', t: 'num', ed: true, w: 90}], r => r.uf === ui.uf, 'Nova seccional'),
    B1: () => tabela('B1', c.B1, [{k: 'nota', l: 'Nota'}, {k: 'desc', l: 'Descrição'}, {k: 'situacao', l: 'Situação'}, {k: 'valido', l: 'Serviço válido', t: 'sel', o: ['s', 'n'], ed: true}], null, 'Nova nota'),
    B11: () => tabela('B11', c.B11, [{k: 'retorno', l: 'Retorno de campo'}, {k: 'prod', l: 'Produtividade', t: 'sel', o: ['s', 'n'], ed: true}], null, 'Novo retorno')
  };
  const nomes = {A1: 'A1 Serviços válidos', A2: 'A2 Peso por serviço', A21: 'A2.1 Peso por região', B1: 'B1 Notas de leitura', B11: 'B1.1 Retornos de campo'};
  return `
  <div class="bar"><span class="hint">${esc(c.fonte || '')}</span><span class="row"><button class="btn btn-vd" data-act="carregar" data-tipo="cri">Carregar planilha</button><button class="btn btn-s" data-act="extrairCri">Extrair base</button></span></div>
  ${miniPainel(iss, resumo, 'cri')}
  <div class="alerta al-info"><span>ℹ</span><span><b>Regra de ouro:</b> o serviço conta se o tipo for <b>S</b> na A1 e a nota (Leitura) ou o retorno (Cobrança/Negociação) for <b>s</b>. Sem nota e sem retorno: vale a PRODUTIVIDADE da base. Nota ou retorno fora da tabela: ALERTA CRÍTICO, não conta até a decisão do operador.</span></div>
  <div class="bar"><span class="row">${Object.entries(nomes).map(([k, l]) => `<button class="chip ${B === k ? 'on' : ''}" data-act="bloco" data-b="${k}">${l}</button>`).join('')}</span>${['A2', 'A21'].includes(B) ? ufChips() : ''}</div>
  ${def[B]()}`;
}

/* ---------- Faixas e Fator ---------- */
function vFaixas() {
  const iss = issuesFaixas(), uf = ui.uf, fxs = state.faixas.rows.filter(f => f.uf === uf);
  const s = ui.sim, pontos = Math.max(0, Number(s.pontos) || 0), {faixa, prox} = faixaDe(uf, pontos);
  const prod = faixa ? Math.round(pontos * toNum(faixa.fator) * 100) / 100 : 0;
  const d1rows = state.bonus.D1.filter(r => r.uf === uf); if (!d1rows.some(r => S(r.chave) === s.reg)) s.reg = S(d1rows[0]?.chave || '');
  const b1 = parseBonus(d1rows.find(r => S(r.chave) === s.reg)?.bonus) || 0;
  const bf = d => parseBonus(state.bonus[d].find(r => r.uf === uf && faixa && S(r.chave) === S(faixa.faixa))?.bonus) || 0;
  const bon = s.leit && faixa ? (s.d1 ? b1 : 0) + (s.d2 ? bf('D2') : 0) + (s.d3 ? bf('D3') : 0) : 0;
  const final = Math.round(prod * (1 + bon) * 100) / 100;
  const okCard = `<div class="pc ok" style="cursor:default"><div class="t">OK</div><div class="n">${fxs.length}</div><div class="d">Faixas do ${uf}</div></div>`;
  return `
  <div class="bar"><span class="row">${ufChips()}<span class="hint">${esc(state.faixas.fonte || '')}</span></span><span class="row"><button class="btn btn-vd" data-act="carregar" data-tipo="fai">Carregar planilha</button><button class="btn btn-s" data-act="extrairFai">Extrair base</button></span></div>
  ${miniPainel(iss, okCard, 'fai')}
  <div class="grid2">
    <div><div class="sec">Faixas · ${uf} ${fx('Fórmula', 'Faixa = maior faixa cuja quantidade mínima de pontos foi atingida no mês.<br>Produtividade = pontos do mês × Fator K da faixa.<br>Abaixo da Faixa01 = R$ 0,00.<br>Fator K em reais, sempre com 2 casas.')}</div>
      ${tabela('FX', state.faixas.rows, [{k: 'faixa', l: 'Faixa'}, {k: 'qtd', l: 'Pontos mínimos', t: 'num', ed: true, w: 110}, {k: 'fator', l: 'Fator K (R$)', t: 'fator', ed: true, w: 90}], r => r.uf === uf, 'Nova faixa')}</div>
    <div><div class="sec">Simulador · ${uf}</div>
      <div class="gbox sim">
        <div class="row"><label class="fld">Pontos no mês<input type="number" min="0" step="1" id="simPts" value="${pontos}" style="width:130px"></label>
          <label class="fld">Agente Leiturista?<select id="simLeit"><option value="1" ${s.leit ? 'selected' : ''}>Sim</option><option value="0" ${!s.leit ? 'selected' : ''}>Não</option></select></label></div>
        <div style="margin-top:8px">Faixa: <b>${faixa ? esc(faixa.faixa) : 'Nenhuma'}</b>${prox ? ` · faltam <b>${n0(toNum(prox.qtd) - pontos)}</b> pontos para a ${esc(prox.faixa)}` : faixa ? ' · faixa máxima' : ''}</div>
        <div>Produtividade: <b>${brl(prod)}</b> ${faixa ? `(${n0(pontos)} × ${brl(faixa.fator)})` : ''}</div>
        ${s.leit ? `<div style="margin-top:4px">Bônus conquistados:</div>
          <label><input type="checkbox" id="simD1" ${s.d1 ? 'checked' : ''}> D1 CNL (+${pct(b1)}) — regional <select id="simReg">${d1rows.map(r => `<option ${S(r.chave) === s.reg ? 'selected' : ''}>${esc(r.chave)}</option>`).join('')}</select></label><br>
          <label><input type="checkbox" id="simD2" ${s.d2 ? 'checked' : ''}> D2 Refaturamento (+${pct(bf('D2'))})</label><br>
          <label><input type="checkbox" id="simD3" ${s.d3 ? 'checked' : ''}> D3 Reclamação (+${pct(bf('D3'))})</label>` : '<div class="hint" style="margin-top:4px">Bônus Cenira só para funções de Leiturista.</div>'}
        <div class="tot">Valor final: <b style="color:var(--vd)">${brl(final)}</b> ${bon ? `(produtividade + ${pct(bon)})` : ''}</div>
      </div></div>
  </div>`;
}

/* ---------- Bônus Cenira ---------- */
function vBonus() {
  const iss = issuesBonus(), uf = ui.uf, b = state.bonus;
  const max = ['D1', 'D2', 'D3'].reduce((s, d) => s + Math.max(0, ...b[d].filter(r => r.uf === uf).map(r => parseBonus(r.bonus) || 0)), 0);
  const maxCard = `<div class="pc ok" style="cursor:default"><div class="t">MÁXIMO ${uf}</div><div class="n">+${pct(max)}</div><div class="d">Soma dos bônus (só Leitura)</div></div>`;
  const tit = {D1: 'D1 · Bônus de CNL', D2: 'D2 · Refaturamento', D3: 'D3 · Reclamação'};
  const fxt = {D1: 'Ganha quem tiver % CNL (não lidos ÷ leituras programadas) igual ou abaixo da meta da sua regional. PARNAIBA = NORTE.', D2: 'Ganha quem tiver refaturamentos no mês igual ou abaixo do limite da sua faixa.', D3: 'Ganha quem tiver reclamações no mês igual ou abaixo do limite da sua faixa.'};
  return `
  <div class="bar"><span class="row">${ufChips()}<span class="hint">${esc(b.fonte || '')} · só Leitura · bônus somam até +100%</span></span><span class="row"><button class="btn btn-vd" data-act="carregar" data-tipo="bon">Carregar planilha</button><button class="btn btn-s" data-act="extrairBon">Extrair base</button></span></div>
  ${miniPainel(iss, maxCard, 'bon')}
  <div class="grid3">${['D1', 'D2', 'D3'].map(d => `<div><div class="sec">${tit[d]} ${fx('Regra', fxt[d])}</div>
    ${tabela(d, b[d], [{k: 'chave', l: d === 'D1' ? 'Regional' : 'Faixa'}, {k: 'valor', l: d === 'D1' ? 'Meta CNL ≤' : 'Qntd. até', t: d === 'D1' ? 'pct' : 'num', ed: true, w: 80}, {k: 'bonus', l: 'Bônus', t: 'txt', ed: true, w: 70}], r => r.uf === uf, d === 'D1' ? 'Regional' : 'Faixa')}</div>`).join('')}</div>
  <p class="hint">O bônus aparece exatamente como veio da planilha (ex.: "+ 30%"). Texto que o painel não consegue ler vira ALERTA.</p>`;
}

/* =====================================================================
   RENDER
   ===================================================================== */
function render() {
  if (!EU) return;
  if ((!podeEditar() && ui.view !== 'painel') || (ui.view === 'usuarios' && !ehAdmin())) ui.view = 'painel';
  $('#con').innerHTML = {painel: vPainel, importar: vImportar, base: vBase, erros: vErros, usuarios: vUsuarios}[ui.view]();
  const nc = podeEditar() ? contaCriticos() : 0; $('#sbErr').textContent = nc; $('#sbErr').style.display = nc ? '' : 'none';
  document.querySelectorAll('.sb-item').forEach(b => b.classList.toggle('active', b.dataset.view === ui.view));
  $('#pageTitle').textContent = VIEWS[ui.view] + (ui.view === 'base' ? ' · ' + SUBS.find(s => s[0] === ui.sub)[1] : '');
  $('#sbStatus').innerHTML = podeEditar() ? sbAtualizacao() : sbLeitor();
}
function renderFoco() {
  setTimeout(() => {
    const a = document.activeElement, sel = a && a.dataset && a.dataset.b ? `[data-b="${a.dataset.b}"][data-i="${a.dataset.i}"][data-k="${a.dataset.k}"]` : a && a.id ? '#' + a.id : null;
    const pos = a && a.selectionStart;
    render();
    if (sel) { const n = document.querySelector(sel); if (n) { n.focus(); try { if (pos != null) n.setSelectionRange(pos, pos); } catch (e) {} } }
  }, 0);
}

/* =====================================================================
   MODAL
   ===================================================================== */
function modal(html) { $('#modal').innerHTML = html; $('#ov').classList.add('on'); }
function fechar() { $('#ov').classList.remove('on'); $('#modal').innerHTML = ''; pendente = null; }
let pendente = null;

/* =====================================================================
   CARGAS (com prévia)
   ===================================================================== */
const H = v => NORM(v).replace(/\s+/g, ' ');
async function lerArquivo(file) { return XLSX.read(await file.arrayBuffer()); }

function prepPessoal(uf, rows, nomeArq) {
  const hi = rows.findIndex(r => r && r.some(v => H(v) === 'MATRICULA TATE'));
  if (hi < 0) throw new Error('Não encontrei a coluna "Matrícula TATE". Use o modelo da d_Pessoal.');
  const hdr = rows[hi].map(H), pos = {};
  const falta = PES_COLS.filter(([k, l]) => { const i = hdr.indexOf(H(l)); if (i >= 0) pos[k] = i; return i < 0; }).map(([, l]) => l);
  if (falta.length) throw new Error('Colunas não encontradas: ' + falta.join(', ') + '. Use o modelo da d_Pessoal.');
  const novos = rows.slice(hi + 1).filter(r => r && PES_COLS.some(([k]) => S(r[pos[k]]) !== ''))
    .map(r => Object.fromEntries(PES_COLS.map(([k]) => [k, S(r[pos[k]])])));
  const outroUF = novos.filter(r => S(r.uf).trim() && NORM(r.uf) !== uf).length;
  const atual = state.pessoal[uf].rows, chave = r => S(r.tate).trim() && !TATE_PLACEHOLDER(r.tate) ? 'T:' + S(r.tate).trim() : S(r.cng).trim() && !SEM_INFO(r.cng) ? 'C:' + S(r.cng).trim() : 'N:' + NORM(r.nome);
  const mapa = new Map(); atual.forEach(r => { const k = chave(r); if (!mapa.has(k)) mapa.set(k, []); mapa.get(k).push(r); });
  const usados = new Set(); let qNovo = 0, qAlt = 0, qIg = 0, qStatus = 0;
  const plano = novos.map(n => {
    const c = (mapa.get(chave(n)) || []).find(r => !usados.has(r));
    if (!c) { qNovo++; return {n, c: null}; }
    usados.add(c);
    const dif = PES_COLS.some(([k]) => S(c[k]) !== S(n[k]));
    if (dif) qAlt++; else qIg++;
    if (S(c.status) !== S(n.status)) qStatus++;
    return {n, c};
  });
  const aus = atual.filter(r => !usados.has(r)).length;
  return {tipo: 'pes', uf, nomeArq, plano, resumo: {total: novos.length, qNovo, qAlt, qIg, qStatus, aus, outroUF}};
}
function aplicarPessoal(p) {
  const P = state.pessoal[p.uf], dt = hoje(), vistos = new Set();
  p.plano.forEach(({n, c}) => {
    if (!c) { const r = {id: uid(), ...n, hist: [{data: dt, de: '', para: S(n.status), origem: 'carga'}], ausente: false}; P.rows.push(r); vistos.add(r); return; }
    vistos.add(c);
    if (S(c.status) !== S(n.status)) (c.hist = c.hist || []).push({data: dt, de: S(c.status), para: S(n.status), origem: 'carga'});
    PES_COLS.forEach(([k]) => c[k] = n[k]); c.ausente = false;
  });
  P.rows.forEach(r => { if (!vistos.has(r)) r.ausente = true; });
  P.carga = {data: dt, arquivo: p.nomeArq};
}

function prepCriterios(rows, nomeArq) {
  const hi = rows.findIndex(r => r && H(r[0]) === 'SIGLA');
  if (hi < 0) throw new Error('Não encontrei o cabeçalho "SIGLA". Use o modelo de Critérios e Pesos.');
  const h = rows[hi].map(H), find = (nome, de = 0) => h.indexOf(H(nome), de);
  const a2s = find('SIGLA', 1), a2e = a2s - 1, a21 = find('PERIMETRO/SECCIONAL'), b1 = find('NOTA'), b11 = find('RETORNO DE CAMPO');
  if ([a2s, a21, b1, b11].some(i => i < 0) || h[a2e] !== 'ESTADO' || h[a21 - 1] !== 'ESTADO') throw new Error('A planilha não segue o modelo de Critérios e Pesos (3ª versão, com ESTADO na A2 e na A2.1).');
  const d = rows.slice(hi + 1), v = (r, i) => r[i] === null || r[i] === undefined ? '' : r[i];
  const novo = {
    A1: d.filter(r => S(v(r, 0)).trim() && S(v(r, 3)).trim() && !/^[SN]\s*-/.test(S(r[0]))).map(r => ({sigla: v(r, 0), tipo: v(r, 1), setor: v(r, 2), valido: v(r, 3)})),
    A2: d.filter(r => S(v(r, a2e)).trim() && S(v(r, a2s)).trim()).map(r => ({uf: v(r, a2e), sigla: v(r, a2s), tipo: v(r, a2s + 1), setor: v(r, a2s + 2), peso: v(r, a2s + 3)})),
    A21: d.filter(r => S(v(r, a21 - 1)).trim()).map(r => ({uf: v(r, a21 - 1), chave: v(r, a21), per: v(r, a21 + 1), regional: v(r, a21 + 2), sec: v(r, a21 + 3), peso: v(r, a21 + 4)})),
    B1: d.filter(r => S(v(r, b1)).trim()).map(r => ({nota: v(r, b1), desc: v(r, b1 + 1), situacao: v(r, b1 + 2), valido: v(r, b1 + 3), letra: v(r, b1 + 4), juncao: v(r, b1 + 5)})),
    B11: d.filter(r => S(v(r, b11)).trim()).map(r => ({retorno: v(r, b11), prod: v(r, b11 + 1)})),
    fonte: nomeArq + ' · carregada em ' + hoje()
  };
  const c = state.criterios, res = ['A1', 'A2', 'A21', 'B1', 'B11'].map(k => [k, c[k].length, novo[k].length]);
  return {tipo: 'cri', novo, res};
}
function prepFaixas(rows, nomeArq) {
  const hi = rows.findIndex(r => r && H(r[0]) === 'ESTADO' && r.some(x => H(x) === 'FATOR K'));
  if (hi < 0) throw new Error('Não encontrei as colunas ESTADO / Faixa / Qnt. Serviço / FATOR K.');
  const h = rows[hi].map(H), iF = h.indexOf('FAIXA'), iQ = h.findIndex(x => x.startsWith('QNT')), iK = h.indexOf('FATOR K');
  const novo = rows.slice(hi + 1).filter(r => r && S(r[0]).trim()).map(r => ({uf: S(r[0]), faixa: S(r[iF] ?? ''), qtd: r[iQ] ?? '', fator: r[iK] ?? ''}));
  return {tipo: 'fai', novo: {rows: novo, fonte: nomeArq + ' · carregada em ' + hoje()}, res: [['Faixas', state.faixas.rows.length, novo.length]]};
}
function prepBonus(rows, nomeArq) {
  const novo = {D1: [], D2: [], D3: [], fonte: nomeArq + ' · carregada em ' + hoje()}; let cur = null, ie = -1;
  rows.forEach(r => {
    if (!r) return;
    const t = r.map(x => S(x).trim()).find(x => /^D[123]\s*-/.test(x)); if (t) { cur = t.slice(0, 2); ie = -1; return; }
    const e = r.findIndex(x => H(x) === 'ESTADO'); if (e >= 0) { ie = e; return; }
    if (cur && ie >= 0 && S(r[ie]).trim()) novo[cur].push({uf: S(r[ie]), chave: r[ie + 1] ?? '', valor: r[ie + 2] ?? '', bonus: r[ie + 3] ?? ''});
  });
  if (!novo.D1.length && !novo.D2.length && !novo.D3.length) throw new Error('Não encontrei os blocos D1, D2 e D3. Use o modelo de Regras de Bônus Cenira.');
  return {tipo: 'bon', novo, res: ['D1', 'D2', 'D3'].map(k => [k, state.bonus[k].length, novo[k].length])};
}
function previa(p) {
  pendente = p;
  if (p.tipo === 'pes') {
    const r = p.resumo;
    modal(`<h3>Carregar d_Pessoal ${p.uf} · prévia</h3><p class="hint">${esc(p.nomeArq)}</p>
      <div class="cards" style="margin-top:10px"><div class="card vd"><div class="cl">Novos</div><div class="cv">${n0(r.qNovo)}</div></div><div class="card az"><div class="cl">Alterados</div><div class="cv">${n0(r.qAlt)}</div><div class="cs">${n0(r.qStatus)} com mudança de status</div></div><div class="card cz"><div class="cl">Sem mudança</div><div class="cv">${n0(r.qIg)}</div></div><div class="card am"><div class="cl">Não vieram no arquivo</div><div class="cv">${n0(r.aus)}</div><div class="cs">Continuam na base, marcados</div></div></div>
      ${r.outroUF ? `<div class="alerta al-crit">⚠ ${n0(r.outroUF)} linha(s) com UF diferente de ${p.uf}. Confira se é o arquivo certo.</div>` : ''}
      <p class="hint">Os dados entram exatamente como estão na planilha. Problemas aparecem no mini painel depois da carga.</p>
      <div class="btn-row"><button class="btn btn-s" data-act="fechar">Cancelar</button><button class="btn btn-p" data-act="confirmar">Confirmar carga</button></div>`);
  } else {
    modal(`<h3>Carregar ${{cri: 'Critérios e Pesos', fai: 'Faixas e Fator', bon: 'Bônus Cenira'}[p.tipo]} · prévia</h3>
      <div class="tbox"><table><thead><tr><th>Bloco</th><th class="num">Linhas hoje</th><th class="num">Linhas no arquivo</th></tr></thead><tbody>${p.res.map(([k, a, b]) => `<tr><td>${k}</td><td class="num">${a}</td><td class="num">${b}</td></tr>`).join('')}</tbody></table></div>
      <div class="alerta al-warn">A tabela atual será substituída pela do arquivo, inclusive as edições feitas no painel.</div>
      <div class="btn-row"><button class="btn btn-s" data-act="fechar">Cancelar</button><button class="btn btn-p" data-act="confirmar">Confirmar carga</button></div>`);
  }
}
function confirmar() {
  const p = pendente; if (!p) return;
  if (p.tipo === 'pes') aplicarPessoal(p);
  if (p.tipo === 'cri') state.criterios = p.novo;
  if (p.tipo === 'fai') state.faixas = p.novo;
  if (p.tipo === 'bon') state.bonus = p.novo;
  const tab = p.tipo === 'pes' ? 'pes' + p.uf : p.tipo;
  registrarVersao(tab, 'carga', p.tipo === 'pes' ? p.nomeArq : (p.novo && p.novo.fonte) || '');
  auditar('carga de planilha', {tabela: tab, arquivo: p.nomeArq || (p.novo && p.novo.fonte) || ''});
  fechar(); ui.sel = null; salvar(); render(); toast('Carga concluída');
}

/* =====================================================================
   EXTRAÇÕES (.xlsx no mesmo modelo)
   ===================================================================== */
const dataArq = () => new Date().toISOString().slice(0, 10);
function extrairPes(uf) {
  const P = state.pessoal[uf];
  const rows = [PES_COLS.map(c => c[1]), ...P.rows.map(r => PES_COLS.map(([k]) => r[k]))];
  const hist = [['Matrícula TATE', 'Nome Completo', 'Data', 'Status anterior', 'Novo status', 'Origem'], ...P.rows.flatMap(r => (r.hist || []).map(h => [r.tate, r.nome, h.data, h.de, h.para, h.origem]))];
  XLSX.write([{name: 'Plan1', rows, bold: [0], widths: [12, 14, 14, 40, 18, 34, 34, 12, 26, 14, 6]}, {name: 'Histórico de status', rows: hist, bold: [0], widths: [14, 40, 20, 20, 20, 10]}], `d_pessoal_${uf}_${dataArq()}.xlsx`);
}
function extrairCri() {
  const c = state.criterios, g = [];
  const put = (r, col, v) => { (g[r] = g[r] || [])[col] = v; };
  ['A1 - Serviços Válidos', 'A2 - Peso por Serviço Válido', 'A2.1 - Peso por Serviço Válido / Região', 'B1 - APONTAMENTOS E NOTAS COMO SERVIÇOS VÁLIDOS', 'B1.1 APONTAMENTOS NEGOCIAÇÃO'].forEach((t, i) => put(0, [0, 5, 11, 18, 25][i], t));
  ['SIGLA', 'TIPO_SERVIÇO', 'SETOR', 'SERVIÇO VÁLIDO', null, 'ESTADO', 'SIGLA', 'TIPO_SERVIÇO', 'SETOR', 'PESO', null, 'ESTADO', 'PERÍMETRO/SECCIONAL', 'PERÍMETRO', 'REGIONAL', 'SECCIONAL', 'PESO', null, 'NOTA', 'DESCRIÇÃO ', 'SITUAÇÃO', 'SERVIÇO VÁLIDO', 'LETRA', 'JUNÇÃO_NT', null, 'RETORNO DE CAMPO', 'PRODUTIVIDADE'].forEach((v, i) => v && put(2, i, v));
  c.A1.forEach((r, i) => ['sigla', 'tipo', 'setor', 'valido'].forEach((k, j) => put(3 + i, j, r[k])));
  put(3 + c.A1.length, 0, 'S - Serviço Contabilizado'); put(4 + c.A1.length, 0, 'N- Serviço Não Contabilizado');
  c.A2.forEach((r, i) => ['uf', 'sigla', 'tipo', 'setor', 'peso'].forEach((k, j) => put(3 + i, 5 + j, r[k])));
  put(3 + c.A2.length, 5, '** - Peso atribuído por região'); put(4 + c.A2.length, 5, 'VALORES FIXOS');
  c.A21.forEach((r, i) => ['uf', 'chave', 'per', 'regional', 'sec', 'peso'].forEach((k, j) => put(3 + i, 11 + j, k === 'chave' ? (S(r.chave) || S(r.per) + S(r.sec)) : r[k])));
  c.B1.forEach((r, i) => ['nota', 'desc', 'situacao', 'valido', 'letra', 'juncao'].forEach((k, j) => put(3 + i, 18 + j, k === 'letra' ? (S(r.letra) || S(r.nota).slice(0, 1)) : r[k])));
  c.B11.forEach((r, i) => ['retorno', 'prod'].forEach((k, j) => put(3 + i, 25 + j, r[k])));
  for (let i = 0; i < g.length; i++) g[i] = g[i] || [];
  XLSX.write([{name: 'Plan1', rows: g, bold: [0, 2]}], `Criterios_e_Pesos_por_servicos_${dataArq()}.xlsx`);
}
function extrairFai() {
  XLSX.write([{name: 'Plan1', rows: [['ESTADO', 'Faixa', 'Qnt. Serviço', 'FATOR K'], ...state.faixas.rows.map(r => [r.uf, r.faixa, isNum(r.qtd) ? toNum(r.qtd) : r.qtd, isNum(r.fator) ? toNum(r.fator) : r.fator])], bold: [0], widths: [8, 10, 14, 10]}], `Faixas_e_Fator_Multiplicador_${dataArq()}.xlsx`);
}
function extrairBon() {
  const g = [], b = state.bonus, cab = {D1: ['ESTADO', 'Regional', 'Meta CNL', 'Bônus'], D2: ['ESTADO', 'Faixa', 'Qntd. Até', 'Bônus'], D3: ['ESTADO', 'Faixa', 'Qntd. Até', 'Bônus']};
  const tit = {D1: 'D1 - Bônus de CNL Quantidade', D2: 'D2 - Bônus Refaturamento', D3: 'D3 - Bônus Reclamação'}, bold = [];
  ['D1', 'D2', 'D3'].forEach(d => { if (g.length) g.push([]); bold.push(g.length); g.push([null, tit[d]]); g.push([]); bold.push(g.length); g.push(cab[d]);
    b[d].forEach(r => g.push([r.uf, r.chave, isNum(r.valor) ? toNum(r.valor) : r.valor, r.bonus])); });
  XLSX.write([{name: 'Plan1', rows: g, bold, widths: [8, 18, 12, 10]}], `Tabela_de_Regras_de_Bonus_Cenira_${dataArq()}.xlsx`);
}

/* =====================================================================
   FASE 2 — BASE DE SERVIÇO (A1_Serviço)
   ===================================================================== */
const COLS_SERV = [['data', 'DATA_TAREFA'], ['tipo', 'TIPO'], ['per', 'PERIMETRO'], ['reg', 'REGIONAL'], ['sec', 'SECCIONAL'], ['agente', 'AGENTE'],
  ['ret', 'TEXTO_MEDIDA'], ['nota', 'NOTA_LEITURA_COLETOR'], ['prod', 'PRODUTIVIDADE'], ['cnt', 'CONTAGEM'], ['valSis', 'SERVICO VALIDO?'],
  ['ptsSis', 'PONTUACAO'], ['setor', 'SETOR'], ['novo', 'NOVO_COD'], ['cod', 'LEITURISTA'], ['cng', 'MATRICULA CNG'], ['nome', 'NOME']];
const ehNegociacao = (tipo, setor) => NORM(tipo) === 'NG' || NORM(setor).startsWith('NEGOCIA');   // Negociação vem de base própria
const DIC_CAMPOS = ['tipo', 'per', 'reg', 'sec', 'ag', 'chave', 'prod', 'setor', 'valSis'];
const MESES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
const mesNome = m => { const [a, b] = m.split('-'); return MESES[+b - 1] + '/' + a; };
const servCache = new Map();
const servKey = (uf, mes) => `serv|${uf}|${mes}`;
function dataISO(v) {
  if (typeof v === 'number' && isFinite(v)) return new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10);
  const s = S(v).trim(); let m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return `${m[1]}-${m[2]}-${m[3]}`;
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return null;
}
function compilarServico(uf, rows, nomeArq) {
  const hi = rows.findIndex(r => r && r.some(v => H(v) === 'NOVO_COD') && r.some(v => H(v) === 'TIPO'));
  if (hi < 0) throw new Error('Não encontrei as colunas da base de serviço (TIPO, NOVO_CÓD…). Use a base A1_Serviço.');
  const hdr = rows[hi].map(H), pos = {};
  const falta = COLS_SERV.filter(([k, l]) => { const i = hdr.indexOf(l); if (i >= 0) pos[k] = i; return i < 0; }).map(([, l]) => l);
  if (falta.length) throw new Error('Colunas não encontradas na base: ' + falta.join(', ') + '.');
  const meses = {}; let semData = 0, vazias = 0, neg = 0;
  const novoMes = mes => {
    const dic = {}, mapa = {}; DIC_CAMPOS.forEach(k => { dic[k] = []; mapa[k] = new Map(); });
    return {uf, mes, arquivo: nomeArq, data: hoje(), n: 0, dic, mapa, col: {dia: [], kind: [], cnt: [], ptsSis: [], ...Object.fromEntries(DIC_CAMPOS.map(k => [k, []]))}, ag: {}};
  };
  const id = (M, k, v) => { v = S(v); let i = M.mapa[k].get(v); if (i === undefined) { i = M.dic[k].length; M.dic[k].push(v); M.mapa[k].set(v, i); } return i; };
  for (let r = hi + 1; r < rows.length; r++) {
    const row = rows[r]; if (!row || !row.length) { vazias++; continue; }
    const g = k => row[pos[k]];
    if (!S(g('tipo')).trim() && !S(g('novo')).trim() && !S(g('agente')).trim()) { vazias++; continue; }
    if (ehNegociacao(g('tipo'), g('setor'))) neg++;          // guardada, mas não conta (base própria)
    const d = dataISO(g('data')); if (!d) { semData++; continue; }
    const mes = d.slice(0, 7), M = meses[mes] || (meses[mes] = novoMes(mes));
    const ag = S(g('novo')).trim() ? S(g('novo')) : S(g('agente'));
    const nota = S(g('nota')), ret = S(g('ret'));
    const kind = nota.trim() ? 1 : ret.trim() ? 2 : 0;
    const c = M.col;
    c.dia.push(+d.slice(8, 10)); c.kind.push(kind); c.cnt.push(Number(g('cnt')) || 0);
    c.ptsSis.push(isNum(g('ptsSis')) ? toNum(g('ptsSis')) : NaN);
    c.tipo.push(id(M, 'tipo', g('tipo'))); c.per.push(id(M, 'per', g('per'))); c.reg.push(id(M, 'reg', g('reg'))); c.sec.push(id(M, 'sec', g('sec')));
    c.ag.push(id(M, 'ag', ag)); c.chave.push(id(M, 'chave', kind === 1 ? nota : kind === 2 ? ret : ''));
    c.prod.push(id(M, 'prod', g('prod'))); c.setor.push(id(M, 'setor', g('setor'))); c.valSis.push(id(M, 'valSis', g('valSis')));
    if (!M.ag[ag]) M.ag[ag] = {nome: S(g('nome')), cng: S(g('cng')), cod: S(g('cod'))};
    M.n++;
  }
  Object.values(meses).forEach(M => {
    delete M.mapa;
    const c = M.col;
    M.col = {dia: Uint8Array.from(c.dia), kind: Uint8Array.from(c.kind), cnt: Float64Array.from(c.cnt), ptsSis: Float64Array.from(c.ptsSis),
      ...Object.fromEntries(DIC_CAMPOS.map(k => [k, Uint32Array.from(c[k])]))};
  });
  return {meses, semData, vazias, neg};
}

/* ---------- recálculo pelas Tabelas Base ---------- */
function mapasRegras(uf) {
  const c = state.criterios, U = NORM(uf);
  const A1 = new Map(c.A1.map(r => [NORM(r.sigla), NORM(r.valido)]));
  const A2 = new Map(c.A2.filter(r => NORM(r.uf) === U).map(r => [NORM(r.sigla), r.peso]));
  const A21 = new Map(c.A21.filter(r => NORM(r.uf) === U && isNum(r.peso)).map(r => [NORM(r.per) + '|' + NORM(r.sec), toNum(r.peso)]));
  const B1 = new Map(c.B1.map(r => [NORM(r.nota), NORM(r.valido)]));
  const B11 = new Map(c.B11.map(r => [NORM(r.retorno), NORM(r.prod)]));
  return {A1, A2, A21, B1, B11};
}
const codNota = t => NORM(S(t).split(' - ')[0]).slice(0, 4).trim() || NORM(t).slice(0, 3);
function calcularServico(M) {
  const R = mapasRegras(M.uf), d = M.dic, c = M.col, n = M.n;
  const tipoA1 = d.tipo.map(t => R.A1.get(NORM(t)));
  const regraChave = new Map();             // kind|chave → 'S' | 'N' | undefined
  const kindNome = ['', 'Nota', 'Retorno'];
  const pesoCache = new Map();
  const peso = (ti, pi, si) => {
    const k = ti + '|' + pi + '|' + si; if (pesoCache.has(k)) return pesoCache.get(k);
    const raw = R.A2.get(NORM(d.tipo[ti])); let p = null;
    if (raw !== undefined && S(raw).trim() === '**') { const pr = NORM(d.per[pi]); p = R.A21.get(pr + '|' + NORM(d.sec[si])); if (p === undefined) p = R.A21.get(pr + '|'); if (p === undefined) p = null; }
    else if (isNum(raw)) p = toNum(raw);
    pesoCache.set(k, p); return p;
  };
  const prodS = d.prod.map(p => NORM(p) === 'PRODUTIVO');
  const negT = d.tipo.map(t => NORM(t) === 'NG'), negS = d.setor.map(x => NORM(x).startsWith('NEGOCIA'));
  const sisV = d.valSis.map(v => { const x = NORM(v); return x === 'S' ? 1 : x === 'N' ? 0 : 2; });
  const val = new Uint8Array(n), pts = new Float64Array(n);
  const pend = new Map(), div = new Map(), semPeso = new Map(), ag = new Map();
  let tServ = 0, tVal = 0, tPend = 0, tPts = 0, tPtsSis = 0, servConc = 0, servComp = 0, sisFora = 0, sisForaServ = 0;
  for (let i = 0; i < n; i++) {
    const ti = c.tipo[i], kind = c.kind[i], ch = c.chave[i], cnt = c.cnt[i];
    if (negT[ti] || negS[c.setor[i]]) continue;
    let v, a1 = tipoA1[ti], motivo = null;
    if (a1 === undefined) { v = 2; motivo = ['Tipo', d.tipo[ti]]; }
    else if (a1 !== 'S') v = 0;
    else if (kind === 0) v = prodS[c.prod[i]] ? 1 : 0;
    else {
      const k = kind + '|' + ch; let r = regraChave.get(k);
      if (r === undefined && !regraChave.has(k)) { r = kind === 1 ? R.B1.get(codNota(d.chave[ch])) : R.B11.get(NORM(d.chave[ch])); regraChave.set(k, r); }
      if (r === undefined) { v = 2; motivo = [kindNome[kind], d.chave[ch]]; } else v = r === 'S' ? 1 : 0;
    }
    let p = 0;
    if (v === 1) { const w = peso(ti, c.per[i], c.sec[i]);
      if (w === null) { const k = d.tipo[ti] + '|' + d.per[c.per[i]] + '|' + d.sec[c.sec[i]]; const o = semPeso.get(k) || {tipo: d.tipo[ti], per: d.per[c.per[i]], sec: d.sec[c.sec[i]], servicos: 0}; o.servicos += cnt; semPeso.set(k, o); }
      else p = cnt * w; }
    val[i] = v; pts[i] = p;
    const sv = sisV[c.valSis[i]], ps = c.ptsSis[i];
    tServ += cnt;
    if (v === 2) { tPend += cnt; const k = motivo[0] + '|' + motivo[1]; const o = pend.get(k) || {kind: motivo[0], valor: motivo[1], tipos: new Set(), servicos: 0, linhas: 0, agentes: new Set()}; o.tipos.add(d.tipo[ti]); o.servicos += cnt; o.linhas++; o.agentes.add(c.ag[i]); pend.set(k, o); }
    else {
      if (v === 1) tVal += cnt;
      tPts += p; if (!isNaN(ps)) tPtsSis += ps;
      if (sv === 2) { sisFora++; sisForaServ += cnt; }
      else { servComp += cnt;
        const difV = sv !== v, difP = !isNaN(ps) && Math.abs(p - ps) > 0.005;
        if (!difV && !difP) servConc += cnt;
        else { const kn = kind ? kindNome[kind] : 'Sem nota/retorno', ch2 = kind ? d.chave[ch] : '(' + d.prod[c.prod[i]] + ')';
          const k = d.tipo[ti] + '|' + kn + '|' + ch2 + '|' + v + '|' + sv; const o = div.get(k) || {tipo: d.tipo[ti], origem: kn, chave: ch2, painel: v ? 's' : 'n', sistema: sv ? 's' : 'n', tipoDiv: difV ? 'Validade' : 'Pontos', servicos: 0, linhas: 0, pts: 0, ptsSis: 0, agentes: new Map()};
          o.servicos += cnt; o.linhas++; o.pts += p; o.ptsSis += isNaN(ps) ? 0 : ps; o.agentes.set(c.ag[i], (o.agentes.get(c.ag[i]) || 0) + cnt); div.set(k, o); }
      }
    }
    const ai = c.ag[i]; let A = ag.get(ai);
    if (!A) { A = {servicos: 0, validos: 0, pend: 0, pontos: 0, ptsSis: 0, dias: new Float64Array(32), setores: {}}; ag.set(ai, A); }
    A.servicos += cnt; if (v === 1) A.validos += cnt; if (v === 2) A.pend += cnt; A.pontos += p; if (!isNaN(ps)) A.ptsSis += ps; A.dias[c.dia[i]] += p;
    const st = d.setor[c.setor[i]]; A.setores[st] = (A.setores[st] || 0) + p;
  }
  const pesUF = new Map(state.pessoal[M.uf].rows.filter(r => S(r.tate).trim()).map(r => [S(r.tate).trim(), r]));
  const fora = []; d.ag.forEach((tt, ai) => { const t = S(tt).trim(), A = ag.get(ai) || {pontos: 0, servicos: 0}; if (!pesUF.has(t)) fora.push({tate: tt, ...(M.ag[tt] || {}), pontos: A.pontos, servicos: A.servicos}); });
  return {val, pts, pend: [...pend.values()].sort((a, b) => b.servicos - a.servicos), div: [...div.values()].sort((a, b) => b.servicos - a.servicos),
    semPeso: [...semPeso.values()], fora, ag, pesUF, tot: {tServ, tVal, tPend, tPts, tPtsSis, servConc, servComp, sisFora, sisForaServ}};
}
const issuesServ = R => ({crit: R.pend.length, alert: R.div.length + R.semPeso.length + R.fora.length, aten: R.sisFora ? 1 : 0});

/* ---------- carga, cache e índice ---------- */
async function getServ(uf, mes) {
  const k = servKey(uf, mes);
  if (!servCache.has(k)) servCache.set(k, await DB.get(k));
  return servCache.get(k);
}
function prepServico(uf, rows, nomeArq) {
  const C = compilarServico(uf, rows, nomeArq), mesesL = Object.keys(C.meses).sort();
  if (!mesesL.length) throw new Error('Nenhuma linha com data válida na base.');
  const res = mesesL.map(m => { const M = C.meses[m], R = calcularServico(M); return {M, R}; });
  // conferência de estado: agentes encontrados na d_Pessoal do outro estado
  const outro = uf === 'MA' ? 'PI' : 'MA', tOutro = new Set(state.pessoal[outro].rows.map(r => S(r.tate).trim()));
  let noOutro = 0, total = 0; res.forEach(({M}) => M.dic.ag.forEach(a => { total++; if (tOutro.has(S(a).trim())) noOutro++; }));
  return {tipo: 'serv', uf, nomeArq, res, semData: C.semData, neg: C.neg, noOutro, total};
}
function previaServico(p) {
  pendente = p;
  const linhas = p.res.map(({M, R}) => {
    const ex = (state.servIndex || []).find(x => x.uf === p.uf && x.mes === M.mes);
    const agN = M.dic.ag.length, agF = R.fora.length;
    return `<tr><td><b>${mesNome(M.mes)}</b>${ex ? `<br><span class="pill p-alert">substitui a carga de ${esc(ex.data)}</span>` : ''}</td><td class="num">${n0(M.n)}</td><td class="num">${n0(agN)}${agF ? `<br><span class="pill p-alert">${agF} fora da d_Pessoal</span>` : ''}</td><td class="num">${n0(R.tot.tServ)}</td><td class="num">${n0(Math.round(R.tot.tPts))}<br><span class="hint">sistema: ${n0(Math.round(R.tot.tPtsSis))}</span></td><td class="num">${R.pend.length ? `<span class="pill p-crit">${R.pend.length} valor(es) · ${n0(R.tot.tPend)} serv.</span>` : '0'}</td></tr>`;
  }).join('');
  const pesVazia = !state.pessoal[p.uf].rows.length;
  modal(`<h3>Carregar base de serviço ${p.uf} · prévia</h3><p class="hint">${esc(p.nomeArq)}</p>
    <div class="tbox" style="margin-top:10px"><table><thead><tr><th>Mês</th><th class="num">Linhas</th><th class="num">Agentes</th><th class="num">Serviços</th><th class="num">Pontos (painel)</th><th class="num">Fora da tabela</th></tr></thead><tbody>${linhas}</tbody></table></div>
    ${pesVazia ? `<div class="alerta al-warn">⚠ A d_Pessoal ${p.uf} ainda não foi carregada. Todos os agentes aparecerão como "fora da d_Pessoal".</div>` : ''}
    ${p.noOutro > p.total / 2 ? `<div class="alerta al-crit">⚠ ${n0(p.noOutro)} de ${n0(p.total)} agentes estão na d_Pessoal do ${p.uf === 'MA' ? 'PI' : 'MA'}. Confira se escolheu o estado certo.</div>` : ''}
    ${p.semData ? `<div class="alerta al-warn">${n0(p.semData)} linha(s) sem data válida serão ignoradas.</div>` : ''}
    ${p.neg ? `<div class="alerta al-info">${n0(p.neg)} linha(s) de Negociação (NG) não contam em pontos e alertas. Os agentes continuam na base. A Negociação virá de base própria.</div>` : ''}
    ${(() => { const sai = mesesQueSaem(p.uf, p.res.map(x => x.M.mes)); return sai.length ? `<div class="alerta al-warn">Limite de ${SERV_MESES} meses: ${sai.map(mesNome).join(', ')} do ${p.uf} será retirado. O resumo fica no histórico.</div>` : ''; })()}
    <p class="hint">A carga substitui só o(s) mês(es) do arquivo. Ficam guardados os ${SERV_MESES} últimos meses de cada estado.</p>
    <div class="btn-row"><button class="btn btn-s" data-act="fechar">Cancelar</button><button class="btn btn-p" data-act="confirmarServ">Confirmar carga</button></div>`);
}
async function confirmarServ() {
  const p = pendente; if (!p) return;
  loading(true, 'Gravando…');
  try {
    state.servIndex = state.servIndex || [];
    for (const {M, R} of p.res) {
      await DB.set(servKey(p.uf, M.mes), M); servCache.set(servKey(p.uf, M.mes), M);
      state.servIndex = state.servIndex.filter(x => !(x.uf === p.uf && x.mes === M.mes));
      state.servIndex.push({uf: p.uf, mes: M.mes, arquivo: M.arquivo, data: M.data, linhas: M.n, servicos: R.tot.tServ, agentes: M.dic.ag.length});
      registrarServ(M, R);
      ui.serv = {uf: p.uf, mes: M.mes};
    }
    const sairam = await podarMeses(p.uf);
    loading(true, 'Publicando resultados…');
    for (const {M} of p.res) await publicar(p.uf, M.mes, true);
    auditar('carga da base de serviço', {uf: p.uf, meses: p.res.map(x => x.M.mes), arquivo: p.nomeArq, saiu: sairam});
    fechar(); ui.sel = null; salvar(); render(); toast('Base de serviço carregada e publicada' + (sairam.length ? ` · saiu ${sairam.map(mesNome).join(', ')} (limite de ${SERV_MESES} meses)` : ''));
  } catch (e) { toast('Não foi possível gravar no navegador: ' + e.message, true); }
  finally { loading(false); }
}
async function removerMes(uf, mes) {
  if (!confirm(`Remover a base de serviço ${uf} de ${mesNome(mes)}?`)) return;
  await DB.del(servKey(uf, mes)); servCache.delete(servKey(uf, mes)); await despublicar(uf, mes); auditar('removeu base de serviço', {uf, mes});
  state.servIndex = (state.servIndex || []).filter(x => !(x.uf === uf && x.mes === mes));
  (state.hist || []).forEach(x => { if (x.tab === 'serv' && x.uf === uf && x.mes === mes && x.sit === 'Ativa') x.sit = 'Removida'; });
  if (ui.serv && ui.serv.uf === uf && ui.serv.mes === mes) ui.serv = null;
  salvar(); render();
}

/* ---------- decisão do operador ---------- */
function decidir(kind, valor, sn) {
  const marca = 'Decisão do operador · ' + hoje(), c = state.criterios;
  if (kind === 'Nota') { const code = S(valor).split(' - ')[0].trim(); c.B1.push({nota: code, desc: S(valor).split(' - ').slice(1).join(' - ').replace(/\.$/, ''), situacao: '', valido: sn, letra: code.slice(0, 1), juncao: S(valor), _novo: true, origem: marca}); }
  else if (kind === 'Retorno') c.B11.push({retorno: S(valor), prod: sn, _novo: true, origem: marca});
  else c.A1.push({sigla: S(valor), tipo: '', setor: '', valido: sn.toUpperCase(), _novo: true, origem: marca});
  auditar('decisão do operador', {kind, valor, decisao: sn}); marcarEdicao('cri'); salvar(); render(); toast(`${kind} "${S(valor).slice(0, 40)}" incluída como "${sn}". Já recalculado.`);
}

/* ---------- tela Importar dados ---------- */
function vImportar() {
  const idx = (state.servIndex || []).slice().sort((a, b) => b.mes.localeCompare(a.mes));
  if (!ui.serv && idx.length) ui.serv = {uf: idx[0].uf, mes: idx[0].mes};
  const bloco = uf => {
    const ms = idx.filter(x => x.uf === uf);
    return `<div class="gbox"><div class="bar" style="margin-bottom:6px"><b>Base de serviço ${uf}</b><button class="btn btn-vd btn-sm" data-act="carregar" data-tipo="serv${uf}">Carregar base ${uf}</button></div>
      ${ms.length ? `<div class="row">${ms.map(x => `<button class="chip ${ui.serv && ui.serv.uf === uf && ui.serv.mes === x.mes ? 'on' : ''}" data-act="servSel" data-uf="${uf}" data-mes="${x.mes}">${mesNome(x.mes)}</button>`).join('')}</div>
        <p class="hint" style="margin-top:6px">${ms.map(x => `${mesNome(x.mes)}: ${n0(x.linhas)} linhas · ${n0(x.agentes)} agentes · carregada em ${esc(x.data)}`).join('<br>')}</p>` : '<p class="hint">Nenhum mês carregado.</p>'}</div>`;
  };
  let det = '<div class="msg-apuracao">Carregue a base A1_Serviço do MA ou do PI para ver o recálculo e os alertas.</div>';
  if (ui.serv) {
    const M = servCache.get(servKey(ui.serv.uf, ui.serv.mes));
    if (M === undefined) { getServ(ui.serv.uf, ui.serv.mes).then(() => render()); det = '<div class="msg-apuracao">Carregando…</div>'; }
    else if (!M) { ui.serv = null; det = ''; }
    else det = vServDetalhe(M);
  }
  return `<div class="grid3" style="grid-template-columns:repeat(2,minmax(0,1fr))">${bloco('MA')}${bloco('PI')}</div>${det}
  ${vHistorico()}
  ${ehAdmin() ? `  <div class="sec" style="margin-top:1rem">Backup</div>
  <div class="gbox"><p class="hint">Baixa uma cópia dos dados em .json (fora do Supabase). "Importar backup" envia os dados de um arquivo para o painel publicado e publica os resultados. <b>Contém nomes e matrículas: não compartilhe.</b><br>"Backup das Tabelas Base" é pequeno. "Backup completo" leva também as bases de serviço guardadas (arquivo maior).</p>
    <div class="row" style="margin-top:10px"><button class="btn btn-s" data-act="bkpExp">Backup das Tabelas Base</button><button class="btn btn-vd" data-act="bkpFull">Backup completo</button><button class="btn btn-s" data-act="bkpImp">Importar backup</button></div></div>` : ''}`;
}
function vServDetalhe(M) {
  const R = calcularServico(M), T = R.tot, k = 'serv';
  const conc = T.servComp ? T.servConc / T.servComp : 1;
  const card = (n, rot, num, desc) => `<button class="pc ${n}${ui.sel && ui.sel.k === k && ui.sel.n === n ? ' sel' : ''}" data-act="selPend" data-k="${k}" data-n="${n}"><div class="t">${rot}</div><div class="n">${num}</div><div class="d">${desc}</div></button>`;
  let html = `<div class="bar"><span class="sec" style="margin:0">Base de serviço ${M.uf} · ${mesNome(M.mes)} · ${esc(M.arquivo)}</span>
    <span class="row"><button class="btn btn-s btn-sm" data-act="extrairAg">Extrair resultado por agente</button><button class="btn btn-s btn-sm" data-act="extrairDiv">Extrair divergências</button><button class="btn btn-s btn-sm" data-act="servDel" data-uf="${M.uf}" data-mes="${M.mes}">Remover mês</button></span></div>
  <div class="pend">
    ${card('crit', 'CRÍTICO', R.pend.length, `Fora da tabela · ${n0(T.tPend)} serviços sem regra no recálculo`)}
    ${card('alert', 'ALERTA', R.div.length + R.semPeso.length + R.fora.length, `${R.div.length} divergência(s) com o sistema · ${R.fora.length} agente(s) fora da d_Pessoal${R.semPeso.length ? ` · ${R.semPeso.length} sem peso` : ''}`)}
    ${card('aten', 'ATENÇÃO', T.sisFora, '"Serviço válido?" fora de s/n na base')}
    <div class="pc ok" style="cursor:default"><div class="t">RESUMO</div><div class="n">${(conc * 100).toLocaleString('pt-BR', {maximumFractionDigits: 1})}%</div><div class="d">dos serviços iguais ao sistema · ${n0(Math.round(T.tPts))} pontos</div></div>
  </div>`;
  if (ui.sel && ui.sel.k === k) {
    if (ui.sel.n === 'alert') {
      html += `<div class="lista">${R.div.length ? `<div class="sec">Divergências com o sistema (a tabela manda)</div><div class="tbox"><table><thead><tr><th>Tipo</th><th>Origem</th><th>Nota / retorno</th><th>Divergência</th><th>Painel</th><th>Sistema</th><th class="num">Serviços</th><th class="num">Pontos painel</th><th class="num">Pontos sistema</th></tr></thead><tbody>${R.div.slice(0, 200).map(x => `<tr><td>${esc(x.tipo)}</td><td>${x.origem}</td><td class="wrap">${esc(x.chave)}</td><td>${x.tipoDiv}</td><td>${x.painel}</td><td>${x.sistema}</td><td class="num">${n0(x.servicos)}</td><td class="num">${n0(Math.round(x.pts * 10) / 10)}</td><td class="num">${n0(Math.round(x.ptsSis * 10) / 10)}</td></tr>`).join('')}</tbody></table></div>${R.div.length > 200 ? `<p class="hint">Mostrando 200 de ${R.div.length}. Use "Extrair divergências".</p>` : ''}` : ''}
      ${R.fora.length ? `<div class="sec">Agentes da base que não estão na d_Pessoal ${M.uf}</div><div class="tbox"><table><thead><tr><th>NOVO_CÓD</th><th>Nome (na base)</th><th>Mat. CNG</th><th class="num">Serviços</th><th class="num">Pontos</th></tr></thead><tbody>${R.fora.map(x => `<tr><td>${esc(x.tate)}</td><td>${esc(x.nome)}</td><td>${esc(x.cng)}</td><td class="num">${n0(x.servicos)}</td><td class="num">${n0(Math.round(x.pontos))}</td></tr>`).join('')}</tbody></table></div>` : ''}
      ${R.semPeso.length ? `<div class="sec">Serviços válidos sem peso na A2/A2.1</div><div class="tbox"><table><thead><tr><th>Tipo</th><th>Perímetro</th><th>Seccional</th><th class="num">Serviços</th></tr></thead><tbody>${R.semPeso.map(x => `<tr><td>${esc(x.tipo)}</td><td>${esc(x.per)}</td><td>${esc(x.sec)}</td><td class="num">${n0(x.servicos)}</td></tr>`).join('')}</tbody></table></div>` : ''}
      ${!R.div.length && !R.fora.length && !R.semPeso.length ? '<div class="alerta al-ok">Nenhum alerta.</div>' : ''}</div>`;
    }
    if (ui.sel.n === 'aten') html += `<div class="lista">${T.sisFora ? `<div class="alerta al-info">${n0(T.sisFora)} linha(s) (${n0(T.sisForaServ)} serviços) com "Serviço válido?" diferente de s/n na base: ${M.dic.valSis.filter(v => !['S', 'N'].includes(NORM(v))).map(v => `"${esc(v)}"`).join(', ')}. O painel calcula normalmente; só não dá para comparar com o sistema.</div>` : '<div class="alerta al-ok">Nenhuma pendência neste nível.</div>'}</div>`;
  }
  html += R.pend.length ? `<div class="sec">Decisão do operador · ALERTA CRÍTICO ${fx('Regra', 'Nota, retorno ou tipo que não existe nas Tabelas Base. Fica fora do recálculo até o operador decidir (os pontos oficiais são os da planilha). A decisão entra na tabela de Critérios e Pesos (marcada como incluída pelo painel) e vale para as próximas cargas.')}</div>
    <div class="tbox"><table><thead><tr><th>Origem</th><th>Valor na base</th><th>Tipo(s)</th><th class="num">Serviços</th><th class="num">Agentes</th><th>Decisão</th></tr></thead><tbody>
    ${R.pend.map(x => `<tr class="r-crit"><td>${x.kind}</td><td class="wrap">${esc(x.valor)}</td><td>${esc([...x.tipos].join(', '))}</td><td class="num">${n0(x.servicos)}</td><td class="num">${n0(x.agentes.size)}</td><td><button class="btn btn-vd btn-sm" data-act="decidir" data-kind="${x.kind}" data-valor="${esc(x.valor)}" data-sn="s">Conta</button> <button class="btn btn-s btn-sm" data-act="decidir" data-kind="${x.kind}" data-valor="${esc(x.valor)}" data-sn="n">Não conta</button></td></tr>`).join('')}
    </tbody></table></div>` : '<div class="alerta al-ok">Nenhum serviço aguardando decisão do operador.</div>';
  return html;
}

/* ---------- extrações da base de serviço ---------- */
function linhasAgentes(M, R) {
  const d = M.dic; const out = [];
  R.ag.forEach((A, ai) => {
    const tate = d.ag[ai], p = R.pesUF.get(S(tate).trim()), {faixa} = faixaDe(M.uf, A.ptsSis);
    const prod = faixa ? Math.round(A.ptsSis * toNum(faixa.fator) * 100) / 100 : 0;
    out.push([M.uf, mesNome(M.mes), tate, p ? p.nome : (M.ag[tate] || {}).nome || '', p ? p.funcao : '(fora da d_Pessoal)', p ? p.regional : '', p ? p.status : '',
      A.servicos, A.validos, A.pend, Math.round(A.pontos * 100) / 100, Math.round(A.ptsSis * 100) / 100, faixa ? faixa.faixa : 'Sem faixa', faixa ? toNum(faixa.fator) : 0, prod,
      p && ehLeiturista(p.funcao) ? 'Sim' : 'Não', p && ehLeiturista(p.funcao) ? 'Aguardando dados (CNL, refaturamento, reclamação)' : '—']);
  });
  return out.sort((a, b) => b[11] - a[11]);
}
async function extrairAg() {
  const M = await getServ(ui.serv.uf, ui.serv.mes), R = calcularServico(M);
  XLSX.write([{name: 'Resultado por agente', bold: [0], widths: [5, 9, 13, 38, 32, 14, 12, 10, 10, 10, 12, 12, 10, 8, 14, 10, 40],
    rows: [['UF', 'Mês', 'Matrícula TATE', 'Nome', 'Função', 'Regional', 'Status', 'Serviços', 'Válidos', 'Aguardando decisão', 'Pontos (recalculado)', 'Pontos (planilha)', 'Faixa', 'Fator K (R$)', 'Produtividade (R$)', 'Leiturista', 'Bônus Cenira'], ...linhasAgentes(M, R)]}],
    `Resultado_agentes_${M.uf}_${M.mes}.xlsx`);
}
async function extrairDiv() {
  const M = await getServ(ui.serv.uf, ui.serv.mes), R = calcularServico(M);
  XLSX.write([{name: 'Divergências', bold: [0], widths: [18, 16, 50, 11, 8, 8, 10, 14, 14],
    rows: [['Tipo', 'Origem', 'Nota / retorno', 'Divergência', 'Painel', 'Sistema', 'Serviços', 'Pontos painel', 'Pontos sistema'], ...R.div.map(x => [x.tipo, x.origem, x.chave, x.tipoDiv, x.painel, x.sistema, x.servicos, Math.round(x.pts * 100) / 100, Math.round(x.ptsSis * 100) / 100])]},
    {name: 'Fora da tabela', bold: [0], widths: [10, 50, 20, 10, 10], rows: [['Origem', 'Valor', 'Tipos', 'Serviços', 'Agentes'], ...R.pend.map(x => [x.kind, x.valor, [...x.tipos].join(', '), x.servicos, x.agentes.size])]},
    {name: 'Fora da d_Pessoal', bold: [0], widths: [14, 40, 12, 10, 10], rows: [['NOVO_CÓD', 'Nome (base)', 'Mat. CNG', 'Serviços', 'Pontos'], ...R.fora.map(x => [x.tate, x.nome, x.cng, x.servicos, Math.round(x.pontos * 100) / 100])]}],
    `Divergencias_${M.uf}_${M.mes}.xlsx`);
}

/* =====================================================================
   FASE 3 — PAINEL PRINCIPAL
   Pontos oficiais = planilha (Pontuação com "Serviço válido?" = s).
   O recálculo pelas Tabelas Base continua e vira ALERTA quando diverge.
   ===================================================================== */
const DIAS_MES = 21.5;
let verCalc = 0;                       // muda a cada salvar(): invalida o cache
ui.pp = {uf: 'MA', mes: '', reg: '', fn: '', setor: '', rk: 'geral', q: '', ord: 'total', pg: 0};
const SETORES = ['Leitura', 'Cobrança e Negociação', 'Outros'];
const SETOR_GRUPO = s => { const n = NORM(s); return n.startsWith('LEITURA') ? 'Leitura' : (n.startsWith('NEG') || n.includes('COBRAN')) ? 'Cobrança e Negociação' : 'Outros'; };
const bucketServ = s => { const n = NORM(s); return n.startsWith('LEIT') ? 'L' : n.startsWith('COBR') ? 'C' : n.startsWith('NEG') ? 'N' : 'O'; };
const BUCKETS = [['CU', 'Cobrança · Urbano'], ['CR', 'Cobrança · Rural'], ['LU', 'Leitura · Urbano'], ['LR', 'Leitura · Rural'], ['N', 'Negociação'], ['O', 'Outro setor']];
const r6 = v => Math.round(v * 1e6) / 1e6;
const n1 = v => (Number(v) || 0).toLocaleString('pt-BR', {maximumFractionDigits: 1});
const dataBR = (mes, dia) => `${String(dia).padStart(2, '0')}/${mes.slice(5, 7)}/${mes.slice(0, 4)}`;
const cadIncompleto = p => p && [p.regional, p.seccional, p.funcao, p.setor].some(v => !S(v).trim() || SEM_INFO(v));

function diasTrabCalc(M) {               // dias trabalhados = último dia da base ÷ dias do mês × 21,5
  const [a, m] = M.mes.split('-').map(Number), noMes = new Date(a, m, 0).getDate();
  return Math.round(ultimoDia(M) / noMes * DIAS_MES * 100) / 100;
}
function ultimoDia(M) { let m = 0; for (const x of M.col.dia) if (x > m) m = x; return m; }

/* ---------- bônus e desconto (fontes ainda não carregadas) ---------- */
function dadosBonus(uf, mes, tate) { return null; }          // virá das tabelas de CNL, refaturamento e reclamação (item 34)
function dadosDesconto(uf, mes, tate) { return null; }       // virá da planilha base de descontos (item 60)
function avaliarBonus(uf, p, faixa, dados) {
  if (!p || !ehLeiturista(p.funcao)) return {aplica: false, pend: false, pct: 0};
  if (!dados) return {aplica: true, pend: true, pct: 0};
  const b = state.bonus, reg = REG_ALIAS(p.regional);
  const m1 = b.D1.find(r => r.uf === uf && REG_ALIAS(r.chave) === reg);
  const lim = d => faixa ? b[d].find(r => r.uf === uf && S(r.chave) === S(faixa.faixa)) : null;
  const d1 = m1 && isNum(dados.cnlPct) ? dados.cnlPct <= toNum(m1.valor) : null;
  const l2 = lim('D2'), l3 = lim('D3');
  const d2 = l2 && isNum(dados.refat) ? toNum(dados.refat) <= toNum(l2.valor) : null;
  const d3 = l3 && isNum(dados.rec) ? toNum(dados.rec) <= toNum(l3.valor) : null;
  const pct = (d1 ? parseBonus(m1.bonus) || 0 : 0) + (d2 ? parseBonus(l2.bonus) || 0 : 0) + (d3 ? parseBonus(l3.bonus) || 0 : 0);
  return {aplica: true, pend: false, d1, d2, d3, meta1: m1 ? toNum(m1.valor) : null, pct, dados};
}

/* ---------- apuração do mês por estado ---------- */
function apurar(M) {
  const R = calcularServico(M), d = M.dic, c = M.col, n = M.n;
  const sisS = d.valSis.map(v => NORM(v) === 'S'), bk = d.setor.map(bucketServ), perU = d.per.map(p => NORM(p) === 'U'), ngT = d.tipo.map(t => NORM(t) === 'NG');
  const ag = new Map();
  for (let i = 0; i < n; i++) {
    const ai = c.ag[i]; let A = ag.get(ai);
    if (!A) { A = {pts: 0, serv: 0, b: Object.fromEntries(BUCKETS.map(([k]) => [k, [0, 0]])), dias: new Float64Array(32)}; ag.set(ai, A); }
    if (ngT[c.tipo[i]] || bk[c.setor[i]] === 'N') continue;     // Negociação: agente fica, serviço não conta
    if (!sisS[c.valSis[i]]) continue;
    const ps = c.ptsSis[i], p = isNaN(ps) ? 0 : ps, cnt = c.cnt[i], b = bk[c.setor[i]];
    const k = b === 'N' || b === 'O' ? b : b + (perU[c.per[i]] ? 'U' : 'R');
    A.b[k][0] += p; A.b[k][1] += cnt; A.pts += p; A.serv += cnt; A.dias[c.dia[i]] += p;
  }
  const diasCalc = diasTrabCalc(M), dk = M.uf + '|' + M.mes;
  const dias = state.dias && isNum(state.dias[dk]) ? toNum(state.dias[dk]) : diasCalc;
  const rows = [];
  ag.forEach((A, ai) => {
    const tate = d.ag[ai], p = R.pesUF.get(S(tate).trim()) || null, base = M.ag[tate] || {}, RA = R.ag.get(ai);
    const {faixa, prox} = faixaDe(M.uf, A.pts), prod = faixa ? A.pts * toNum(faixa.fator) : 0;
    const desc = dadosDesconto(M.uf, M.mes, tate), dPct = desc && isNum(desc.pct) ? toNum(desc.pct) : null;
    const dR = prod * (dPct || 0), saldo = prod - dR;
    const bon = avaliarBonus(M.uf, p, faixa, dadosBonus(M.uf, M.mes, tate)), bR = saldo * bon.pct;
    const ptsProj = dias > 0 ? Math.max(A.pts, A.pts / dias * DIAS_MES) : A.pts, fp = faixaDe(M.uf, ptsProj).faixa;
    const prodProj = fp ? ptsProj * toNum(fp.fator) : 0;
    const recalc = RA ? RA.pontos : 0;
    rows.push({uf: M.uf, mes: M.mes, tate, cod: p ? p.cod : base.cod, nome: p ? p.nome : base.nome, cng: p ? p.cng : base.cng,
      funcao: p ? S(p.funcao) : '(fora da d_Pessoal)', regional: p ? S(p.regional) : '(fora da d_Pessoal)', seccional: p ? S(p.seccional) : '(fora da d_Pessoal)',
      setorCad: p ? S(p.setor) : '', grupo: p ? SETOR_GRUPO(p.setor) : 'Outros', status: p ? S(p.status) : '', p, fora: !p, leit: !!(p && ehLeiturista(p.funcao)),
      pts: A.pts, serv: A.serv, b: A.b, porDia: A.dias, recalc, pend: RA ? RA.pend : 0, div: Math.abs(recalc - A.pts) > 0.005,
      faixa, prox, falta: prox ? toNum(prox.qtd) - A.pts : 0, prod, dPct, dR, saldo, bon, bR, total: saldo + bR,
      ptsProj, fxProj: fp, totalProj: prodProj * (1 - (dPct || 0)) * (1 + bon.pct)});
  });
  return {M, R, rows, diasCalc, dias, ultimo: ultimoDia(M)};
}
const apMemo = new Map();
function apurarUF(M) {                           // memo por estado+mês (até 2 estados ao mesmo tempo)
  const key = `${M.uf}|${M.mes}|${verCalc}`, hit = apMemo.get(M.uf);
  if (hit && hit.key === key) return hit.res;
  const res = apurar(M); apMemo.set(M.uf, {key, res}); return res;
}

/* ---------- tela ---------- */
function contexto() {
  const P = ui.pp, idx = state.servIndex || [];
  const ufs = P.uf === 'AMBOS' ? ['MA', 'PI'] : [P.uf];
  const meses = [...new Set(idx.filter(x => ufs.includes(x.uf)).map(x => x.mes))].sort().reverse();
  if (!meses.includes(P.mes)) P.mes = meses[0] || '';
  const carregados = ufs.filter(u => idx.some(x => x.uf === u && x.mes === P.mes));
  return {P, ufs, meses, carregados};
}
function filtrar(rows) {
  const P = ui.pp;
  return rows.filter(r => (!P.reg || r.uf + '|' + r.regional === P.reg) && (!P.fn || r.funcao === P.fn) && (!P.setor || r.grupo === P.setor));
}
function vPainel() {
  const {P, meses, carregados} = contexto();
  const ufChip = (v, l) => `<button class="chip ${P.uf === v ? 'on' : ''}" data-act="ppUf" data-v="${v}">${l}</button>`;
  let topo = `<div class="bar"><span class="row">${EU && EU.papel === 'gestor' ? ufChip(EU.uf, EU.uf) : ufChip('MA', 'MA') + ufChip('PI', 'PI') + ufChip('AMBOS', 'MA + PI')}
    ${meses.length ? `<select data-act-change="pp" data-f="mes">${meses.map(m => `<option value="${m}" ${m === P.mes ? 'selected' : ''}>${mesNome(m)}</option>`).join('')}</select>` : ''}</span>`;
  if (!carregados.length) return topo + `</div><div class="msg-apuracao">${podeEditar() ? `Nenhuma base de serviço carregada para ${P.uf === 'AMBOS' ? 'MA e PI' : P.uf}. Use "Importar dados".` : 'Ainda não há resultados publicados.'}</div>` + (podeEditar() ? vSituacao() : '');
  const aps = obterAps(carregados, P.mes);
  if (!aps) return topo + '</div><div class="msg-apuracao">Carregando…</div>';
  const todos = aps.flatMap(a => a.rows), rows = filtrar(todos);
  const regs = [...new Set(todos.map(r => r.uf + '|' + r.regional))].sort(), fns = [...new Set(todos.map(r => r.funcao))].sort();
  if (P.reg && !regs.includes(P.reg)) P.reg = '';
  if (P.fn && !fns.includes(P.fn)) P.fn = '';
  topo += `<span class="row">
    <select data-act-change="pp" data-f="reg"><option value="">Regional: todas</option>${regs.map(r => `<option value="${esc(r)}" ${r === P.reg ? 'selected' : ''}>${esc(r.replace('|', ' · '))}</option>`).join('')}</select>
    <select data-act-change="pp" data-f="fn"><option value="">Função: todas</option>${fns.map(f => `<option value="${esc(f)}" ${f === P.fn ? 'selected' : ''}>${esc(f)}</option>`).join('')}</select>
    <select data-act-change="pp" data-f="setor"><option value="">Setor: todos</option>${SETORES.map(s => `<option ${s === P.setor ? 'selected' : ''}>${s}</option>`).join('')}</select></span></div>`;
  const semMes = (P.uf === 'AMBOS' ? ['MA', 'PI'] : []).filter(u => !carregados.includes(u));
  if (semMes.length) topo += `<div class="alerta al-warn">A base de ${semMes.join(', ')} de ${mesNome(P.mes)} não foi carregada. Os números mostram só ${carregados.join(', ')}.</div>`;
  return topo + barraPub(carregados, P.mes) + vCards(rows, aps) + vMiniPP(rows, aps) + vFaixasDist(rows) + vRankings(rows) + (podeEditar() ? vSituacao() : '');
}

function somaRows(rows) {
  const s = {ag: rows.length, comFaixa: 0, pts: 0, serv: 0, prod: 0, dR: 0, bR: 0, total: 0, proj: 0, ptsProj: 0, leitPend: 0, div: 0};
  rows.forEach(r => { if (r.faixa) s.comFaixa++; s.pts += r.pts; s.serv += r.serv; s.prod += r.prod; s.dR += r.dR; s.bR += r.bR; s.total += r.total; s.proj += r.totalProj; s.ptsProj += r.ptsProj; if (r.leit && r.bon.pend) s.leitPend++; if (r.div) s.div++; });
  return s;
}
function vCards(rows, aps) {
  const s = somaRows(rows), semDesc = rows.some(r => r.dPct === null);
  const card = (cls, rot, val, sub, f) => `<div class="card ${cls}"><div class="cl">${rot} ${f || ''}</div><div class="cv">${val}</div><div class="cs">${sub}</div></div>`;
  const dias = aps.map(a => {
    const k = a.M.uf + '|' + a.M.mes, man = state.dias && isNum(state.dias[k]);
    if (!podeEditar()) return `<span class="dias">${a.M.uf}: <b>${n1(a.dias)}</b> de ${n1(DIAS_MES)}</span>`;
    return `<label class="dias">${a.M.uf} <input type="number" min="0" max="21.5" step="0.01" data-act-change="dias" data-k="${k}" value="${a.dias}" class="${man ? 'ed' : ''}" style="width:62px"> de ${n1(DIAS_MES)}${man ? ` <button class="lnk" data-act="diasReset" data-k="${k}">voltar ao calculado (${n1(a.diasCalc)})</button>` : ''}</label>`;
  }).join('');
  return `<div class="cards">
    ${card('vd', 'Valor total', brl(s.total), 'Produtividade − desconto + bônus', fx('Fórmula', 'Saldo = Produtividade − Desconto.<br>Bônus = Saldo × bônus alcançados.<br>Valor total = Saldo + Bônus.'))}
    ${card('', 'Valor produtividade', brl(s.prod), `${n0(Math.round(s.pts))} pontos da planilha`, fx('Fórmula', 'Pontos da planilha (Pontuação dos serviços válidos) × Fator K da faixa do agente.'))}
    ${card('az', 'Valor bônus', brl(s.bR), s.leitPend ? `${n0(s.leitPend)} Leiturista(s) aguardando dados de CNL, refaturamento e reclamação` : 'Bônus Cenira dos Leituristas')}
    ${card('am', 'Valor desconto', brl(s.dR), semDesc ? 'Aguardando a planilha base de descontos' : 'Desconto sobre a produtividade')}
  </div>
  <div class="cards">
    ${card('cz', 'Agentes', n0(s.ag), `${n0(s.comFaixa)} com faixa (${s.ag ? Math.round(s.comFaixa / s.ag * 100) : 0}%)`)}
    ${card('cz', 'Pontos por agente', n0(Math.round(s.ag ? s.pts / s.ag : 0)), `${n0(Math.round(s.serv))} serviços válidos`)}
    ${card('cz', 'Projeção do mês', brl(s.proj), `${n0(Math.round(s.ptsProj))} pontos projetados`, fx('Fórmula', `Pontos projetados = pontos até hoje ÷ dias úteis trabalhados × ${n1(DIAS_MES)}.<br>Com eles o painel acha a faixa e o valor projetado.`))}
    <div class="card cz"><div class="cl">Dias úteis trabalhados ${fx('Regra', `Mês com ${n1(DIAS_MES)} dias úteis fixos.<br>Dias trabalhados = último dia da base ÷ dias do mês × ${n1(DIAS_MES)}.<br>Pode corrigir na mão.`)}</div><div class="cs" style="font-size:12px;color:var(--pt)">${dias}</div></div>
  </div>`;
}
function vMiniPP(rows, aps) {
  const k = 'pp', sel = ui.sel && ui.sel.k === k ? ui.sel.n : null;
  const pend = aps.flatMap(a => a.R.pend.map(x => ({...x, uf: a.M.uf})));
  const alert = rows.filter(r => r.div || r.fora), aten = rows.filter(r => cadIncompleto(r.p) || r.b.O[0] > 0);
  const stat = rows.filter(r => r.p && NORM(r.status) !== 'ATIVO'), stC = {};
  stat.forEach(r => { const s = S(r.status).trim() || '(vazio)'; stC[s] = (stC[s] || 0) + 1; });
  const card = (n, rot, num, desc) => `<button class="pc ${n}${sel === n ? ' sel' : ''}" data-act="selPend" data-k="${k}" data-n="${n}"><div class="t">${rot}</div><div class="n">${n0(num)}</div><div class="d">${desc}</div></button>`;
  let html = `<div class="pend">
    ${card('crit', 'CRÍTICO', pend.length, 'Nota ou retorno fora da tabela (recálculo)')}
    ${card('alert', 'ALERTA', alert.length, `${rows.filter(r => r.div).length} com pontos diferentes do recálculo · ${rows.filter(r => r.fora).length} fora da d_Pessoal`)}
    ${card('aten', 'ATENÇÃO', aten.length, 'Cadastro incompleto ou setor desconhecido')}
    ${card('info', 'STATUS', stat.length, Object.entries(stC).sort((a, b) => b[1] - a[1]).slice(0, 3).map(([s, q]) => `${esc(s)} ${q}`).join(' · ') || 'Todos ativos')}
  </div>${podeEditar() ? '<p class="hint" style="margin:-2px 0 10px"><button class="lnk" data-view="erros">Ver todas as pendências em Erros e alertas</button></p>' : ''}`;
  const tab = (head, body) => `<div class="lista"><div class="tbox"><table><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table></div></div>`;
  if (sel === 'crit') html += pend.length ? tab('<th>UF</th><th>Origem</th><th>Valor na base</th><th>Tipo(s)</th><th class="num">Serviços</th><th></th>',
    pend.map(x => `<tr class="r-crit"><td>${x.uf}</td><td>${x.kind}</td><td class="wrap">${esc(x.valor)}</td><td>${esc([...x.tipos].join(', '))}</td><td class="num">${n0(x.servicos)}</td><td>${podeEditar() ? `<button class="lnk" data-act="servSel" data-uf="${x.uf}" data-mes="${ui.pp.mes}" data-ir="1">Decidir em Importar dados</button>` : ''}</td></tr>`).join('')) : '<div class="alerta al-ok">Nenhum valor fora da tabela.</div>';
  if (sel === 'alert') html += alert.length ? tab('<th>UF</th><th>Matrícula TATE</th><th>Nome</th><th>Motivo</th><th class="num">Pontos planilha</th><th class="num">Pontos recalculados</th><th class="num">Diferença</th>',
    alert.sort((a, b) => Math.abs(b.recalc - b.pts) - Math.abs(a.recalc - a.pts)).slice(0, 300).map(r => `<tr class="r-alert" data-act="agDet" data-uf="${r.uf}" data-tate="${esc(r.tate)}" style="cursor:pointer"><td>${r.uf}</td><td>${esc(r.tate)}</td><td>${esc(r.nome)}</td><td>${[r.div ? 'Pontos diferentes do recálculo' : '', r.fora ? 'Fora da d_Pessoal' : ''].filter(Boolean).join(' · ')}</td><td class="num">${n1(r.pts)}</td><td class="num">${n1(r.recalc)}</td><td class="num">${n1(r.recalc - r.pts)}</td></tr>`).join('')) : '<div class="alerta al-ok">Nenhum alerta.</div>';
  if (sel === 'aten') html += aten.length ? tab('<th>UF</th><th>Matrícula TATE</th><th>Nome</th><th>Motivo</th>',
    aten.slice(0, 300).map(r => `<tr class="r-aten"><td>${r.uf}</td><td>${esc(r.tate)}</td><td>${esc(r.nome)}</td><td>${[cadIncompleto(r.p) ? 'Cadastro incompleto na d_Pessoal (regional, seccional, função ou setor)' : '', r.b.O[0] > 0 ? `${n1(r.b.O[0])} pontos em setor desconhecido na base` : ''].filter(Boolean).join(' · ')}</td></tr>`).join('')) : '<div class="alerta al-ok">Nenhuma pendência neste nível.</div>';
  if (sel === 'info') html += stat.length ? tab('<th>UF</th><th>Matrícula TATE</th><th>Nome</th><th>Status</th><th class="num">Pontos</th>',
    stat.map(r => `<tr><td>${r.uf}</td><td>${esc(r.tate)}</td><td>${esc(r.nome)}</td><td>${esc(r.status)}</td><td class="num">${n1(r.pts)}</td></tr>`).join('')) + '<p class="hint">Nenhum status tira o agente da campanha.</p>' : '<div class="alerta al-ok">Todos os agentes estão ativos.</div>';
  return html;
}
const COR_FX = ['#D3D1C7', '#9FE1CB', '#5DCAA5', '#1D9E75', '#0F6E56', '#085041', '#04342C'];
function vFaixasDist(rows) {
  const nomes = [...new Set(state.faixas.rows.filter(f => rows.some(r => r.uf === f.uf)).map(f => S(f.faixa)))].sort();
  const cats = ['Sem faixa', ...nomes], q = Object.fromEntries(cats.map(c => [c, 0]));
  rows.forEach(r => { q[r.faixa ? S(r.faixa.faixa) : 'Sem faixa']++; });
  const tot = rows.length || 1;
  return `<div class="sec">Agentes por faixa</div><div class="gbox">
    <div class="fxbar">${cats.map((c, i) => q[c] ? `<div style="flex:${q[c]};background:${COR_FX[i] || '#04342C'}" title="${c}: ${q[c]}"></div>` : '').join('')}</div>
    <div class="row" style="gap:14px;margin-top:8px">${cats.map((c, i) => `<span class="hint"><i class="dot" style="background:${COR_FX[i] || '#04342C'}"></i>${c}: <b>${n0(q[c])}</b> (${Math.round(q[c] / tot * 100)}%)</span>`).join('')}</div></div>`;
}

/* ---------- rankings ---------- */
function vRankings(rows) {
  const P = ui.pp, rk = (v, l) => `<button class="chip ${P.rk === v ? 'on' : ''}" data-act="ppRk" data-v="${v}">${l}</button>`;
  const corpo = {geral: rkGeral, agente: rkAgente, regional: r => rkGrupo(r, 'regional'), seccional: r => rkGrupo(r, 'seccional')}[P.rk](rows);
  return `<div class="bar" style="margin-top:.4rem"><span class="row">${rk('geral', 'Geral')}${rk('agente', 'Por agente')}${rk('regional', 'Por Regional')}${rk('seccional', 'Por Seccional')}</span>
    <button class="btn btn-vd btn-sm" data-act="extrairCenira">Extrair Cenira (.xlsx)</button></div>${corpo}`;
}
const thV = '<th class="num">Produtividade</th><th class="num">Desconto</th><th class="num">Bônus</th><th class="num">Valor total</th><th class="num">Projeção</th>';
const tdV = s => `<td class="num">${brl(s.prod)}</td><td class="num">${brl(s.dR)}</td><td class="num">${brl(s.bR)}</td><td class="num"><b>${brl(s.total)}</b></td><td class="num">${brl(s.proj)}</td>`;
function rkGeral(rows) {
  const ufs = [...new Set(rows.map(r => r.uf))].sort(), lin = (rot, rr) => { const s = somaRows(rr);
    return `<tr><td><b>${rot}</b></td><td class="num">${n0(s.ag)}</td><td class="num">${n0(s.comFaixa)}</td><td class="num">${n0(Math.round(s.pts))}</td><td class="num">${n0(Math.round(s.ag ? s.pts / s.ag : 0))}</td>${tdV(s)}<td class="num">${brl(s.ag ? s.total / s.ag : 0)}</td></tr>`; };
  const top = rows.slice().sort((a, b) => b.total - a.total || b.pts - a.pts).slice(0, 10);
  return `<div class="tbox"><table><thead><tr><th>Estado</th><th class="num">Agentes</th><th class="num">Com faixa</th><th class="num">Pontos (soma)</th><th class="num">Pontos (média)</th>${thV}<th class="num">Total (média)</th></tr></thead><tbody>
    ${ufs.map(u => lin(u, rows.filter(r => r.uf === u))).join('')}${ufs.length > 1 ? lin('Total', rows) : ''}</tbody></table></div>
    <div class="sec" style="margin-top:1rem">Top 10 agentes</div>${tabAgentes(top, 0)}`;
}
function tabAgentes(lst, ini) {
  return `<div class="tbox"><table><thead><tr><th>#</th><th>Agente</th><th>UF</th><th class="num">Pontos</th><th>Faixa</th><th>Próxima faixa</th><th class="num">Produtividade</th><th class="num">Desconto</th><th class="num">Bônus</th><th class="num">Valor total</th><th class="num">Projeção</th><th>Status</th><th></th></tr></thead><tbody>
  ${lst.map((r, i) => { const base = r.faixa ? toNum(r.faixa.qtd) : 0, alvo = r.prox ? toNum(r.prox.qtd) : 0, pr = r.prox ? Math.max(0, Math.min(1, (r.pts - base) / Math.max(1, alvo - base))) : 1;
    return `<tr class="${r.div || r.fora ? 'r-alert' : ''}" data-act="agDet" data-uf="${r.uf}" data-tate="${esc(r.tate)}" style="cursor:pointer">
    <td>${ini + i + 1}</td><td class="wrap"><b>${esc(r.nome) || '—'}</b><br><span class="hint">${esc(r.tate)} · ${esc(r.funcao)} · ${esc(r.regional)}</span></td><td>${r.uf}</td>
    <td class="num">${n1(r.pts)}</td><td>${r.faixa ? esc(r.faixa.faixa) : '<span class="hint">—</span>'}</td>
    <td>${r.prox ? `<div class="prog"><div style="width:${Math.round(pr * 100)}%"></div></div><span class="hint">${esc(r.prox.faixa)} · faltam ${n1(r.falta)}</span>` : '<span class="pill p-ok">faixa máxima</span>'}</td>
    <td class="num">${brl(r.prod)}</td><td class="num">${r.dPct === null ? '<span class="hint">aguardando</span>' : brl(r.dR)}</td><td class="num">${r.leit ? (r.bon.pend ? '<span class="hint">aguardando</span>' : brl(r.bR)) : '<span class="hint">—</span>'}</td>
    <td class="num"><b>${brl(r.total)}</b></td><td class="num">${brl(r.totalProj)}</td><td>${esc(r.status) || '—'}</td>
    <td>${r.div ? '<span class="pill p-alert" title="Pontos da planilha diferentes do recálculo">⚠ recálculo</span>' : ''}${r.fora ? '<span class="pill p-alert">fora da d_Pessoal</span>' : ''}</td></tr>`; }).join('') || '<tr><td colspan="13" class="vazio">Nenhum agente com esses filtros.</td></tr>'}
  </tbody></table></div>`;
}
function rkAgente(rows) {
  const P = ui.pp, q = NORM(P.q);
  let lst = q ? rows.filter(r => NORM(r.nome).includes(q) || NORM(r.tate).includes(q) || NORM(r.cod).includes(q)) : rows.slice();
  const ord = {total: (a, b) => b.total - a.total || b.pts - a.pts, pts: (a, b) => b.pts - a.pts, falta: (a, b) => (a.prox ? a.falta : Infinity) - (b.prox ? b.falta : Infinity), proj: (a, b) => b.totalProj - a.totalProj}[P.ord];
  lst.sort(ord);
  const pp = 50, pags = Math.max(1, Math.ceil(lst.length / pp)); if (P.pg >= pags) P.pg = pags - 1;
  return `<div class="row" style="margin-bottom:8px"><input id="ppQ" placeholder="Buscar nome ou matrícula" value="${esc(P.q)}" style="width:240px">
    <select data-act-change="pp" data-f="ord">${[['total', 'Ordenar: valor total'], ['pts', 'Ordenar: pontos'], ['falta', 'Ordenar: mais perto da próxima faixa'], ['proj', 'Ordenar: projeção']].map(([v, l]) => `<option value="${v}" ${v === P.ord ? 'selected' : ''}>${l}</option>`).join('')}</select></div>
    ${tabAgentes(lst.slice(P.pg * pp, P.pg * pp + pp), P.pg * pp)}
    <div class="pag"><span>${n0(lst.length)} agentes · página ${P.pg + 1} de ${pags}</span><span class="row"><button class="btn btn-s btn-sm" data-act="ppPg" data-p="${P.pg - 1}" ${P.pg ? '' : 'disabled'}>Anterior</button><button class="btn btn-s btn-sm" data-act="ppPg" data-p="${P.pg + 1}" ${P.pg + 1 < pags ? '' : 'disabled'}>Próxima</button></span></div>`;
}
function rkGrupo(rows, campo) {
  const g = new Map();
  rows.forEach(r => { const k = r.uf + '|' + (campo === 'seccional' ? r.regional + '|' : '') + r[campo]; (g.get(k) || g.set(k, []).get(k)).push(r); });
  const lst = [...g.entries()].map(([k, rr]) => ({k, s: somaRows(rr)})).sort((a, b) => b.s.pts / b.s.ag - a.s.pts / a.s.ag);
  return `<div class="tbox"><table><thead><tr><th>#</th><th>UF</th>${campo === 'seccional' ? '<th>Regional</th>' : ''}<th>${campo === 'seccional' ? 'Seccional' : 'Regional'}</th><th class="num">Agentes</th><th class="num">Com faixa</th><th class="num">Pontos (média)</th><th class="num">Pontos (soma)</th><th class="num">Valor total (média)</th><th class="num">Valor total (soma)</th><th class="num">Projeção (soma)</th></tr></thead><tbody>
  ${lst.map(({k, s}, i) => { const p = k.split('|'); return `<tr><td>${i + 1}</td>${p.map(x => `<td>${esc(x) || '—'}</td>`).join('')}<td class="num">${n0(s.ag)}</td><td class="num">${n0(s.comFaixa)}</td><td class="num"><b>${n0(Math.round(s.pts / s.ag))}</b></td><td class="num">${n0(Math.round(s.pts))}</td><td class="num"><b>${brl(s.total / s.ag)}</b></td><td class="num">${brl(s.total)}</td><td class="num">${brl(s.proj)}</td></tr>`; }).join('') || '<tr><td colspan="11" class="vazio">Nenhum agente com esses filtros.</td></tr>'}
  </tbody></table></div><p class="hint">Ordenado pela média de pontos por agente. Regional e seccional vêm do cadastro do agente na d_Pessoal.</p>`;
}

/* ---------- detalhe do agente ---------- */
function agDet(uf, tate) {
  const a = (obterAps([uf], ui.pp.mes) || [])[0]; if (!a) return;
  const r = a.rows.find(x => x.tate === tate); if (!r) return;
  const max = Math.max(1, ...Array.from(r.porDia)), dias = Array.from({length: a.ultimo}, (_, i) => i + 1);
  const bTxt = v => v === null || v === undefined ? '<span class="hint">aguardando dados</span>' : v ? '<span class="pill p-ok">dentro da meta</span>' : '<span class="pill p-crit">fora da meta</span>';
  modal(`<h3>${esc(r.nome) || esc(r.tate)}</h3>
    <p class="hint">TATE ${esc(r.tate)} · Cód. ${esc(r.cod) || '—'} · ${esc(r.funcao)} · ${esc(r.regional)} / ${esc(r.seccional)} · ${r.uf} · ${esc(r.status) || 'sem status'}</p>
    ${r.div ? `<div class="alerta al-warn">⚠ ALERTA: pontos da planilha (${n1(r.pts)}) diferentes do recálculo pelas Tabelas Base (${n1(r.recalc)}). Diferença: ${n1(r.recalc - r.pts)}.${r.pend ? ` ${n0(r.pend)} serviço(s) aguardam decisão do operador.` : ''}</div>` : ''}
    ${r.fora ? '<div class="alerta al-warn">⚠ ALERTA: agente não está na d_Pessoal. Função e regional desconhecidas; sem Bônus Cenira.</div>' : ''}
    <div class="mgrid" style="margin-top:10px">
      <div class="tbox"><table><thead><tr><th>Setor · perímetro</th><th class="num">Pontos</th><th class="num">Serviços</th></tr></thead><tbody>
        ${BUCKETS.filter(([k]) => k !== 'O' || r.b.O[1]).map(([k, l]) => `<tr><td>${l}</td><td class="num">${n1(r.b[k][0])}</td><td class="num">${n0(r.b[k][1])}</td></tr>`).join('')}
        <tr class="hit"><td>Total (planilha)</td><td class="num">${n1(r.pts)}</td><td class="num">${n0(r.serv)}</td></tr>
        <tr><td>Recalculado</td><td class="num">${n1(r.recalc)}</td><td></td></tr></tbody></table></div>
      <div class="tbox"><table><tbody>
        <tr><td>Faixa</td><td class="num"><b>${r.faixa ? esc(r.faixa.faixa) + ' · ' + brl(r.faixa.fator) : 'Sem faixa'}</b></td></tr>
        <tr><td>Próxima faixa</td><td class="num">${r.prox ? `${esc(r.prox.faixa)} · faltam ${n1(r.falta)}` : 'faixa máxima'}</td></tr>
        <tr><td>Produtividade</td><td class="num">${brl(r.prod)}</td></tr>
        <tr><td>Desconto</td><td class="num">${r.dPct === null ? '<span class="hint">aguardando planilha</span>' : `${pct(r.dPct)} · −${brl(r.dR)}`}</td></tr>
        <tr><td>Saldo</td><td class="num">${brl(r.saldo)}</td></tr>
        <tr><td>Bônus Cenira</td><td class="num">${!r.leit ? '<span class="hint">não se aplica</span>' : r.bon.pend ? '<span class="hint">aguardando dados</span>' : `${pct(r.bon.pct)} · ${brl(r.bR)}`}</td></tr>
        ${r.leit ? `<tr><td class="wrap" colspan="2">D1 CNL ${bTxt(r.bon.d1)} · D2 Refaturamento ${bTxt(r.bon.d2)} · D3 Reclamação ${bTxt(r.bon.d3)}</td></tr>` : ''}
        <tr class="hit"><td>Valor total</td><td class="num">${brl(r.total)}</td></tr>
        <tr><td>Projeção (${n0(Math.round(r.ptsProj))} pontos)</td><td class="num">${r.fxProj ? esc(r.fxProj.faixa) : 'Sem faixa'} · ${brl(r.totalProj)}</td></tr>
      </tbody></table></div></div>
    <div class="sec" style="margin-top:10px">Pontos por dia (planilha)</div>
    <div class="dbar">${dias.map(d => `<div title="${dataBR(r.mes, d)}: ${n1(r.porDia[d])} pontos"><span style="height:${Math.round(r.porDia[d] / max * 100)}%"></span><i>${d}</i></div>`).join('')}</div>
    <div class="btn-row"><button class="btn btn-s" data-act="fechar">Fechar</button></div>`);
}

/* ---------- extração Cenira (modelo de 10/12) ---------- */
function extrairCenira() {
  const {P, carregados} = contexto();
  const aps = obterAps(carregados, P.mes) || [];
  const rows = filtrar(aps.flatMap(a => a.rows)).sort((a, b) => a.uf.localeCompare(b.uf) || b.pts - a.pts);
  if (!rows.length) { toast('Nenhum agente para extrair.', true); return; }
  auditar('extraiu Cenira', {uf: P.uf, mes: P.mes, agentes: rows.length});
  const dtUF = Object.fromEntries(aps.map(a => [a.M.uf, dataBR(a.M.mes, a.ultimo)]));
  const dtMax = aps.map(a => a.M.mes + String(a.ultimo).padStart(2, '0')).sort().pop();
  const bp = d => { const r = state.bonus[d].find(x => parseBonus(x.bonus) !== null); return r ? parseBonus(r.bonus) : ''; };
  const W = 34, r1 = Array(W).fill(''), r2 = Array(W).fill('');
  [2, 3, 4, 5].forEach(i => r1[i] = 'Cobrança'); [6, 7, 8, 9].forEach(i => r1[i] = 'Leitura');
  r1[12] = r6(rows.reduce((s, r) => s + r.pts, 0)); r1[13] = rows.reduce((s, r) => s + r.serv, 0);
  r1[18] = 'Data:'; r1[19] = bp('D2'); r1[20] = 'Dt. Refat:'; r1[22] = bp('D3'); r1[23] = 'Dt. Rec.:'; r1[25] = bp('D1'); r1[26] = 'Dt. CNL:';
  ['U', 'U', 'R', 'R', 'U', 'U', 'R', 'R'].forEach((v, i) => r2[2 + i] = v);
  r2[18] = dataBR(dtMax.slice(0, 7), +dtMax.slice(7)); r2[19] = 'BÔNUS CENIRA';
  const r3 = ['LEITURISTA', 'NOVO_CÓD', 'Soma de Pontuação', 'Soma de Contagem', 'Soma de Pontuação', 'Soma de Contagem', 'Soma de Pontuação', 'Soma de Contagem', 'Soma de Pontuação', 'Soma de Contagem',
    'Soma de Pontuação', 'NEGOCIAÇÃO', 'Soma de Pontos_Totais', 'Soma Serviços_TT', 'Faixa atual', 'Próxima_Faixa', 'Falta para a Próxima', 'UF', 'Atualização Power BI EQTL',
    'Refat.', 'Atualização - Refat.', 'Alcançou a Meta?', 'Reclamação', 'Atualização - Reclamação', 'Alcançou a Meta?', 'CNL - Qnt Não Lido', 'CNL (%)', 'Atualização - CNL (%)', 'Alcançou a Meta?',
    'Desconto (%)', 'Desconto (R$)', 'Valor_Prod', 'Valor_Bônus', 'Valor_Total'];
  const meta = (r, v) => !r.leit ? '-' : r.bon.pend || v === null || v === undefined ? 'AGUARDANDO DADOS' : v ? 'DENTRO DA META' : 'FORA DA META';
  const dados = rows.map(r => {
    const bd = r.bon.dados || {}, dt = dtUF[r.uf], aguard = 'aguardando dados';
    const cnlMeta = !r.leit ? '-' : r.bon.pend || r.bon.d1 === null ? 'Aguardando dados' : `${r.bon.d1 ? 'Dentro' : 'Fora'} da Meta / Meta: ${pct(r.bon.meta1).replace(',0%', '%')}`;
    return [S(r.cod), S(r.tate), r6(r.b.CU[0]), r.b.CU[1], r6(r.b.CR[0]), r.b.CR[1], r6(r.b.LU[0]), r.b.LU[1], r6(r.b.LR[0]), r.b.LR[1], r6(r.b.N[0]), r.b.N[1],
      r6(r.pts), r.serv, r.faixa ? S(r.faixa.faixa) : 0, r.prox ? S(r.prox.faixa).toUpperCase() : '', r.prox ? r6(r.falta) : 0, r.uf, `Atualização Power BI EQTL : ${dt}`,
      isNum(bd.refat) ? toNum(bd.refat) : '', `Atualização - Refat. : ${bd.dtRefat || aguard}`, meta(r, r.bon.d2),
      isNum(bd.rec) ? toNum(bd.rec) : '', `Atualização - Reclamação : ${bd.dtRec || aguard}`, meta(r, r.bon.d3),
      isNum(bd.cnlQtd) ? toNum(bd.cnlQtd) : '', isNum(bd.cnlPct) ? toNum(bd.cnlPct) : '', `Atualização - CNL (%) : ${bd.dtCnl || aguard}`, cnlMeta,
      r.dPct === null ? '' : r.dPct, r.dPct === null ? '' : r6(-r.dR), r6(r.prod), r.leit && r.bon.pend ? '' : r6(r.bR), r6(r.total)];
  });
  const fmtCol = {10: 6, 12: 5, 13: 5, 16: 5, 26: 4, 29: 3, 30: 2, 31: 2, 32: 2, 33: 2};
  XLSX.write([{name: 'Plan1', rows: [r1, r2, r3, ...dados], merges: ['T2:AC2'],
    widths: [10, 11, 17, 17, 17, 17, 17, 17, 17, 17, 17, 12, 21, 16, 10, 13, 18, 5, 38, 8, 34, 17, 11, 40, 17, 18, 9, 34, 26, 12, 16, 14, 14, 14],
    style: (ri, ci) => ri === 2 ? 1 : ri === 0 && [19, 22, 25].includes(ci) ? 3 : ri === 1 && ci === 19 ? 7 : ri === 0 && [12, 13].includes(ci) ? 5 : ri >= 3 ? fmtCol[ci] || 0 : 0}],
    `Extracao_Cenira_${P.uf === 'AMBOS' ? 'MA_PI' : P.uf}_${P.mes}.xlsx`);
}

/* ---------- situação das Tabelas Base (rodapé do painel) ---------- */
function vSituacao() {
  const iP = {MA: issuesPessoal('MA'), PI: issuesPessoal('PI')}, iC = issuesCriterios(), iF = issuesFaixas(), iB = issuesBonus();
  const linha = (nome, iss, sub, info) => `<tr><td><b>${nome}</b></td><td>${info}</td><td><span class="pill p-crit">${conta(iss, 'crit')}</span></td><td><span class="pill p-alert">${conta(iss, 'alert')}</span></td><td><span class="pill p-aten">${conta(iss, 'aten')}</span></td><td><button class="lnk" data-act="irSub" data-sub="${sub}">Abrir</button></td></tr>`;
  const pesInfo = uf => { const p = state.pessoal[uf]; return p.rows.length ? `${n0(p.rows.length)} pessoas · ${n0(p.rows.filter(r => STATUS_ACOMP(r.status)).length)} em acompanhamento` : '<span class="pill p-cz">Não carregada</span>'; };
  return `<details class="gbox" style="margin-top:1rem"><summary class="sec" style="cursor:pointer;margin:0">Situação das Tabelas Base e das cargas</summary><div style="margin-top:10px">
  <div class="tbox"><table><thead><tr><th>Tabela</th><th>Conteúdo</th><th>Crítico</th><th>Alerta</th><th>Atenção</th><th></th></tr></thead><tbody>
    ${linha('d_Pessoal MA', iP.MA, 'pesMA', pesInfo('MA'))}${linha('d_Pessoal PI', iP.PI, 'pesPI', pesInfo('PI'))}
    ${linha('Critérios e Pesos', iC, 'cri', esc(state.criterios.fonte || ''))}${linha('Faixas e Fator', iF, 'fai', esc(state.faixas.fonte || ''))}${linha('Bônus Cenira', iB, 'bon', esc(state.bonus.fonte || ''))}
  </tbody></table></div>
  <div class="tbox"><table><thead><tr><th>Base de serviço</th><th>Mês</th><th>Arquivo</th><th class="num">Linhas</th><th class="num">Agentes</th><th>Carregada em</th><th></th></tr></thead><tbody>
    ${(state.servIndex || []).slice().sort((a, b) => b.mes.localeCompare(a.mes) || a.uf.localeCompare(b.uf)).map(x => `<tr><td><b>${x.uf}</b></td><td>${mesNome(x.mes)}</td><td>${esc(x.arquivo)}</td><td class="num">${n0(x.linhas)}</td><td class="num">${n0(x.agentes)}</td><td>${esc(x.data)}</td><td><button class="lnk" data-act="servSel" data-uf="${x.uf}" data-mes="${x.mes}" data-ir="1">Abrir</button></td></tr>`).join('') || '<tr><td colspan="7" class="vazio">Nenhuma base carregada.</td></tr>'}
  </tbody></table></div></div></details>`;
}

/* =====================================================================
   ERROS E ALERTAS — todas as pendências num só lugar
   ===================================================================== */
ui.err = {nivel: '', origem: '', uf: '', mes: '', aberto: null};
const ORIGENS = ['Base de serviço', 'd_Pessoal', 'Critérios', 'Faixas e Bônus'];
const NIVEL_ROT = {crit: 'Crítico', alert: 'Alerta', aten: 'Atenção'};
const ehDecisao = r => /^Decisão do operador/.test(S(r.origem));
const BLOCO_DE = {Nota: 'B1', Retorno: 'B11', Tipo: 'A1', 'Sem nota/retorno': 'A1'};

function mesesErr() { return [...new Set((state.servIndex || []).map(x => x.mes))].sort().reverse(); }
function coletarErros(soCache) {
  const E = ui.err, out = [];
  const meses = mesesErr(); if (!meses.includes(E.mes)) E.mes = meses[0] || '';
  const add = o => out.push(o);
  /* base de serviço */
  ['MA', 'PI'].forEach(uf => {
    if (!(state.servIndex || []).some(x => x.uf === uf && x.mes === E.mes)) return;
    const M = servCache.get(servKey(uf, E.mes));
    if (!M) { if (!soCache) add({nivel: 'aten', origem: 'Base de serviço', uf, msg: `Base de ${mesNome(E.mes)} ainda não aberta nesta sessão`, afeta: '', acao: 'carregando'}); return; }
    const a = apurarUF(M), R = a.R, mes = mesNome(E.mes);
    R.pend.forEach(x => add({nivel: 'crit', origem: 'Base de serviço', uf, msg: `${x.kind} "${x.valor}" fora da tabela (${[...x.tipos].join(', ')}) · ${mes}`, afeta: x.servicos, un: 'serviços', acao: 'decidir', kind: x.kind, valor: x.valor}));
    R.div.forEach((x, i) => add({nivel: 'alert', origem: 'Base de serviço', uf, msg: `${x.tipo} · ${x.origem} "${x.chave}": tabela ${x.painel} × sistema ${x.sistema}${x.tipoDiv === 'Pontos' ? ' (pontos)' : ''} · ${mes}`, afeta: x.servicos, un: 'serviços', acao: 'div', id: `div|${uf}|${i}`, bloco: BLOCO_DE[x.origem] || 'A1', agentes: x.agentes, M}));
    R.semPeso.forEach(x => add({nivel: 'alert', origem: 'Base de serviço', uf, msg: `${x.tipo} sem peso na A2/A2.1 (${x.per} · ${x.sec || 'sem seccional'})`, afeta: x.servicos, un: 'serviços', acao: 'abrir', bloco: 'A2'}));
    R.fora.forEach(x => add({nivel: 'alert', origem: 'd_Pessoal', uf, msg: `${x.tate} (${x.nome || 'sem nome'}) está na base e fora da d_Pessoal ${uf}`, afeta: x.servicos, un: 'serviços', acao: 'cadastrar', pessoa: x}));
    if (R.tot.sisFora) add({nivel: 'aten', origem: 'Base de serviço', uf, msg: '"Serviço válido?" diferente de s/n na base', afeta: R.tot.sisForaServ, un: 'serviços', acao: ''});
    const inc = a.rows.filter(r => cadIncompleto(r.p));
    if (inc.length) add({nivel: 'aten', origem: 'd_Pessoal', uf, msg: 'Agentes com serviço e cadastro incompleto (regional, seccional, função ou setor)', afeta: inc.length, un: 'agentes', acao: 'pesLista', nivelPes: 'alert'});
  });
  /* d_Pessoal (agrupado por tipo de pendência) */
  ['MA', 'PI'].forEach(uf => {
    const g = new Map();
    issuesPessoal(uf).forEach(i => { const tipo = i.msg.replace(/\s*\(".*"\)\s*$/, '').replace(/:.*$/, ''); const k = i.nivel + '|' + tipo; g.set(k, (g.get(k) || 0) + 1); });
    g.forEach((q, k) => { const [nivel, tipo] = k.split('|'); add({nivel, origem: 'd_Pessoal', uf, msg: tipo, afeta: q, un: 'pessoas', acao: 'pesLista', nivelPes: nivel}); });
  });
  /* tabelas base */
  issuesCriterios().forEach(i => add({nivel: i.nivel, origem: 'Critérios', uf: (i.msg.match(/\b(MA|PI)\b/) || [])[1] || '', msg: i.msg, afeta: '', acao: 'abrir', bloco: i.bloco, sub: 'cri'}));
  issuesFaixas().forEach(i => add({nivel: i.nivel, origem: 'Faixas e Bônus', uf: (i.msg.match(/^(MA|PI)/) || [])[1] || '', msg: i.msg, afeta: '', acao: 'abrir', sub: 'fai'}));
  issuesBonus().forEach(i => add({nivel: i.nivel, origem: 'Faixas e Bônus', uf: (i.msg.match(/\b(MA|PI)\b/) || [])[1] || '', msg: i.msg, afeta: '', acao: 'abrir', sub: 'bon'}));
  return out;
}
function resolvidos() {
  const c = state.criterios, out = [];
  [['A1', 'Tipo', r => r.sigla, r => r.valido], ['B1', 'Nota', r => r.juncao || r.nota, r => r.valido], ['B11', 'Retorno', r => r.retorno, r => r.prod]]
    .forEach(([bl, kind, val, sn]) => c[bl].forEach((r, i) => { if (ehDecisao(r)) out.push({bl, i, kind, valor: S(val(r)), sn: S(sn(r)), quando: S(r.origem).replace(/^Decisão do operador · /, '')}); }));
  return out;
}
function vErros() {
  const E = ui.err, meses = mesesErr();
  if (!meses.includes(E.mes)) E.mes = meses[0] || '';
  const falta = ['MA', 'PI'].filter(uf => (state.servIndex || []).some(x => x.uf === uf && x.mes === E.mes) && !servCache.has(servKey(uf, E.mes)));
  if (falta.length) Promise.all(falta.map(uf => getServ(uf, E.mes))).then(() => render());
  const todos = coletarErros(false), res = resolvidos();
  const lst = todos.filter(x => (!E.nivel || x.nivel === E.nivel) && (!E.origem || x.origem === E.origem) && (!E.uf || x.uf === E.uf || !x.uf));
  const ordN = {crit: 0, alert: 1, aten: 2};
  lst.sort((a, b) => ordN[a.nivel] - ordN[b.nivel] || (Number(b.afeta) || 0) - (Number(a.afeta) || 0));
  const card = (n, rot, num, desc) => `<button class="pc ${n}${E.nivel === n ? ' sel' : ''}" data-act="errNivel" data-v="${n}"><div class="t">${rot}</div><div class="n">${n0(num)}</div><div class="d">${desc}</div></button>`;
  const chip = (f, v, l) => `<button class="chip ${E[f] === v ? 'on' : ''}" data-act="errF" data-f="${f}" data-v="${esc(v)}">${l}</button>`;
  const acao = (x, i) => {
    if (x.acao === 'decidir') return `<button class="btn btn-vd btn-sm" data-act="decidir" data-kind="${x.kind}" data-valor="${esc(x.valor)}" data-sn="s">Conta</button> <button class="btn btn-s btn-sm" data-act="decidir" data-kind="${x.kind}" data-valor="${esc(x.valor)}" data-sn="n">Não conta</button>`;
    if (x.acao === 'div') return `<button class="lnk" data-act="errAbrir" data-id="${x.id}">${E.aberto === x.id ? 'Fechar agentes' : 'Ver agentes'}</button> · <button class="lnk" data-act="errBloco" data-b="${x.bloco}">Abrir Critérios</button>`;
    if (x.acao === 'abrir') return `<button class="lnk" data-act="errBloco" data-b="${x.bloco || ''}" data-sub="${x.sub || 'cri'}">Abrir tabela</button>`;
    if (x.acao === 'cadastrar') return `<button class="lnk" data-act="errCad" data-i="${i}">Cadastrar agente</button>`;
    if (x.acao === 'pesLista') return `<button class="lnk" data-act="errPes" data-uf="${x.uf}" data-n="${x.nivelPes}">Ver lista</button>`;
    return '';
  };
  ui.errLista = lst;
  const linhas = lst.slice(0, 400).map((x, i) => {
    let h = `<tr class="r-${x.nivel}"><td>${NIVEL_ROT[x.nivel]}</td><td>${x.origem}</td><td>${x.uf || '—'}</td><td class="wrap">${esc(x.msg)}</td><td class="num">${x.afeta === '' ? '' : n0(x.afeta) + ' <span class="hint">' + (x.un || '') + '</span>'}</td><td>${acao(x, i)}</td></tr>`;
    if (x.acao === 'div' && E.aberto === x.id) {
      const ags = [...x.agentes.entries()].sort((a, b) => b[1] - a[1]).slice(0, 100);
      h += `<tr><td colspan="6" style="background:var(--bg)"><div class="hint" style="margin-bottom:4px">Agentes afetados (${n0(x.agentes.size)}):</div>${ags.map(([ai, q]) => { const t = x.M.dic.ag[ai]; return `<button class="lnk" data-act="errAg" data-uf="${x.uf}" data-tate="${esc(t)}">${esc(t)} · ${esc((x.M.ag[t] || {}).nome || '')} (${n0(q)})</button>`; }).join(' ')}${x.agentes.size > 100 ? ' …' : ''}</td></tr>`;
    }
    return h;
  }).join('');
  return `<div class="pend">
    ${card('crit', 'CRÍTICO', todos.filter(x => x.nivel === 'crit').length, 'Fora da tabela ou duplicado')}
    ${card('alert', 'ALERTA', todos.filter(x => x.nivel === 'alert').length, 'Divergência, dado ausente, fora da d_Pessoal')}
    ${card('aten', 'ATENÇÃO', todos.filter(x => x.nivel === 'aten').length, 'Formato, grafia ou cadastro incompleto')}
    <button class="pc ok${E.nivel === 'res' ? ' sel' : ''}" data-act="errNivel" data-v="res"><div class="t">RESOLVIDOS</div><div class="n">${n0(res.length)}</div><div class="d">Decisões do operador</div></button>
  </div>
  <div class="bar"><span class="row">${chip('origem', '', 'Todas as origens')}${ORIGENS.map(o => chip('origem', o, o)).join('')}<span style="width:8px"></span>${chip('uf', '', 'MA + PI')}${chip('uf', 'MA', 'MA')}${chip('uf', 'PI', 'PI')}
    ${meses.length ? `<select data-act-change="errMes">${meses.map(m => `<option value="${m}" ${m === E.mes ? 'selected' : ''}>Base de ${mesNome(m)}</option>`).join('')}</select>` : ''}</span>
    <button class="btn btn-s btn-sm" data-act="errExtrair">Extrair lista (.xlsx)</button></div>
  ${E.nivel === 'res' ? vResolvidos(res) : `
  ${falta.length ? '<div class="alerta al-info">Abrindo a base de serviço…</div>' : ''}
  <div class="tbox"><table><thead><tr><th>Nível</th><th>Origem</th><th>UF</th><th>O que é</th><th class="num">Afeta</th><th>Ação</th></tr></thead><tbody>
    ${linhas || '<tr><td colspan="6" class="vazio">Nenhuma pendência com esses filtros.</td></tr>'}</tbody></table></div>
  ${lst.length > 400 ? `<p class="hint">Mostrando 400 de ${n0(lst.length)}. Use os filtros ou "Extrair lista".</p>` : ''}
  <p class="hint">As decisões "Conta / Não conta" entram na tabela de Critérios e valem para as próximas cargas. Os pontos oficiais continuam sendo os da planilha; as decisões ajustam só o recálculo.</p>`}`;
}
function vResolvidos(res) {
  return `<div class="tbox"><table><thead><tr><th>Tabela</th><th>Origem</th><th>Valor</th><th>Decisão</th><th>Quando</th><th></th></tr></thead><tbody>
    ${res.map(x => `<tr><td>${x.bl === 'B11' ? 'B1.1' : x.bl}</td><td>${x.kind}</td><td class="wrap">${esc(x.valor)}</td><td>${S(x.sn).toLowerCase() === 's' ? '<span class="pill p-ok">Conta</span>' : '<span class="pill p-crit">Não conta</span>'}</td><td>${esc(x.quando)}</td><td><button class="lnk" data-act="errDesfazer" data-b="${x.bl}" data-i="${x.i}">Desfazer</button></td></tr>`).join('') || '<tr><td colspan="6" class="vazio">Nenhuma decisão do operador ainda.</td></tr>'}
  </tbody></table></div><p class="hint">"Desfazer" tira a linha incluída pela decisão. O valor volta a ser CRÍTICO.</p>`;
}
function errExtrair() {
  const lst = ui.errLista || [];
  XLSX.write([{name: 'Erros e alertas', bold: [0], widths: [10, 16, 5, 90, 12, 10],
    rows: [['Nível', 'Origem', 'UF', 'O que é', 'Afeta', 'Unidade'], ...lst.map(x => [NIVEL_ROT[x.nivel], x.origem, x.uf, x.msg, x.afeta === '' ? '' : Number(x.afeta), x.un || ''])]}],
    `Erros_e_alertas_${dataArq()}.xlsx`);
}
function contaCriticos() {
  try { return coletarErros(true).filter(x => x.nivel === 'crit').length; } catch (e) { return 0; }
}

/* =====================================================================
   HISTÓRICO DE CARGAS (referência: Painel de Faturamento Vs2)
   Tabelas Base: 3 últimas versões inteiras · Base de serviço: 4 últimos meses
   ===================================================================== */
const HIST_MAX_TAB = 3, SERV_MESES = 4, HIST_MAX_SERV = 12;
const TABS_BASE = ['pesMA', 'pesPI', 'cri', 'fai', 'bon'];
const TAB_NOME = {serv: 'Base de serviço', pesMA: 'd_Pessoal', pesPI: 'd_Pessoal', cri: 'Critérios e Pesos', fai: 'Faixas e Fator', bon: 'Bônus Cenira'};
const ORIGEM_NOME = {carga: 'Carga de planilha', manual: 'Edição manual', restauracao: 'Restauração', inicial: 'Versão em uso (início do histórico)', backup: 'Importado de backup'};
const TAB_UF = t => t === 'pesMA' ? 'MA' : t === 'pesPI' ? 'PI' : '';
ui.hist = {f: ''};
ui.sbUpd = true;
const verKey = id => 'ver|' + id;
const parteDe = t => t === 'pesMA' ? state.pessoal.MA : t === 'pesPI' ? state.pessoal.PI : t === 'cri' ? state.criterios : t === 'fai' ? state.faixas : state.bonus;
function definirParte(t, v) { if (t === 'pesMA') state.pessoal.MA = v; else if (t === 'pesPI') state.pessoal.PI = v; else if (t === 'cri') state.criterios = v; else if (t === 'fai') state.faixas = v; else state.bonus = v; }
const linhasDe = (t, d) => t.startsWith('pes') ? d.rows.length : t === 'cri' ? ['A1', 'A2', 'A21', 'B1', 'B11'].reduce((s, k) => s + d[k].length, 0) : t === 'fai' ? d.rows.length : ['D1', 'D2', 'D3'].reduce((s, k) => s + d[k].length, 0);
const issuesDe = t => t === 'pesMA' ? issuesPessoal('MA') : t === 'pesPI' ? issuesPessoal('PI') : t === 'cri' ? issuesCriterios() : t === 'fai' ? issuesFaixas() : issuesBonus();
const TAB_DE_BLOCO = b => ['A1', 'A2', 'A21', 'B1', 'B11'].includes(b) ? 'cri' : b === 'FX' ? 'fai' : 'bon';

let histFila = Promise.resolve();
function registrarVersao(tab, origem, arquivo) {      // grava a versão atual da tabela (em fila, para não cruzar gravações)
  histFila = histFila.then(() => _registrarVersao(tab, origem, arquivo)).catch(e => console.error(e));
  return histFila;
}
async function _registrarVersao(tab, origem, arquivo) {
  state.hist = state.hist || [];
  const dados = JSON.parse(JSON.stringify(parteDe(tab))), iss = issuesDe(tab), dia = new Date().toLocaleDateString('pt-BR');
  const ult = state.hist.find(h => h.tab === tab);
  let h;
  if (origem === 'manual' && ult && ult.origem === 'manual' && ult.dia === dia) { h = ult; h.quando = hoje(); }     // edições do mesmo dia = 1 versão
  else { h = {id: uid(), tab, uf: TAB_UF(tab), origem, arquivo: arquivo || '', dia, quando: hoje()}; state.hist.unshift(h); }
  h.linhas = linhasDe(tab, dados); h.crit = conta(iss, 'crit'); h.alert = conta(iss, 'alert');
  await DB.set(verKey(h.id), dados);
  const sobra = state.hist.filter(x => x.tab === tab).slice(HIST_MAX_TAB);
  for (const x of sobra) await DB.del(verKey(x.id));
  const fora = new Set(sobra.map(x => x.id)); state.hist = state.hist.filter(x => !fora.has(x.id));
  salvar(); render();
}
const edT = {};
function marcarEdicao(tab) { clearTimeout(edT[tab]); edT[tab] = setTimeout(() => registrarVersao(tab, 'manual', 'Alterações feitas na tela'), 1200); }

function ptsPlanilha(M) {
  const d = M.dic, c = M.col, ok = d.valSis.map(v => NORM(v) === 'S'), ng = d.tipo.map(t => NORM(t) === 'NG');
  let s = 0; for (let i = 0; i < M.n; i++) if (ok[c.valSis[i]] && !ng[c.tipo[i]]) { const p = c.ptsSis[i]; if (!isNaN(p)) s += p; }
  return s;
}
function registrarServ(M, R) {
  state.hist = state.hist || [];
  state.hist.forEach(x => { if (x.tab === 'serv' && x.uf === M.uf && x.mes === M.mes && x.sit === 'Ativa') x.sit = 'Substituída'; });
  state.hist.unshift({id: uid(), tab: 'serv', uf: M.uf, mes: M.mes, origem: 'carga', arquivo: M.arquivo, quando: hoje(), linhas: M.n, agentes: M.dic.ag.length,
    servicos: R.tot.tServ, pts: ptsPlanilha(M), crit: R.pend.length, alert: R.div.length + R.fora.length + R.semPeso.length, sit: 'Ativa'});
  const doUF = state.hist.filter(x => x.tab === 'serv' && x.uf === M.uf), fora = new Set(doUF.slice(HIST_MAX_SERV).map(x => x.id));
  state.hist = state.hist.filter(x => !fora.has(x.id));
}
function mesesQueSaem(uf, novos) {                    // meses que passam do limite de 4 com a nova carga
  const todos = [...new Set([...(state.servIndex || []).filter(x => x.uf === uf).map(x => x.mes), ...novos])].sort().reverse();
  return todos.slice(SERV_MESES).filter(m => !novos.includes(m));
}
async function podarMeses(uf) {
  const ms = (state.servIndex || []).filter(x => x.uf === uf).map(x => x.mes).sort().reverse(), sai = ms.slice(SERV_MESES);
  for (const m of sai) {
    await DB.del(servKey(uf, m)); servCache.delete(servKey(uf, m)); await despublicar(uf, m);
    state.servIndex = state.servIndex.filter(x => !(x.uf === uf && x.mes === m));
    (state.hist || []).forEach(x => { if (x.tab === 'serv' && x.uf === uf && x.mes === m && x.sit === 'Ativa') x.sit = 'Fora dos 4 meses'; });
  }
  return sai;
}
async function semearHist() {                          // primeira vez: registra o que já está carregado
  if (state.hist) return;
  state.hist = [];
  for (const t of TABS_BASE) {
    const p = parteDe(t); if (!linhasDe(t, p)) continue;
    await _registrarVersao(t, 'inicial', t.startsWith('pes') ? (p.carga && p.carga.arquivo) || '' : p.fonte || '');
  }
  (state.servIndex || []).slice().sort((a, b) => a.mes.localeCompare(b.mes)).forEach(x =>
    state.hist.unshift({id: uid(), tab: 'serv', uf: x.uf, mes: x.mes, origem: 'carga', arquivo: x.arquivo, quando: x.data, linhas: x.linhas, agentes: x.agentes, servicos: x.servicos, pts: null, crit: null, alert: null, sit: 'Ativa'}));
  salvar();
}
async function baixarVersao(id) {
  const h = (state.hist || []).find(x => x.id === id); if (!h) return;
  const dados = await DB.get(verKey(id)); if (!dados) { toast('Esta versão não está mais guardada.', true); return; }
  const atual = parteDe(h.tab); definirParte(h.tab, dados);
  try { ({pesMA: () => extrairPes('MA'), pesPI: () => extrairPes('PI'), cri: extrairCri, fai: extrairFai, bon: extrairBon})[h.tab](); }
  finally { definirParte(h.tab, atual); }
}
async function restaurarVersao(id) {
  const h = (state.hist || []).find(x => x.id === id); if (!h) return;
  if (!confirm(`Restaurar ${TAB_NOME[h.tab]}${h.uf ? ' ' + h.uf : ''} para a versão de ${h.quando}? A versão atual continua guardada no histórico.`)) return;
  const dados = await DB.get(verKey(id)); if (!dados) { toast('Esta versão não está mais guardada.', true); return; }
  definirParte(h.tab, dados);
  await registrarVersao(h.tab, 'restauracao', `Volta à versão de ${h.quando}`);
  auditar('restaurou versão', {tabela: h.tab, versao_de: h.quando}); toast('Versão restaurada');
}
function resumoServ(id) {
  const h = (state.hist || []).find(x => x.id === id); if (!h) return;
  const lin = (l, v) => `<tr><td>${l}</td><td class="num">${v}</td></tr>`;
  modal(`<h3>Base de serviço ${h.uf} · ${mesNome(h.mes)}</h3><p class="hint">${esc(h.arquivo)} · carregada em ${esc(h.quando)} · ${esc(h.sit)}</p>
    <div class="tbox" style="margin-top:10px"><table><tbody>${lin('Linhas', n0(h.linhas))}${lin('Agentes', n0(h.agentes))}${lin('Serviços (sem Negociação)', n0(h.servicos))}${lin('Pontos da planilha', h.pts === null ? '—' : n0(Math.round(h.pts)))}${lin('CRÍTICO', h.crit === null ? '—' : n0(h.crit))}${lin('ALERTA', h.alert === null ? '—' : n0(h.alert))}</tbody></table></div>
    ${h.sit !== 'Ativa' ? '<p class="hint">Os dados completos desta carga não estão mais guardados. Fica só este resumo.</p>' : ''}
    <div class="btn-row"><button class="btn btn-s" data-act="fechar">Fechar</button></div>`);
}
function vHistorico() {
  const H = state.hist || [], f = ui.hist.f;
  const chip = (v, l) => `<button class="chip ${f === v ? 'on' : ''}" data-act="histF" data-v="${v}">${l}</button>`;
  const lst = H.filter(x => !f || (f === 'pes' ? x.tab.startsWith('pes') : x.tab === f));
  const ativa = new Set(TABS_BASE.map(t => (H.find(x => x.tab === t) || {}).id));
  const sitPill = x => { const s = x.tab === 'serv' ? x.sit : ativa.has(x.id) ? 'Ativa' : 'Anterior'; return s === 'Ativa' ? '<span class="pill p-ok">Ativa</span>' : `<span class="pill p-cz">${esc(s)}</span>`; };
  const pend = x => x.crit === null || x.crit === undefined ? '—' : `<span style="color:#A32D2D">${n0(x.crit)}</span> · <span style="color:#854F0B">${n0(x.alert)}</span>`;
  const acao = x => x.tab === 'serv' ? `<button class="lnk" data-act="histResumo" data-id="${x.id}">Ver resumo</button>`
    : `<button class="lnk" data-act="histBaixar" data-id="${x.id}">Baixar</button>${ativa.has(x.id) ? '' : ` · <button class="lnk" data-act="histRestaurar" data-id="${x.id}">Restaurar</button>`}`;
  return `<div class="sec" style="margin-top:1rem">Histórico de cargas ${fx('Regra', `Tabelas Base: guarda as ${HIST_MAX_TAB} últimas versões de cada uma (carga, edição na tela ou restauração).<br>Base de serviço: guarda os ${SERV_MESES} últimos meses de cada estado com os dados completos. Das cargas mais antigas fica só o resumo.<br>Edições na tela no mesmo dia viram uma versão só.`)}</div>
  <div class="chips" style="margin-bottom:8px">${chip('', 'Todas')}${chip('serv', 'Base de serviço')}${chip('pes', 'd_Pessoal')}${chip('cri', 'Critérios')}${chip('fai', 'Faixas')}${chip('bon', 'Bônus')}</div>
  <div class="tbox"><table><thead><tr><th>Carregado em</th><th>Tabela</th><th>UF</th><th>Origem</th><th>Arquivo / descrição</th><th>Mês</th><th class="num">Linhas</th><th>Crítico · Alerta</th><th>Situação</th><th>Ação</th></tr></thead><tbody>
    ${lst.map(x => `<tr${(x.tab === 'serv' ? x.sit === 'Ativa' : ativa.has(x.id)) ? '' : ' style="color:var(--tx2)"'}><td>${esc(x.quando)}</td><td>${TAB_NOME[x.tab]}</td><td>${x.uf || '—'}</td><td>${ORIGEM_NOME[x.origem] || ''}</td><td class="wrap">${esc(x.arquivo) || '—'}</td><td>${x.mes ? mesNome(x.mes) : '—'}</td><td class="num">${n0(x.linhas)}</td><td>${pend(x)}</td><td>${sitPill(x)}</td><td>${acao(x)}</td></tr>`).join('') || '<tr><td colspan="10" class="vazio">Nenhuma carga registrada.</td></tr>'}
  </tbody></table></div>`;
}
function sbAtualizacao() {
  const si = state.servIndex || [], H = state.hist || [];
  const serv = u => { const x = si.filter(y => y.uf === u).sort((a, b) => b.mes.localeCompare(a.mes))[0]; return x ? `${mesNome(x.mes)} · ${esc(S(x.data).split(',')[0].slice(0, 5))}` : '—'; };
  const ver = t => { const h = H.find(x => x.tab === t); return h ? esc(S(h.quando).split(',')[0].slice(0, 5)) : '—'; };
  const pes = u => state.pessoal[u].rows.length ? `${n0(state.pessoal[u].rows.length)} · ${ver('pes' + u)}` : '—';
  return `<button class="sb-upd" data-act="sbUpd">Atualização de dados <span>${ui.sbUpd ? '▾' : '▸'}</span></button>
  ${ui.sbUpd ? `<div class="sb-updbox"><p>Base de serviço</p>MA — ${serv('MA')}<br>PI — ${serv('PI')}
    <p>d_Pessoal</p>MA — ${pes('MA')}<br>PI — ${pes('PI')}
    <p>Tabelas Base</p>Critérios — ${ver('cri')}<br>Faixas — ${ver('fai')}<br>Bônus — ${ver('bon')}</div>` : ''}`;
}

/* ---------- backup completo (com bases de serviço) ---------- */
function b64de(u8) { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); }
function u8de(b) { const s = atob(b), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; }
const TIPOS_ARR = {Uint8Array, Uint32Array, Float64Array};
const serServ = M => ({...M, col: Object.fromEntries(Object.entries(M.col).map(([k, a]) => [k, {t: a.constructor.name, b: b64de(new Uint8Array(a.buffer, a.byteOffset, a.byteLength))}]))});
const desServ = o => ({...o, col: Object.fromEntries(Object.entries(o.col).map(([k, v]) => [k, new TIPOS_ARR[v.t](u8de(v.b).buffer)]))});
async function backupCompleto() {
  loading(true, 'Montando o backup…');
  try {
    const serv = {};
    for (const x of state.servIndex || []) { const M = await getServ(x.uf, x.mes); if (M) serv[servKey(x.uf, x.mes)] = serServ(M); }
    const st = {...state, hist: null};
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify({pacote: 'campanha-ceneged', versao: 1, criado: hoje(), state: st, serv})], {type: 'application/json'}));
    a.download = `backup-completo-campanha-ceneged-${dataArq()}.json`; a.click();
  } finally { loading(false); }
}
async function importarBackup(texto) {
  const s = JSON.parse(texto), pac = s && s.pacote === 'campanha-ceneged' ? s : null, st = pac ? pac.state : s;
  if (!st || st.versao !== 2 || !st.pessoal || !st.criterios) throw new Error('Arquivo de backup inválido.');
  const qServ = pac ? Object.keys(pac.serv || {}).length : 0;
  if (!confirm(`Substituir as Tabelas Base${qServ ? ` e as bases de serviço (${qServ} mês/estado)` : ''} pelo backup?`)) return;
  loading(true, 'Importando…');
  try {
    if (pac) {
      for (const x of state.servIndex || []) { await DB.del(servKey(x.uf, x.mes)); }
      servCache.clear();
      for (const [k, m] of Object.entries(pac.serv || {})) { loading(true, 'Enviando bases de serviço…'); const M = desServ(m); await DB.set(k, M); servCache.set(k, M); }
    } else st.servIndex = state.servIndex || [];
    for (const h of state.hist || []) if (h.tab !== 'serv') await DB.del(verKey(h.id));
    st.dias = st.dias || {}; st.hist = null; state = st; verCalc++;
    await semearHist();
    (state.hist || []).forEach(h => { if (h.origem === 'inicial') h.origem = 'backup'; });
    salvar();
    for (const x of state.servIndex || []) { loading(true, `Publicando ${x.uf} ${mesNome(x.mes)}…`); await publicar(x.uf, x.mes, true); }
    auditar('importou backup', {bases: (state.servIndex || []).length});
    render(); toast('Backup importado e publicado');
  } finally { loading(false); }
}

/* =====================================================================
   VERSÃO PUBLICADA — login, perfis e dados no Supabase
   (modelo do Painel de Faturamento Vs2)
   ===================================================================== */
const CFG = window.CAMPANHA_CFG || {};
const sb = window.supabase && CFG.supabaseUrl ? supabase.createClient(CFG.supabaseUrl, CFG.supabaseAnonKey, {auth: {persistSession: true, autoRefreshToken: true, detectSessionInUrl: false}}) : null;
let EU = null;                                                    // perfil de quem está logado
const podeEditar = () => !!EU && (EU.papel === 'admin' || EU.papel === 'operador');
const ehAdmin = () => !!EU && EU.papel === 'admin';
const PAPEL_NOME = {admin: 'Admin', operador: 'Operador', gestor: 'Gestor regional', visualizador: 'Visualizador'};
const CHAVES = ['criterios', 'faixas', 'bonus', 'pessoal_MA', 'pessoal_PI', 'servIndex', 'dias', 'hist'];
const NOME_CHAVE = {criterios: 'Critérios e Pesos', faixas: 'Faixas e Fator', bonus: 'Bônus Cenira', pessoal_MA: 'd_Pessoal MA', pessoal_PI: 'd_Pessoal PI', servIndex: 'índice das bases de serviço', dias: 'dias trabalhados', hist: 'histórico de cargas'};
const CHAVES_RESULTADO = ['criterios', 'faixas', 'bonus', 'pessoal_MA', 'pessoal_PI', 'dias'];
const lerChave = k => k === 'pessoal_MA' ? state.pessoal.MA : k === 'pessoal_PI' ? state.pessoal.PI : state[k];
const nuvem = {ver: {}, str: {}, quando: {}};
const BUCKET = 'bases-servico';
const INAT = (Number(CFG.inatividadeMin) || 10) * 60000;

/* ---------- armazenamento: mesma interface do banco local ---------- */
const servPath = k => { const [, uf, mes] = k.split('|'); return `${uf}/${mes}.json.gz`; };
const gz = txt => new Response(new Blob([txt]).stream().pipeThrough(new CompressionStream('gzip'))).blob();
const gunz = blob => new Response(blob.stream().pipeThrough(new DecompressionStream('gzip'))).text();
const naoAchou = e => e && (/not.?found|não encontrado/i.test(e.message || '') || [400, 404].includes(Number(e.statusCode || e.status)));
const DB = {
  async get(k) {
    if (k.startsWith('serv|')) {
      const {data, error} = await sb.storage.from(BUCKET).download(servPath(k));
      if (error) { if (naoAchou(error)) return null; throw error; }
      return desServ(JSON.parse(await gunz(data)));
    }
    if (k.startsWith('ver|')) {
      const {data, error} = await sb.from('versoes').select('dados').eq('id', k.slice(4)).maybeSingle();
      if (error) throw error; return data ? data.dados : null;
    }
    return null;
  },
  async set(k, v) {
    if (v === null || v === undefined) return DB.del(k);
    if (k.startsWith('serv|')) {
      const {error} = await sb.storage.from(BUCKET).upload(servPath(k), await gz(JSON.stringify(serServ(v))), {upsert: true, contentType: 'application/octet-stream'});
      if (error) throw error; return;
    }
    if (k.startsWith('ver|')) {
      const {error} = await sb.from('versoes').upsert({id: k.slice(4), tab: '', dados: v, criado_por: EU.id});
      if (error) throw error;
    }
  },
  async del(k) {
    if (k.startsWith('serv|')) { await sb.storage.from(BUCKET).remove([servPath(k)]); return; }
    if (k.startsWith('ver|')) await sb.from('versoes').delete().eq('id', k.slice(4));
  }
};

/* ---------- gravação das Tabelas Base com controle de edição simultânea ---------- */
let salvarT, salvando = Promise.resolve();
function salvar() {
  verCalc++;
  if (!podeEditar()) return;
  clearTimeout(salvarT);
  salvarT = setTimeout(() => { salvando = salvando.then(gravarNuvem).catch(e => { console.error(e); toast('Não foi possível salvar: ' + e.message, true); }); }, 400);
}
async function gravarNuvem() {
  const mud = CHAVES.filter(k => JSON.stringify(lerChave(k) ?? null) !== nuvem.str[k]);
  if (!mud.length) return;
  let falhou = null;
  for (const k of mud) {
    const valor = lerChave(k) ?? null, s = JSON.stringify(valor), v = nuvem.ver[k];
    const res = v
      ? await sb.from('estado_app').update({valor, versao: v + 1, atualizado_em: new Date().toISOString(), atualizado_por: EU.id}).eq('chave', k).eq('versao', v).select('versao,atualizado_em')
      : await sb.from('estado_app').insert({chave: k, valor, versao: 1, atualizado_por: EU.id}).select('versao,atualizado_em');
    if (res.error || !res.data || !res.data.length) { console.error(k, res.error); falhou = k; continue; }
    nuvem.ver[k] = res.data[0].versao; nuvem.str[k] = s; nuvem.quando[k] = res.data[0].atualizado_em;
  }
  if (falhou) modal(`<h3>Não foi possível salvar</h3><p class="hint">Outra pessoa alterou "${NOME_CHAVE[falhou]}" ao mesmo tempo, ou a conexão caiu. Para não apagar o trabalho de ninguém, recarregue o painel e refaça a última alteração dessa parte.</p><div class="btn-row"><button class="btn btn-p" data-act="recarregar">Recarregar</button></div>`);
  else toast('Salvo');
}
async function carregarNuvem() {
  const {data, error} = await sb.from('estado_app').select('chave,valor,versao,atualizado_em');
  if (error) throw error;
  const st = novoEstado(); st.hist = null;
  (data || []).forEach(r => {
    const k = r.chave; if (!CHAVES.includes(k)) return;
    if (k === 'pessoal_MA') st.pessoal.MA = r.valor; else if (k === 'pessoal_PI') st.pessoal.PI = r.valor; else st[k] = r.valor;
    nuvem.ver[k] = r.versao; nuvem.str[k] = JSON.stringify(r.valor); nuvem.quando[k] = r.atualizado_em;
  });
  return st;
}

/* ---------- auditoria ---------- */
function auditar(acao, detalhe) {
  if (!EU || !sb) return;
  sb.from('auditoria').insert({acao, detalhe: detalhe || null}).then(({error}) => { if (error) console.warn('auditoria', error.message); });
}

/* ---------- resultados publicados (o que Gestor e Visualizador leem) ---------- */
let resumos = [];
const pubCache = new Map();
async function carregarResumos() {
  const {data, error} = await sb.from('resultados_resumo').select('uf,mes,dados,publicado_em');
  if (!error) resumos = data || [];
}
function pubRow(r) {
  const {p, porDia, uf, mes, tate, ...resto} = r;
  return {...resto, porDia: Array.from(porDia), p: p ? {regional: p.regional, seccional: p.seccional, funcao: p.funcao, setor: p.setor, status: p.status} : null};
}
async function publicar(uf, mes, silencioso) {
  const M = await getServ(uf, mes); if (!M) return false;
  const a = apurarUF(M);
  const linhas = a.rows.map(r => ({tate: S(r.tate), regional: S(r.regional).trim().toUpperCase(), dados: pubRow(r)}));
  const resumo = {arquivo: M.arquivo, carregado: M.data, dias: a.dias, diasCalc: a.diasCalc, ultimo: a.ultimo, agentes: linhas.length,
    pend: a.R.pend.map(x => ({kind: x.kind, valor: x.valor, tipos: [...x.tipos], servicos: x.servicos})),
    faixas: state.faixas.rows.filter(f => f.uf === uf), bonus: Object.fromEntries(['D1', 'D2', 'D3'].map(d => [d, state.bonus[d].filter(r => r.uf === uf)]))};
  const {error} = await sb.rpc('publicar_resultados', {p_uf: uf, p_mes: mes, p_linhas: linhas, p_resumo: resumo});
  if (error) { toast('Não foi possível publicar os resultados: ' + error.message, true); return false; }
  pubCache.delete(uf + '|' + mes); await carregarResumos();
  auditar('publicar resultados', {uf, mes, agentes: linhas.length});
  if (!silencioso) { toast(`Resultados de ${uf} ${mesNome(mes)} publicados`); render(); }
  return true;
}
async function despublicar(uf, mes) {
  await sb.from('resultados').delete().eq('uf', uf).eq('mes', mes);
  await sb.from('resultados_resumo').delete().eq('uf', uf).eq('mes', mes);
  pubCache.delete(uf + '|' + mes); await carregarResumos();
}
async function lerPublicado(uf, mes) {
  const rz = resumos.find(x => x.uf === uf && x.mes === mes);
  if (!rz) { pubCache.set(uf + '|' + mes, null); return; }
  const rows = [];
  for (let de = 0; ; de += 1000) {
    const {data, error} = await sb.from('resultados').select('tate,dados').eq('uf', uf).eq('mes', mes).order('tate').range(de, de + 999);
    if (error) throw error;
    data.forEach(x => rows.push({...x.dados, uf, mes, tate: x.tate}));
    if (data.length < 1000) break;
  }
  const d = rz.dados;
  pubCache.set(uf + '|' + mes, {M: {uf, mes, arquivo: d.arquivo}, rows, dias: d.dias, diasCalc: d.diasCalc, ultimo: d.ultimo, R: {pend: d.pend || []}, publicado: rz.publicado_em});
}
function obterAps(ufs, mes) {               // Admin/Operador: calcula da base · Gestor/Visualizador: lê o publicado
  if (podeEditar()) {
    const falta = ufs.filter(u => !servCache.has(servKey(u, mes)));
    if (falta.length) { Promise.all(falta.map(u => getServ(u, mes))).then(() => render()).catch(e => toast('Não foi possível abrir a base: ' + e.message, true)); return null; }
    return ufs.map(u => servCache.get(servKey(u, mes))).filter(Boolean).map(apurarUF);
  }
  const falta = ufs.filter(u => !pubCache.has(u + '|' + mes));
  if (falta.length) { Promise.all(falta.map(u => lerPublicado(u, mes))).then(() => render()).catch(e => toast('Não foi possível ler os resultados: ' + e.message, true)); return null; }
  return ufs.map(u => pubCache.get(u + '|' + mes)).filter(Boolean);
}
const dtBR = iso => iso ? new Date(iso).toLocaleString('pt-BR', {dateStyle: 'short', timeStyle: 'short'}) : '—';
function barraPub(ufs, mes) {
  if (!podeEditar()) {
    const rz = ufs.map(u => resumos.find(x => x.uf === u && x.mes === mes)).filter(Boolean);
    return rz.length ? `<p class="hint" style="margin:-6px 0 10px">Resultados publicados em ${rz.map(x => `${x.uf}: ${dtBR(x.publicado_em)}`).join(' · ')}</p>` : '';
  }
  const ult = Math.max(0, ...CHAVES_RESULTADO.map(k => nuvem.quando[k] ? new Date(nuvem.quando[k]).getTime() : 0));
  const it = ufs.map(u => {
    const rz = resumos.find(x => x.uf === u && x.mes === mes);
    if (!rz) return `<span class="pill p-crit">${u}: não publicado</span>`;
    const velho = ult > new Date(rz.publicado_em).getTime();
    return `<span class="pill ${velho ? 'p-alert' : 'p-ok'}">${u}: publicado ${dtBR(rz.publicado_em)}${velho ? ' · há alterações depois' : ''}</span>`;
  }).join(' ');
  return `<div class="bar" style="margin-top:-4px"><span class="row" style="align-items:center">${it}<span class="hint">Gestores e visualizadores veem a última publicação.</span></span>
    <button class="btn btn-s btn-sm" data-act="publicar" data-ufs="${ufs.join(',')}" data-mes="${mes}">Publicar resultados</button></div>`;
}
function estadoLeitor() {
  const st = novoEstado(); st.hist = [];
  const ord = resumos.slice().sort((a, b) => b.mes.localeCompare(a.mes));
  st.servIndex = ord.map(r => ({uf: r.uf, mes: r.mes, arquivo: r.dados.arquivo, data: dtBR(r.publicado_em), linhas: 0, servicos: 0, agentes: r.dados.agentes}));
  ['MA', 'PI'].forEach(uf => { const r = ord.find(x => x.uf === uf); if (!r) return;
    st.faixas.rows.push(...(r.dados.faixas || []));
    ['D1', 'D2', 'D3'].forEach(d => st.bonus[d].push(...((r.dados.bonus || {})[d] || []))); });
  return st;
}
function sbLeitor() {
  const ult = u => { const r = resumos.filter(x => x.uf === u).sort((a, b) => b.mes.localeCompare(a.mes))[0]; return r ? `${mesNome(r.mes)} · ${dtBR(r.publicado_em).slice(0, 5)}` : '—'; };
  return `<button class="sb-upd" data-act="sbUpd">Atualização de dados <span>${ui.sbUpd ? '▾' : '▸'}</span></button>${ui.sbUpd ? `<div class="sb-updbox"><p>Resultados publicados</p>MA — ${ult('MA')}<br>PI — ${ult('PI')}</div>` : ''}`;
}

/* ---------- usuário logado, senha, saída ---------- */
function marcarAtividade() { localStorage.setItem('campanha_ultima_atividade', String(Date.now())); }
async function sair(inativo) {
  try { await sb.auth.signOut(); } catch (e) {}
  localStorage.removeItem('campanha_ultima_atividade');
  location.replace('index.html' + (inativo ? '#inativo' : ''));
}
function montarUsuario() {
  const nome = S(EU.nome) || EU.email, p = nome.trim().split(/\s+/);
  $('#sbUser').innerHTML = `<div class="sb-av">${esc((p[0][0] + (p[1] ? p[1][0] : '')).toUpperCase())}</div><div class="sb-un"><b>${esc(nome)}</b><span>${PAPEL_NOME[EU.papel]}${EU.papel === 'gestor' ? ' · ' + esc(EU.uf || '') + ' ' + esc(EU.regional || '') : ''}</span></div>
    <div class="sb-ub"><button class="lnk" data-act="trocarSenha">Trocar senha</button> · <button class="lnk" data-act="sair">Sair</button></div>`;
  ['importar', 'base', 'erros'].forEach(v => { const b = document.querySelector(`.sb-item[data-view="${v}"]`); if (b) b.style.display = podeEditar() ? '' : 'none'; });
  const bu = document.querySelector('.sb-item[data-view="usuarios"]'); if (bu) bu.style.display = ehAdmin() ? '' : 'none';
  const sg = $('#secGestao'); if (sg) sg.style.display = ehAdmin() ? '' : 'none';
  $('#hdrInfo').lastChild.textContent = 'Acesso protegido · ' + PAPEL_NOME[EU.papel];
}
function formSenha() {
  modal(`<h3>Trocar senha</h3><div class="mgrid"><label class="fld">Nova senha (mínimo 8)<input type="password" id="ns1" autocomplete="new-password"></label><label class="fld">Repita<input type="password" id="ns2" autocomplete="new-password"></label></div>
    <div class="btn-row"><button class="btn btn-s" data-act="fechar">Cancelar</button><button class="btn btn-p" data-act="salvarSenha">Salvar</button></div>`);
}
async function salvarSenha() {
  const a = $('#ns1').value, b = $('#ns2').value;
  if (a.length < 8) { toast('A senha precisa ter pelo menos 8 caracteres.', true); return; }
  if (a !== b) { toast('As senhas não são iguais.', true); return; }
  const {error} = await sb.auth.updateUser({password: a});
  if (error) { toast('Não foi possível trocar a senha: ' + error.message, true); return; }
  fechar(); toast('Senha alterada'); auditar('trocou a senha');
}

/* ---------- aba Usuários (só Admin) ---------- */
let usuarios = null, auditLista = null;
async function carregarUsuarios() {
  const [u, a] = await Promise.all([sb.from('perfis').select('*').order('email'), sb.from('auditoria').select('quando,usuario,acao,detalhe').order('quando', {ascending: false}).limit(100)]);
  usuarios = u.error ? [] : u.data; auditLista = a.error ? [] : a.data; render();
}
function regionaisDe(uf) {
  return [...new Set((state.pessoal[uf] ? state.pessoal[uf].rows : []).map(r => S(r.regional).trim().toUpperCase()).filter(r => r && !SEM_INFO(r) && r !== 'INATIVO'))].sort();
}
function vUsuarios() {
  if (!ehAdmin()) return '<div class="msg-apuracao">Acesso só do Admin.</div>';
  if (!usuarios) { carregarUsuarios(); return '<div class="msg-apuracao">Carregando usuários…</div>'; }
  const opt = (lst, v) => lst.map(([k, l]) => `<option value="${esc(k)}" ${k === (v || '') ? 'selected' : ''}>${esc(l)}</option>`).join('');
  const email = id => (usuarios.find(x => x.id === id) || {}).email || '—';
  return `<div class="alerta al-info"><span>ℹ</span><span><b>Para incluir alguém:</b> Supabase → Authentication → Users → <b>Invite user</b> (e-mail da pessoa). Ela recebe o link e cria a senha. Depois, aqui, escolha o perfil e marque <b>Ativo</b>. Usuário novo entra bloqueado.</span></div>
  <div class="tbox"><table><thead><tr><th>E-mail</th><th>Nome</th><th>Perfil</th><th>UF</th><th>Regional (Gestor)</th><th>Ativo</th><th></th></tr></thead><tbody>
  ${usuarios.map(u => { const eu = u.id === EU.id, dis = eu ? 'disabled' : '';
    return `<tr><td>${esc(u.email)}</td><td><input id="u_nome_${u.id}" value="${esc(u.nome)}" ${dis} style="width:160px"></td>
    <td><select id="u_papel_${u.id}" ${dis}>${opt(Object.entries(PAPEL_NOME), u.papel)}</select></td>
    <td><select id="u_uf_${u.id}" ${dis}>${opt([['', '—'], ['MA', 'MA'], ['PI', 'PI']], u.uf)}</select></td>
    <td><select id="u_reg_${u.id}" ${dis}>${opt([['', '—'], ...['MA', 'PI'].flatMap(uf => regionaisDe(uf).map(r => [r, uf + ' · ' + r]))], S(u.regional).toUpperCase())}</select></td>
    <td><input type="checkbox" id="u_ativo_${u.id}" ${u.ativo ? 'checked' : ''} ${dis}></td>
    <td>${eu ? '<span class="hint">você</span>' : `<button class="btn btn-vd btn-sm" data-act="usrSalvar" data-id="${u.id}">Salvar</button>`}</td></tr>`; }).join('')}
  </tbody></table></div>
  <p class="hint">Gestor regional precisa de UF e regional (a mesma escrita da d_Pessoal). Para tirar o acesso de alguém, desmarque Ativo. Para apagar de vez: Supabase → Authentication → Users.</p>
  <div class="sec" style="margin-top:1rem">Últimas ações registradas</div>
  <div class="tbox"><table><thead><tr><th>Quando</th><th>Usuário</th><th>Ação</th><th>Detalhe</th></tr></thead><tbody>
  ${(auditLista || []).map(a => `<tr><td>${dtBR(a.quando)}</td><td>${esc(email(a.usuario))}</td><td>${esc(a.acao)}</td><td class="wrap">${esc(a.detalhe ? JSON.stringify(a.detalhe).slice(0, 160) : '')}</td></tr>`).join('') || '<tr><td colspan="4" class="vazio">Nenhuma ação registrada.</td></tr>'}
  </tbody></table></div>`;
}
async function salvarUsuario(id) {
  const g = k => $(`#u_${k}_${id}`), papel = g('papel').value, uf = g('uf').value || null, reg = g('reg').value || null;
  if (papel === 'gestor' && (!uf || !reg)) { toast('Gestor regional precisa de UF e regional.', true); return; }
  const novo = {nome: g('nome').value.trim() || null, papel, uf, regional: papel === 'gestor' ? reg : null, ativo: g('ativo').checked};
  const {error} = await sb.from('perfis').update(novo).eq('id', id);
  if (error) { toast('Não foi possível salvar: ' + error.message, true); return; }
  auditar('alterou usuário', {email: (usuarios.find(x => x.id === id) || {}).email, ...novo});
  toast('Usuário salvo'); usuarios = null; render();
}

/* ---------- início ---------- */
async function iniciarNuvem() {
  if (window.top !== window.self) { document.body.innerHTML = ''; return; }
  if (!sb || /SEU-PROJETO/.test(CFG.supabaseUrl || '')) { document.body.innerHTML = '<p style="padding:2rem;font-family:Arial">Painel não configurado: preencha app/config.js.</p>'; return; }
  const {data: {session}} = await sb.auth.getSession();
  if (!session) { location.replace('index.html'); return; }
  const ult = Number(localStorage.getItem('campanha_ultima_atividade')) || 0;
  if (ult && Date.now() - ult > INAT) { await sair(true); return; }
  marcarAtividade();
  ['click', 'keydown'].forEach(ev => document.addEventListener(ev, marcarAtividade, {passive: true}));
  setInterval(() => { if (Date.now() - (Number(localStorage.getItem('campanha_ultima_atividade')) || 0) > INAT) sair(true); }, 30000);
  sb.auth.onAuthStateChange(ev => { if (ev === 'SIGNED_OUT') location.replace('index.html'); });
  const logo = document.querySelector('.sb-logo img'), semLogo = () => { logo.remove(); document.querySelector('.logo-txt').style.display = 'block'; };
  if (logo) { if (logo.complete && !logo.naturalWidth) semLogo(); else logo.addEventListener('error', semLogo); }
  const {data: perfil, error} = await sb.from('perfis').select('*').eq('id', session.user.id).maybeSingle();
  if (error || !perfil || !perfil.ativo) {
    document.body.innerHTML = `<div style="font-family:Arial;padding:3rem;max-width:520px;margin:auto"><h3>Acesso aguardando liberação</h3><p style="margin:12px 0;color:#555">O seu usuário ainda não foi liberado pelo administrador do painel. Fale com ele e tente de novo depois.</p><button id="bSair" style="padding:8px 16px">Sair</button></div>`;
    document.getElementById('bSair').addEventListener('click', () => sair(false)); return;
  }
  EU = perfil;
  loading(true, 'Carregando dados…');
  try {
    await carregarResumos();
    if (podeEditar()) {
      state = await carregarNuvem();
      state.dias = state.dias || {}; state.servIndex = state.servIndex || [];
      await semearHist();
    } else state = estadoLeitor();
  } catch (e) { console.error(e); toast('Não foi possível carregar os dados: ' + e.message, true); if (!state) state = podeEditar() ? novoEstado() : estadoLeitor(); }
  finally { loading(false); }
  if (!podeEditar()) ui.view = 'painel';
  if (EU.papel === 'gestor' && EU.uf) ui.pp.uf = EU.uf;
  montarUsuario(); render();
}

/* =====================================================================
   EVENTOS
   ===================================================================== */
let cargaTipo = null;
document.addEventListener('click', async e => {
  const b = e.target.closest('[data-act],[data-view],[data-sub]'); if (!b || b.disabled) return;
  if (b.dataset.view) { ui.view = b.dataset.view; ui.sel = null; render(); return; }
  if (b.dataset.sub && !b.dataset.act) { ui.sub = b.dataset.sub; ui.sel = null; render(); return; }
  const a = b.dataset.act, uf = b.dataset.uf;
  switch (a) {
    case 'sair': sair(false); break;
    case 'trocarSenha': formSenha(); break;
    case 'salvarSenha': salvarSenha(); break;
    case 'recarregar': location.reload(); break;
    case 'usrSalvar': salvarUsuario(b.dataset.id); break;
    case 'publicar': { loading(true, 'Publicando resultados…'); try { for (const u of b.dataset.ufs.split(',')) await publicar(u, b.dataset.mes, true); toast('Resultados publicados'); } finally { loading(false); render(); } break; }
    case 'toggleSb': $('#sidebar').classList.toggle('recolhida'); $('#main').classList.toggle('expandido'); break;
    case 'irSub': ui.view = 'base'; ui.sub = b.dataset.sub; ui.sel = null; render(); break;
    case 'ppUf': ui.pp.uf = b.dataset.v; ui.pp.reg = ''; ui.pp.pg = 0; ui.sel = null; render(); break;
    case 'ppRk': ui.pp.rk = b.dataset.v; ui.pp.pg = 0; render(); break;
    case 'ppPg': ui.pp.pg = Math.max(0, +b.dataset.p); render(); break;
    case 'agDet': agDet(b.dataset.uf, b.dataset.tate); break;
    case 'extrairCenira': extrairCenira(); break;
    case 'diasReset': delete state.dias[b.dataset.k]; salvar(); render(); break;
    case 'errNivel': ui.err.nivel = ui.err.nivel === b.dataset.v ? '' : b.dataset.v; render(); break;
    case 'errF': ui.err[b.dataset.f] = b.dataset.v; render(); break;
    case 'errAbrir': ui.err.aberto = ui.err.aberto === b.dataset.id ? null : b.dataset.id; render(); break;
    case 'errBloco': ui.view = 'base'; ui.sub = b.dataset.sub || 'cri'; if (b.dataset.b) ui.bloco = b.dataset.b; ui.sel = null; render(); break;
    case 'errPes': ui.view = 'base'; ui.sub = 'pes' + uf; ui.pes[uf].nivel = b.dataset.n; ui.pes[uf].pg = 0; ui.sel = null; render(); break;
    case 'errAg': ui.pp.mes = ui.err.mes; agDet(uf, b.dataset.tate); break;
    case 'errCad': { const x = (ui.errLista || [])[+b.dataset.i]; if (!x) break; formPessoa(x.uf); const pp = x.pessoa;
      [['tate', pp.tate], ['nome', pp.nome], ['cng', pp.cng], ['cod', pp.cod]].forEach(([k, v]) => { if ($('#p_' + k) && v) $('#p_' + k).value = v; }); break; }
    case 'errDesfazer': { const bl = b.dataset.b, i = +b.dataset.i, r = state.criterios[bl][i];
      if (r && ehDecisao(r) && confirm('Desfazer esta decisão do operador?')) { auditar('desfez decisão', {bloco: bl, valor: S(r.retorno || r.juncao || r.sigla)}); state.criterios[bl].splice(i, 1); marcarEdicao('cri'); salvar(); render(); toast('Decisão desfeita'); } break; }
    case 'errExtrair': errExtrair(); break;
    case 'selPend': { const k = b.dataset.k, n = b.dataset.n; ui.sel = ui.sel && ui.sel.k === k && ui.sel.n === n ? null : {k, n}; render(); break; }
    case 'bloco': ui.bloco = b.dataset.b; render(); break;
    case 'uf': ui.uf = uf; render(); break;
    case 'pg': ui.pes[uf].pg += +b.dataset.d; render(); break;
    case 'carregar': cargaTipo = b.dataset.tipo; $('#arq').value = ''; $('#arq').click(); break;
    case 'fechar': fechar(); break;
    case 'confirmar': confirmar(); break;
    case 'extrairPes': extrairPes(uf); break;
    case 'extrairCri': extrairCri(); break;
    case 'extrairFai': extrairFai(); break;
    case 'extrairBon': extrairBon(); break;
    case 'bkpFull': if (!ehAdmin()) break; auditar('baixou backup completo'); backupCompleto(); break;
    case 'histF': ui.hist.f = b.dataset.v; render(); break;
    case 'histBaixar': baixarVersao(b.dataset.id); break;
    case 'histRestaurar': restaurarVersao(b.dataset.id); break;
    case 'histResumo': resumoServ(b.dataset.id); break;
    case 'sbUpd': ui.sbUpd = !ui.sbUpd; render(); break;
    case 'bkpExp': { if (!ehAdmin()) break; auditar('baixou backup das Tabelas Base'); const a2 = document.createElement('a'); a2.href = URL.createObjectURL(new Blob([JSON.stringify({...state, hist: null})], {type: 'application/json'})); a2.download = `backup-campanha-ceneged-${dataArq()}.json`; a2.click(); break; }
    case 'bkpImp': if (!ehAdmin()) break; $('#arqJson').value = ''; $('#arqJson').click(); break;
    case 'addLinha': {
      const bl = b.dataset.b, arr = blocos()[bl];
      const nov = {A1: {sigla: '', tipo: '', setor: '', valido: 'S'}, A2: {uf: ui.uf, sigla: '', tipo: '', setor: '', peso: ''}, A21: {uf: ui.uf, chave: '', per: 'U', regional: '', sec: '', peso: ''},
        B1: {nota: '', desc: '', situacao: '', valido: 's', letra: '', juncao: ''}, B11: {retorno: '', prod: 's'}, FX: {uf: ui.uf, faixa: '', qtd: '', fator: ''},
        D1: {uf: ui.uf, chave: '', valor: '', bonus: ''}, D2: {uf: ui.uf, chave: '', valor: '', bonus: ''}, D3: {uf: ui.uf, chave: '', valor: '', bonus: ''}}[bl];
      formLinha(bl, nov); break;
    }
    case 'salvarLinha': salvarLinha(); break;
    case 'delLinha': { const arr = blocos()[b.dataset.b]; if (confirm('Remover esta linha incluída no painel?')) { arr.splice(+b.dataset.i, 1); salvar(); render(); } break; }
    case 'addPes': formPessoa(uf); break;
    case 'salvarPessoa': salvarPessoa(uf); break;
    case 'hist': verHist(uf, b.dataset.id); break;
    case 'confirmarServ': confirmarServ(); break;
    case 'servSel': ui.serv = {uf, mes: b.dataset.mes}; ui.sel = null; if (b.dataset.ir) ui.view = 'importar'; render(); break;
    case 'servDel': removerMes(uf, b.dataset.mes); break;
    case 'decidir': decidir(b.dataset.kind, b.dataset.valor, b.dataset.sn); break;
    case 'extrairAg': extrairAg(); break;
    case 'extrairDiv': extrairDiv(); break;
  }
});
document.addEventListener('change', async e => {
  const t = e.target, d = t.dataset;
  if (t.id === 'arq') {
    const f = t.files[0]; if (!f) return;
    loading(true, 'Abrindo arquivo…');
    try {
      if (cargaTipo.startsWith('serv')) {
        const rows = await XLSX.read(await f.arrayBuffer(), (t, p) => loading(true, `${t} ${Math.round(p * 100)}%`));
        loading(true, 'Recalculando pelas Tabelas Base…'); await new Promise(r => setTimeout(r, 0));
        previaServico(prepServico(cargaTipo.slice(4), rows, f.name)); return;
      }
      const rows = await lerArquivo(f);
      const p = {pesMA: () => prepPessoal('MA', rows, f.name), pesPI: () => prepPessoal('PI', rows, f.name), cri: () => prepCriterios(rows, f.name), fai: () => prepFaixas(rows, f.name), bon: () => prepBonus(rows, f.name)}[cargaTipo]();
      previa(p);
    } catch (err) { toast(err.message || 'Não foi possível ler o arquivo.', true); console.error(err); }
    finally { loading(false); }
    return;
  }
  if (t.id === 'arqJson') {
    const f = t.files[0]; if (!f) return;
    try { await importarBackup(await f.text()); } catch (err) { toast(err.message || 'Arquivo de backup inválido.', true); console.error(err); }
    return;
  }
  if (d.actChange === 'status') {
    const r = state.pessoal[d.uf].rows.find(x => x.id === d.id); if (!r) return;
    (r.hist = r.hist || []).push({data: hoje(), de: S(r.status), para: t.value, origem: 'manual'}); r.status = t.value; marcarEdicao('pes' + d.uf); salvar(); render(); return;
  }
  if (d.actChange === 'errMes') { ui.err.mes = t.value; ui.err.aberto = null; render(); return; }
  if (d.actChange === 'pp') { ui.pp[d.f] = t.value; ui.pp.pg = 0; render(); return; }
  if (d.actChange === 'dias' && podeEditar()) { const v = String(t.value).trim(); if (v === '') delete state.dias[d.k]; else { const n = toNum(v); if (isNaN(n) || n <= 0 || n > DIAS_MES) { toast('Informe os dias trabalhados, de 0 a 21,5 (ex.: 10,75).', true); render(); return; } state.dias[d.k] = n; } salvar(); render(); return; }
  if (d.actChange === 'pesF') { ui.pes[d.uf][d.f] = t.value; ui.pes[d.uf].pg = 0; render(); return; }
  if (['simLeit', 'simD1', 'simD2', 'simD3', 'simReg'].includes(t.id)) {
    ui.sim.leit = $('#simLeit').value === '1'; if ($('#simD1')) { ui.sim.d1 = $('#simD1').checked; ui.sim.d2 = $('#simD2').checked; ui.sim.d3 = $('#simD3').checked; ui.sim.reg = $('#simReg').value; }
    render(); return;
  }
  if (d.b && d.i !== undefined && d.k) {
    const arr = blocos()[d.b], r = arr[+d.i]; if (!r) return;
    const v = validar(d.t, t.value); if (v === undefined) { renderFoco(); return; }
    r[d.k] = v; marcarEdicao(TAB_DE_BLOCO(d.b)); salvar(); renderFoco();
  }
});
document.addEventListener('input', e => {
  const t = e.target;
  if (t.id === 'ppQ') { ui.pp.q = t.value; ui.pp.pg = 0; clearTimeout(t._t); t._t = setTimeout(renderFoco, 200); }
  if (t.id === 'pesQ') { ui.pes[t.dataset.uf].q = t.value; ui.pes[t.dataset.uf].pg = 0; renderFoco(); }
  if (t.id === 'simPts') { ui.sim.pontos = t.value; clearTimeout(t._t); t._t = setTimeout(renderFoco, 250); }
});
document.addEventListener('keydown', e => { if (e.key === 'Escape' && $('#ov').classList.contains('on')) fechar(); });

function validar(tipo, raw) {
  const s = String(raw).trim();
  if (tipo === 'sel' || tipo === 'txt') return raw;
  if (s === '') return '';
  if (tipo === 'peso' && s === '**') return '**';
  const n = toNum(s);
  if (isNaN(n) || n < 0) { toast('Valor inválido. Use um número.', true); return undefined; }
  if (tipo === 'fator') { if (!/^\d+([.,]\d{1,2})?$/.test(s)) { toast('Fator K em reais com até 2 casas (ex.: 0,02).', true); return undefined; } return Math.round(n * 100) / 100; }
  if (tipo === 'pct') return +(n / 100).toPrecision(12);
  return n;
}

/* ---------- formulários ---------- */
const CAMPOS_LINHA = {
  A1: [['sigla', 'Sigla'], ['tipo', 'Tipo de serviço'], ['setor', 'Setor'], ['valido', 'Serviço válido', ['S', 'N']]],
  A2: [['uf', 'Estado', ['MA', 'PI']], ['sigla', 'Sigla'], ['tipo', 'Tipo de serviço'], ['setor', 'Setor'], ['peso', 'Peso (número ou **)']],
  A21: [['uf', 'Estado', ['MA', 'PI']], ['per', 'Perímetro', ['R', 'U']], ['regional', 'Regional'], ['sec', 'Seccional (como vem na base)'], ['peso', 'Peso']],
  B1: [['nota', 'Nota (ex.: A01)'], ['desc', 'Descrição'], ['situacao', 'Situação (LIDO / Ñ LIDO)'], ['valido', 'Serviço válido', ['s', 'n']]],
  B11: [['retorno', 'Retorno de campo (exatamente como vem na base)'], ['prod', 'Produtividade', ['s', 'n']]],
  FX: [['uf', 'Estado', ['MA', 'PI']], ['faixa', 'Faixa (ex.: Faixa06)'], ['qtd', 'Pontos mínimos'], ['fator', 'Fator K (R$, 2 casas)']],
  D1: [['uf', 'Estado', ['MA', 'PI']], ['chave', 'Regional'], ['valor', 'Meta CNL (%)'], ['bonus', 'Bônus (ex.: + 30%)']],
  D2: [['uf', 'Estado', ['MA', 'PI']], ['chave', 'Faixa'], ['valor', 'Qntd. até'], ['bonus', 'Bônus (ex.: + 40%)']],
  D3: [['uf', 'Estado', ['MA', 'PI']], ['chave', 'Faixa'], ['valor', 'Qntd. até'], ['bonus', 'Bônus (ex.: + 30%)']]
};
function formLinha(bl, nov) {
  pendente = {tipo: 'linha', bl};
  modal(`<h3>Nova linha</h3><div class="mgrid">${CAMPOS_LINHA[bl].map(([k, l, o]) => `<label class="fld">${l}${o ? `<select id="f_${k}">${o.map(x => `<option ${x === nov[k] ? 'selected' : ''}>${x}</option>`).join('')}</select>` : `<input id="f_${k}" value="${esc(nov[k])}">`}</label>`).join('')}</div>
    <div class="btn-row"><button class="btn btn-s" data-act="fechar">Cancelar</button><button class="btn btn-p" data-act="salvarLinha">Incluir</button></div>`);
}
function salvarLinha() {
  const bl = pendente.bl, r = {_novo: true};
  for (const [k, l] of CAMPOS_LINHA[bl]) {
    let v = $('#f_' + k).value;
    if (['qtd', 'peso'].includes(k) && !(bl === 'A2' && v.trim() === '**')) { v = validar('num', v); if (v === undefined) return; }
    if (k === 'fator') { v = validar('fator', v); if (v === undefined) return; }
    if (k === 'valor') { v = validar(bl === 'D1' ? 'pct' : 'num', v); if (v === undefined) return; }
    r[k] = v;
  }
  if (bl === 'A21') r.chave = S(r.per) + S(r.sec);
  if (bl === 'B1') { r.letra = S(r.nota).slice(0, 1); r.juncao = S(r.nota) + ' - ' + S(r.desc); }
  blocos()[bl].push(r); marcarEdicao(TAB_DE_BLOCO(bl)); fechar(); salvar(); render(); toast('Linha incluída');
}
function formPessoa(uf) {
  modal(`<h3>Cadastrar agente · d_Pessoal ${uf}</h3><div class="mgrid">${PES_COLS.map(([k, l]) => `<label class="fld">${l}${k === 'tate' ? ' *' : ''}${k === 'status' ? `<select id="p_${k}">${STATUS_LISTA.map(s => `<option>${s}</option>`).join('')}</select>` : `<input id="p_${k}" value="${k === 'uf' ? uf : ''}">`}</label>`).join('')}</div>
    <p class="hint" style="margin-top:8px">* Matrícula TATE obrigatória e única. É a ligação com a base de serviço.</p>
    <div class="btn-row"><button class="btn btn-s" data-act="fechar">Cancelar</button><button class="btn btn-p" data-act="salvarPessoa" data-uf="${uf}">Cadastrar</button></div>`);
}
function salvarPessoa(uf) {
  const r = Object.fromEntries(PES_COLS.map(([k]) => [k, $('#p_' + k).value]));
  if (!r.tate.trim()) { toast('Informe a Matrícula TATE.', true); return; }
  if (state.pessoal[uf].rows.some(x => S(x.tate).trim() === r.tate.trim())) { toast('Essa Matrícula TATE já existe.', true); return; }
  if (!r.nome.trim()) { toast('Informe o nome.', true); return; }
  state.pessoal[uf].rows.push({id: uid(), ...r, hist: [{data: hoje(), de: '', para: r.status, origem: 'manual'}], ausente: false, manual: true});
  marcarEdicao('pes' + uf); fechar(); salvar(); render(); toast('Agente cadastrado');
}
function verHist(uf, id) {
  const r = state.pessoal[uf].rows.find(x => x.id === id); if (!r) return;
  const h = r.hist || [];
  modal(`<h3>Histórico de status</h3><p class="hint">${esc(r.nome)} · TATE ${esc(r.tate) || '—'}</p>
    <div class="tbox" style="margin-top:10px"><table><thead><tr><th>Data</th><th>De</th><th>Para</th><th>Origem</th></tr></thead><tbody>${h.slice().reverse().map(x => `<tr><td>${esc(x.data)}</td><td>${esc(x.de) || '—'}</td><td>${esc(x.para)}</td><td>${x.origem === 'carga' ? 'Carga de planilha' : 'Alteração manual'}</td></tr>`).join('') || '<tr><td colspan="4" class="vazio">Sem registros</td></tr>'}</tbody></table></div>
    <div class="btn-row"><button class="btn btn-s" data-act="fechar">Fechar</button></div>`);
}

/* =====================================================================
   INÍCIO
   ===================================================================== */
iniciarNuvem();
