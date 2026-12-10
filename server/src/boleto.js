// Leitura de boletos a partir de texto (PDF/HTML/corpo do e-mail), sem depender do layout:
// encontra linhas digitáveis, valida os dígitos verificadores e decodifica banco, vencimento e valor.
//  - Bancário (47 dígitos): AAABC.CCCCX DDDDD.DDDDDY EEEEE.EEEEEZ K UUUUVVVVVVVVVV
//  - Arrecadação/concessionárias (48 dígitos, começa com 8): 4 blocos de 11 + DV.

const mod10 = (s) => {
  let sum = 0, w = 2;
  for (let i = s.length - 1; i >= 0; i--) { let p = +s[i] * w; sum += p > 9 ? Math.floor(p / 10) + (p % 10) : p; w = w === 2 ? 1 : 2; }
  return (10 - (sum % 10)) % 10;
};
const mod11 = (s, { bank = true } = {}) => {
  let sum = 0, w = 2;
  for (let i = s.length - 1; i >= 0; i--) { sum += +s[i] * w; w = w === 9 ? 2 : w + 1; }
  const r = sum % 11;
  if (bank) { const d = 11 - r; return d === 0 || d === 10 || d === 11 ? 1 : d; }
  return r === 0 || r === 1 ? 0 : 11 - r;     // arrecadação
};

const BANKS = { '001': 'Banco do Brasil', '033': 'Santander', '041': 'Banrisul', '077': 'Inter', '104': 'Caixa', '208': 'BTG Pactual',
  '237': 'Bradesco', '260': 'Nubank', '336': 'C6', '341': 'Itaú', '422': 'Safra', '748': 'Sicredi', '756': 'Sicoob', '745': 'Citibank' };

const iso = (d) => d.toISOString().slice(0, 10);
const addDays = (base, n) => { const d = new Date(base); d.setUTCDate(d.getUTCDate() + n); return d; };

// Fator de vencimento: base 07/10/1997; ao chegar em 9999 (21/02/2025) recomeçou em 1000 (22/02/2025).
// Escolhe a data do ciclo mais próximo de hoje.
function dueFromFactor(f, today = new Date()) {
  if (!f) return null;
  const c1 = addDays(Date.UTC(1997, 9, 7), f);
  const c2 = f >= 1000 ? addDays(Date.UTC(2025, 1, 22), f - 1000) : null;
  if (!c2) return iso(c1);
  return Math.abs(c2 - today) < Math.abs(c1 - today) ? iso(c2) : iso(c1);
}

export function parseBancario(d) {
  if (!/^\d{47}$/.test(d)) return null;
  const f1 = d.slice(0, 10), f2 = d.slice(10, 21), f3 = d.slice(21, 32), k = d[32], fator = +d.slice(33, 37), valor = +d.slice(37, 47);
  const fieldsOk = mod10(f1.slice(0, 9)) === +f1[9] && mod10(f2.slice(0, 10)) === +f2[10] && mod10(f3.slice(0, 10)) === +f3[10];
  const barcode = d.slice(0, 4) + k + d.slice(33, 47) + f1.slice(4, 9) + f2.slice(0, 10) + f3.slice(0, 10);
  const generalOk = mod11(barcode.slice(0, 4) + barcode.slice(5)) === +k;
  if (!fieldsOk || !generalOk) return { tipo: 'bancario', linha: d, valido: false };
  const bank = d.slice(0, 3);
  return { tipo: 'bancario', linha: d, valido: true, banco: bank, banco_nome: BANKS[bank] || null,
    vencimento: dueFromFactor(fator), valor: valor / 100, codigo_barras: barcode };
}

export function parseArrecadacao(d) {
  if (!/^8\d{47}$/.test(d)) return null;
  const blocks = [0, 1, 2, 3].map((i) => d.slice(i * 12, i * 12 + 12));
  const ref = d[2];
  const useMod10 = ref === '6' || ref === '7';
  const dv = (s) => (useMod10 ? mod10(s) : mod11(s, { bank: false }));
  const blocksOk = blocks.every((b) => dv(b.slice(0, 11)) === +b[11]);
  const barcode = blocks.map((b) => b.slice(0, 11)).join('');
  const generalOk = dv(barcode.slice(0, 3) + barcode.slice(4)) === +barcode[3];
  if (!blocksOk || !generalOk) return { tipo: 'arrecadacao', linha: d, valido: false };
  const effective = ref === '6' || ref === '8';        // 6/8 = valor efetivo; 7/9 = valor de referência
  return { tipo: 'arrecadacao', linha: d, valido: true, segmento: d[1], valor: effective ? +barcode.slice(4, 15) / 100 : null,
    vencimento: null, codigo_barras: barcode };
}

const fmtLinha = (b) => (b.tipo === 'bancario'
  ? `${b.linha.slice(0, 5)}.${b.linha.slice(5, 10)} ${b.linha.slice(10, 15)}.${b.linha.slice(15, 21)} ${b.linha.slice(21, 26)}.${b.linha.slice(26, 32)} ${b.linha[32]} ${b.linha.slice(33)}`
  : [0, 1, 2, 3].map((i) => `${b.linha.slice(i * 12, i * 12 + 11)}-${b.linha[i * 12 + 11]}`).join(' '));

// Procura boletos no texto: em cada linha, junta "palavras" numéricas consecutivas até formar 47/48 dígitos válidos.
export function findBoletos(text) {
  const found = new Map();
  // dígitos de URLs (rastreamento, imagens) não são boleto: visto ao vivo em newsletters ("boletos" de R$ 4,5 mi a 86,9 mi)
  const lines = String(text || '').replace(/\r/g, '').replace(/<?\b(https?:\/\/|www\.)[^\s<>\]]+>?/gi, ' ').split('\n');
  for (let li = 0; li < lines.length; li++) {
    // linha atual + a seguinte (linhas digitáveis às vezes quebram em duas)
    const pair = lines[li] + ' ' + (lines[li + 1] || '');
    const toks = pair.split(/\s+/).map((t) => t.replace(/[.\-]/g, '')).filter((t) => /^\d+$/.test(t));
    const add = (acc) => {
      const b = acc.length === 47 ? parseBancario(acc) : parseArrecadacao(acc);
      if (b?.valido && !found.has(b.linha)) found.set(b.linha, { ...b, linha_formatada: fmtLinha(b) });
    };
    for (let i = 0; i < toks.length; i++) {
      let acc = '';
      for (let j = i; j < toks.length && acc.length < 48; j++) {
        acc += toks[j];
        if (acc.length === 47 || acc.length === 48) add(acc);
      }
    }
    // Texto de OCR: um caractere vizinho pode virar dígito grudado ("|23792..." → "123792..."). Desliza janelas de
    // 47/48 dígitos sobre os dígitos da linha; os dígitos verificadores impedem falso positivo.
    const digits = pair.replace(/\D/g, '');
    if (digits.length >= 47 && digits.length <= 400) {
      // Com muitos dígitos (extratos, tabelas, CSV) os verificadores ainda deixam passar acaso (visto ao vivo: extratos virando
      // "boletos" de milhões e uma planilha virando guia sem valor): nesta busca solta, só valor plausível e, se bancário,
      // banco conhecido. A linha escrita por inteiro continua sendo achada acima, com ou sem valor.
      const loose = (acc) => { const b = acc.length === 47 ? parseBancario(acc) : parseArrecadacao(acc);
        if (b?.valido && b.valor > 0 && b.valor <= 1e6 && (b.tipo === 'arrecadacao' || BANKS[b.banco])) add(acc); };
      for (let i = 0; i + 47 <= digits.length; i++) { loose(digits.slice(i, i + 47)); if (i + 48 <= digits.length) loose(digits.slice(i, i + 48)); }
    }
  }
  // Vencimento escrito no documento (fallback, ex. arrecadação): primeira data após "Vencimento".
  const m = /vencimento[^\d]{0,40}(\d{2})[./](\d{2})[./](\d{4})/i.exec(text || '');
  const venc = m ? `${m[3]}-${m[2]}-${m[1]}` : null;
  return [...found.values()].map((b) => ({ ...b, vencimento: b.vencimento || venc, vencimento_texto: venc || undefined }));
}
