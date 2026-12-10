// Remove do corpo (texto) o histórico citado de respostas/encaminhamentos: economiza tokens em conversas longas.
// Corta no primeiro separador de citação reconhecido e descarta linhas iniciadas por ">".
const CUTS = [
  /^[ \t]*_{20,}[ \t]*$/m,                                                    // separador do Outlook
  /^[ \t]*-{3,}[ \t]*(Original Message|Mensagem original|Forwarded message|Mensagem encaminhada)[ \t]*-{3,}/im,
  /^[ \t]*\*?(De|From):\*?[ \t]+.+\n[ \t]*\*?(Enviad[oa](?: em)?|Sent|Data|Date):\*?[ \t]+/im,
  /^[ \t]*Em .{6,200}(escreveu|wrote):[ \t]*$/im,
  /^[ \t]*On .{6,200}wrote:[ \t]*$/im,
];

export function stripQuotes(text) {
  // O OWA devolve CRLF, e o "." do regex não casa com \r: sem normalizar, o padrão "De:/Enviada em:" não era achado.
  const src = String(text || '').replace(/\r\n?/g, '\n');
  let cut = src.length, rule = null;
  for (const re of CUTS) {
    const m = re.exec(src);
    if (m && m.index < cut && m.index > 0) { cut = m.index; rule = re.source.slice(0, 30); }
  }
  const kept = src.slice(0, cut).split('\n').filter((l) => !/^[ \t]*>/.test(l)).join('\n').replace(/\s+$/, '');
  return { text: kept, removed_chars: src.replace(/\s+$/, '').length - kept.length, cut_at: rule ? cut : undefined };
}
