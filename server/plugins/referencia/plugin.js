// Código de um plugin: só o que uma regra não expressa. Duas exportações, ambas opcionais.
// Cada função recebe o ctx: fato(nome), item, mailbox, ponte (só leitura), parametros, usuario, memoria, log, falha(erro).
// Prefira ctx.fato('email.assunto') a ctx.item: assim os exemplos testam o código sem Outlook.

// fatos: cria um grupo novo ("pedido"), calculado uma vez por item e só quando alguma regra pede.
export const fatos = {
  pedido: async (ctx) => {
    const texto = `${await ctx.fato('email.assunto')} ${await ctx.fato('email.previa')}`;
    const numero = /pedido\s*n?[º°.]?\s*(\d+)/i.exec(texto)?.[1];
    const valor = /R\$\s*([\d.]+,\d{2})/.exec(texto)?.[1];
    return { numero, valor: valor ? Number(valor.replaceAll('.', '').replace(',', '.')) : undefined };
  },
};

// validadores: chamados quando a condição da regra já bateu. Devolvem null (não avisar) ou { titulo, linhas }.
export const validadores = {
  // memoria é um arquivo próprio do plugin, que dura entre as conferências
  async pedidoRepetido(ctx) {
    const numero = await ctx.fato('pedido.numero');
    const id = await ctx.fato('email.id');
    const antes = ctx.memoria.ler(numero);
    ctx.memoria.gravar(numero, antes || id);
    return antes && antes !== id ? { titulo: `Pedido ${numero} já tinha chegado antes` } : null;
  },
};
