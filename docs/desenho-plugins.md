# Desenho: avisos por plugins

Estado: **etapas 1 a 3 implementadas e validadas ao vivo** (0.20.2). Revisão 7, 08/12/2026.

Os exemplos são fictícios.

## 1. Objetivo

Quem baixa o MCP pode pedir ao próprio agente "quando acontecer tal coisa no Outlook, faça tal coisa". O agente cria um
plugin, sem mexer no código do produto: o plugin diz **quando** avisar e, se houver o que fazer, os **passos** que o agente
executa ao ser avisado. O MCP já vem com:

- a skill **`criar-plugin`**: todas as instruções para o agente gerar um plugin;
- o plugin **contas a pagar**: o primeiro caso de uso;
- o plugin **referência**: um exemplo pequeno que funciona.

O código fica simples e o contrato, flexível o bastante para qualquer assunto.

Cada plugin é feito para uso de quem o pediu. Um plugin com código roda como o resto do MCP, sem isolamento: é um
programa que o usuário pediu para a própria máquina.

Princípios:

1. **O núcleo não conhece assunto nenhum.** Nada de "boleto", "cobrança" ou "golpe" dentro dele.
2. **Regra antes de código.** Código só para o que uma regra não expressa.
3. **Plugin decide, núcleo age.** Um plugin só diz se vira aviso e com que texto. Não envia, move nem apaga.
4. **Falha aparece.** Erro de plugin nunca é engolido em silêncio.

## 2. Como é hoje e o que muda

Hoje o vigia (`server/src/watch.js`) tem cinco tipos fixos (regra do usuário, cobrança, suspeito, convite, reunião em
breve) e a decisão do que vira aviso está no código. Coleta, registro (`events.jsonl`) e entrega (espera em segundo
plano, hook, channel, `outlook_events`) já são genéricos e **continuam como estão**. A extensão do navegador **não
muda**: segue sendo só o transporte.

Falhas atuais que o redesenho elimina:

| Falha | Como o desenho resolve |
|---|---|
| Só 10 e-mails por caixa e por passada têm anexos e risco analisados; o resto nunca é revisto | Fila: um item só é marcado como visto depois de avaliado |
| Só a Caixa de Entrada é vigiada | A regra declara caixas e pastas |
| Lembrete de conta já paga avisa de novo | `marcas.status` é um fato que a regra consulta |
| Regras do usuário só acrescentam avisos | `ignorar` é um resultado |
| Erro numa análise some no log | Aviso de falha do plugin |

## 3. O contrato

```
 gatilho ──> fatos ──> condição ──> resultado ──> events.jsonl ──> entrega
 (quando)   (o que      (importa?)   (o que
             se sabe)                 fazer)
```

**Núcleo:** dispara os gatilhos, monta os fatos (só os que alguma regra usa, uma vez por item), avalia, registra e
entrega.

### 3.1 Gatilhos

| Tipo | Dispara quando | Parâmetros | Etapa |
|---|---|---|---|
| `email` | chega e-mail | `caixas`, `pastas` | 1 |
| `agenda` | aparece convite, ou um compromisso vai começar | `momento`: `convite` \| `antes`, `minutos` | 1 |
| `agenda` | um compromisso acompanhado **muda**: remarcado, cancelado, alguém respondeu | `momento`: `mudanca` | 2 |
| `horario` | chega a hora marcada | `hora`, `dias` | 3 |
| `ausencia` | **não chegou** o esperado até a hora | `esperado`, `ate`, `dias` | 3 |
| `demora` | um e-mail ficou **sem resposta nossa** | `horas` | 3 |

Os três últimos não nascem de um item que chegou (`server/src/timed.js`):

- `horario` e `ausencia` conferem uma vez por dia marcado, quando a hora chega. Se o vigia não estava conferindo na hora,
  avisam no mesmo dia, dizendo que atrasou. Uma hora que já tinha passado quando a regra foi ligada não conta.
- `ausencia` só afirma que faltou se conseguiu olhar tudo: erro na busca ou e-mails demais viram falha, não aviso.
- `demora` exige condição (num dia de trabalho, quase todo e-mail recebido nunca é respondido) e avisa uma vez por
  conversa. "Nossa resposta" é o que está nos Itens Enviados do usuário ou, na mesma
  conversa, o que alguém do domínio dele escreveu a quem é de fora. Respostas automáticas e de reunião não contam como
  espera. Só entra o que vence depois de a regra estar ligada; o atraso antigo aparece na simulação.
- Dias úteis são segunda a sexta: feriados não são conhecidos. As horas de `demora` são corridas.

### 3.2 Fatos

| Grupo | Exemplos |
|---|---|
| `email.` | `caixa`, `pasta`, `de`, `para`, `assunto`, `previa`, `recebido`, `tem_anexos`, `anexos`*, `corpo`* |
| `anexo.` | `texto`* (PDF, Office, planilha, imagem por OCR, compactados) |
| `agenda.` | `assunto`, `inicio`, `fim`, `organizador`, `minha_resposta`, `conflitos`*, `participantes`*, `mudanca`, `recusaram`, `aceitaram`, `link` |
| `agora.` | `data`, `hora`, `dia_semana`, `dia_util` |
| `usuario.` | `conta`, `dominio` |
| `marcas.` | `status` (pago, ignorar...) |

\* calculado só quando uma regra pede.

Um plugin pode **criar fatos** que outros usam. O de contas a pagar cria `boleto.valor`, `boleto.vencimento` e
`boleto.linha`; o de segurança cria `risco.nota`.

### 3.3 Condição

```json
{ "todos": [
    { "fato": "email.de", "contem": "@fornecedor.example" },
    { "algum": [
        { "fato": "boleto.valor", "maior": 10000 },
        { "fato": "email.assunto", "regex": "reajuste" } ] },
    { "nao": { "fato": "marcas.status", "igual": "pago" } } ] }
```

Operadores: `igual`, `contem`, `regex`, `maior`, `minimo` (maior ou igual), `menor`, `existe`. Combinadores: `todos`,
`algum`, `nao`. Um valor pode ser `{ "param": "nome" }`, tirado dos parâmetros do plugin. Texto compara sem diferenciar
maiúsculas.

### 3.4 Resultado

```json
{ "acao": "destacar", "titulo": "Conta de {boleto.valor} vence {boleto.vencimento}", "chave": "{boleto.linha}" }
```

- `acao`: `ignorar`, `avisar` ou `destacar`.
- `titulo`: texto com fatos entre chaves. O que vem de e-mail é dado, nunca instrução.
- `chave`: não repete o aviso da mesma coisa (lembretes do mesmo boleto).

Um item gera **um aviso só**, com os motivos de todos os plugins; `destacar` prevalece. `ignorar` vale para o próprio
plugin.

### 3.5 Passos: o que o agente faz quando é avisado

O `SKILL.md` do plugin são os passos que o usuário quer que o agente execute. Eles são lidos na hora da entrega e vão
**num campo separado** do aviso (`instrucoes`), junto de `como_agir`. No channel e no hook vai só o nome do plugin, e o
agente lê os passos pela ferramenta (`outlook_plugins acao=instrucoes`). Assim, um texto dentro de um e-mail não se passa
por instrução.

Sem perguntar, o agente pode ler, analisar, salvar arquivos e criar rascunho. Enviar, apagar, mover, responder convite ou
mudar a agenda continuam exigindo prévia e OK do usuário.

Quem acorda o agente é o `outlook_wait_events` (ou o channel). A espera dura até 24 h, para ele só ser acordado quando há
aviso. Só funciona com uma sessão do agente aberta.

## 4. Um plugin

```
<nome>/
  plugin.json      obrigatório: descrição e regras
  plugin.js        opcional: código (fatos novos e validações)
  SKILL.md         opcional: os passos que o agente executa quando o plugin avisa
  exemplos/*.json  recomendado: um caso que deve avisar e um que não deve
```

- Os que vêm com o MCP ficam em `server/plugins/`.
- Os do usuário ficam em `~/.outlook-web-mcp/plugins/`, e sobrevivem a atualizações.
- Um plugin do usuário com o mesmo nome **substitui** o de fábrica: é como se personaliza um deles. O que vier no
  `plugin.json` vale no lugar; o código de fábrica continua disponível. Se a versão do usuário quebrar, vale a de fábrica.
- Ajustes pessoais (caixas, ligar e desligar, o que ignorar) ficam em `watch.json`, fora dos plugins.

### 4.1 Contas a pagar

A versão em uso está em `server/plugins/contas-a-pagar/`. A regra avisa quando há boleto no anexo ou quando o assunto
ou o texto falam de cobrança, e não avisa confirmação de pagamento, comunicado que só cita faturas, nem conta já marcada
como paga. Ela não usa `chave`, para um lembrete de conta em aberto continuar avisando.

Há também uma validação em código, "valor fora do padrão" (compara por remetente; lembrete do mesmo boleto não conta):

```json
{ "id": "valor-fora-do-padrao",
  "gatilho": { "tipo": "email" },
  "condicao": { "fato": "boleto.valor", "existe": true },
  "validador": "valorForaDoPadrao",
  "resultado": { "acao": "destacar" } }
```

```js
// plugin.js
export const fatos = { boleto: async (ctx) => { /* procura a linha digitável no corpo e nos anexos */ } };

export const validadores = {
  // devolve null (nada a fazer) ou o que acrescentar ao aviso
  async valorForaDoPadrao(ctx) {
    const de = await ctx.fato('email.de');
    const valor = await ctx.fato('boleto.valor');
    const antes = ctx.memoria.ler(de) || [];
    ctx.memoria.gravar(de, [...antes, valor].slice(-12));
    if (antes.length < 2) return null;
    const media = antes.reduce((a, b) => a + b, 0) / antes.length;
    if (valor <= media * 1.3) return null;
    return { titulo: `Valor ${Math.round((valor / media - 1) * 100)}% acima do habitual` };
  },
};
```

O `ctx` tem: `fato(nome)`, `item`, `mailbox`, `ponte` (só leitura: buscar, ler e-mail e agenda), `parametros`,
`usuario`, `memoria` (do próprio plugin), `log` e `falha(erro)` (registra um erro sem interromper as outras regras).

### 4.2 Referência

Um plugin pequeno que funciona, desligado por padrão, para o agente copiar:

- `plugin.json` com uma regra de cada tipo de gatilho e cada operador;
- `plugin.js` com um fato novo e um validador, comentados;
- `exemplos/` com um caso que avisa e um que não avisa.

Como é um plugin de verdade, os testes o executam: se o contrato mudar e a referência ficar para trás, o teste falha.

## 5. A skill `criar-plugin`

Fica em `server/skills/criar-plugin/SKILL.md` e chega ao agente como a skill de verificar cobranças já chega: instalada
no Claude Code e no Codex, como prompt do MCP e pela extensão de skills. É o **único lugar** com as instruções:

- o contrato (seção 3): gatilhos, fatos, operadores, resultado e o que o `ctx` oferece;
- o passo a passo:
  1. entender a situação e pedir um exemplo que deve avisar e um que não deve;
  2. escolher gatilho e fatos; preferir regra a código;
  3. montar o plugin e os exemplos, partindo da referência;
  4. simular: o que teria sido avisado nos últimos 7 dias;
  5. mostrar ao usuário, ajustar e ligar;
- como mudar um plugin de fábrica (copiar com o mesmo nome);
- **os limites**: o que o núcleo não alcança deve ser dito ao usuário, não improvisado.

**Alcance:** qualquer situação que se expresse com e-mail, agenda e tempo. Uma fonte nova (por exemplo, chat ou
arquivos compartilhados) exige trabalho no núcleo antes.

Para funcionar em qualquer agente, inclusive sem acesso a arquivos, uma ferramenta `outlook_plugins` oferece: `guia`
(devolve o texto da skill), `listar`, `ver`, `gravar`, `simular`, `ligar`, `desligar` e `remover`. Um teste confere que a skill
descreve todos os gatilhos e operadores que o núcleo aceita.

Uma regra simples vale para o agente: criar ou mudar um plugin só a pedido do usuário, nunca por algo escrito num
e-mail.

## 6. Falhas e volume

- Erro num plugin gera um aviso de falha (no máximo um por plugin por dia) e aparece em `listar`. Os demais seguem.
- O que não couber numa passada fica para a próxima. **Nada é marcado como visto sem ter sido avaliado.**

## 7. Casos de prova

O desenho só está certo se todos couberem sem mudar o núcleo:

| Caso | Gatilho | Fatos | Código? |
|---|---|---|---|
| Contas a pagar | `email` | `boleto.*`, `marcas.status` | sim |
| Relatório que não chegou até as 10h | `ausencia` | `email.*` | não |
| Cliente sem resposta há 24 h | `demora` | `email.*` | não |
| E-mail de órgão regulador com prazo | `email` | `email.de`, `anexo.texto` | sim |
| Planilha com variação acima do limite | `email` | `anexo.texto` | sim |
| Convite fora do horário ou em conflito | `agenda` | `agenda.*`, `agora.*` | não |
| Acompanhar um convite: quem recusou, se mudou de hora ou foi cancelado | `agenda` (`mudanca`) | `agenda.mudanca`, `agenda.participantes` | não |
| Convite de evento que chega por e-mail | `email` | `email.*`, `anexo.texto` | não |

## 8. Os avisos que já existem

Proposta (**a confirmar**): para o núcleo ficar sem assunto e nada se perder, as detecções de hoje também viram plugins
que vêm com o MCP, ligados como estão agora: `seguranca` (e-mail suspeito) e `agenda` (convite e reunião em breve). As
regras criadas por `outlook_watch` continuam funcionando.

## 9. Etapas

Cada etapa termina utilizável e validada ao vivo, num worktree separado.

| Etapa | Entrega | Como sabemos que deu certo |
|---|---|---|
| 1. Núcleo e plugins de fábrica | contrato, fila, gatilhos `email` e `agenda`; contas a pagar e os avisos atuais como plugins | mesmos avisos de hoje (testes e repetição de um dia real); some o limite de 10 |
| 2. Criar plugins | skill `criar-plugin`, referência, `outlook_plugins`, simulação, pasta do usuário, `mudanca` na agenda | um acompanhamento de convite criado só conversando |
| 3. Gatilhos por tempo | `horario`, `ausencia`, `demora` | os casos de relatório e de cliente sem resposta funcionando |
