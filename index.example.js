const { chromium } = require('playwright');
const { spawnSync } = require('child_process');
const path = require('path');
const fs = require('fs');
const readline = require('readline');

const CONFIG = {
  userDataDir: path.join(__dirname, '.owa-session'),
  outlookUrl: 'https://outlook.office.com/mail/',
  // Pessoa que recebe os pedidos de "de acordo" (aparece como destinatária nos e-mails que você
  // ou sua gerente enviam). A busca usa `participants:` para pegar os dois casos.
  destinatario: 'aprovador@suaempresa.com.br',
  // Busca ampla no Outlook (sem o sufixo, pois o assunto varia: "De acordo de negócios GMUD",
  // "De acordo de negócios - GMUD", "De acordo de negócios Livre"). Quem valida o sufixo é o assuntoRegex.
  assuntosBusca: ['de acordo de negocios'],
  assuntoRegex: /de\s*acordo\s*de\s*neg[oó]cios\s*[-–—:]?\s*(gmud|livre)/i,
  // Título da tabela (primeira linha): serve de âncora quando o rótulo "Registro de origem" não existe.
  tituloTabelaRegex: /UAT\s*-\s*Implanta[cç][aã]o/i,
  labelRegistroOrigem: /registro\s*de\s*origem/i,
  regexLinhaDemanda: /^(user\s*story\s*)?\d{4,}/i,
  outputDir: path.join(__dirname, 'output'),
  // A conversa só entra no PPTX se o aprovador aparecer como remetente ("De:") em alguma mensagem
  // do histórico. Isso descarta os "de acordo" de outras BOs em que você só está em cópia.
  // Aceita "Nome Sobrenome" e também com nome do meio, como "Nome Do Meio Sobrenome".
  remetenteAprovador: /nome\s+(?:\S+\s+)*?sobrenome|aprovador@suaempresa\.com\.br/i,

  // TEMPOS DE ESPERA (ms) do fluxo "Encaminhar". Se algum e-mail ainda vier sem as demandas,
  // aumente estes valores (principalmente registroOrigem, corpoEstabilizar e aposRascunhoAbrir).
  tempos: {
    botaoEncaminhar: 15000,
    rascunhoAbrir: 12000,
    aposRascunhoAbrir: 3000, // pausa fixa logo depois que o rascunho de encaminhamento abre
    tabelaAparecer: 20000,
    corpoEstavelPor: 2500,
    corpoEstabilizar: 30000,
    registroOrigem: 30000,
    rodadasExpansao: 4,
  },
  templatePptx: path.join(__dirname, 'templates', 'release_para_dev.pptx'),
  gerarPptxScript: path.join(__dirname, 'gerar_pptx.py'),
  // Defina GMUD_PYTHON com o caminho do seu python.exe se "python" não estiver no PATH.
  pythonBin: process.env.GMUD_PYTHON || (process.platform === 'win32' ? 'python' : 'python3'),
};

const MESES_PT = [
  'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
  'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro',
];

function formatarMesAno(data) {
  const mes = MESES_PT[data.getMonth()];
  const anoCurto = String(data.getFullYear()).slice(-2);
  return `${mes}/${anoCurto}`;
}

function getIntervaloMesAnterior() {
  const agora = new Date();

  const mesEscolhido = parseInt(process.env.GMUD_MES, 10);
  if (mesEscolhido >= 1 && mesEscolhido <= 12) {
    let ano = parseInt(process.env.GMUD_ANO, 10);
    if (!ano) ano = mesEscolhido > agora.getMonth() + 1 ? agora.getFullYear() - 1 : agora.getFullYear();
    return { inicio: new Date(ano, mesEscolhido - 1, 1), fim: new Date(ano, mesEscolhido, 0) };
  }

  const inicio = new Date(agora.getFullYear(), agora.getMonth() - 1, 1);
  const fim = new Date(agora.getFullYear(), agora.getMonth(), 0);
  return { inicio, fim };
}

function formatarDataOWA(data) {
  const dd = String(data.getDate()).padStart(2, '0');
  const mm = String(data.getMonth() + 1).padStart(2, '0');
  const yyyy = data.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function aguardarEnter(mensagem) {
  return new Promise((resolve) => {
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    rl.question(mensagem, () => {
      rl.close();
      resolve();
    });
  });
}

function extrairLinhasDeHtml(html) {
  const texto = html
    .replace(/<li[^>]*>/gi, '\n• ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&');

  // Algumas tabelas trazem todas as demandas na mesma linha (sem <br>/<p>): quebra antes de
  // cada "123456 - " ou "User Story 123456: ", sem separar "User Story" do número.
  const iniciaDemanda = /(?<!story)\s+(?=(?:user\s*story\s*)?\d{5,}\s*[:\-–]\s)/i;

  return texto
    .split('\n')
    .map((l) => l.replace(/^•\s*/, '').trim())
    .filter(Boolean)
    .flatMap((l) => {
      const partes = l.split(iniciaDemanda);
      // Palavra solta antes do 1º número ("LIVRE 728548 - ...", "Sustentação 751257: ...") fica junto dele.
      if (partes.length > 1 && !/\d{5,}\s*[:\-–]\s/.test(partes[0])) {
        partes.splice(0, 2, `${partes[0]} ${partes[1]}`);
      }
      return partes;
    })
    .map((l) => l.trim())
    .filter(Boolean);
}

async function abrirOutlookELogar(context) {
  const page = context.pages()[0] || (await context.newPage());
  await page.goto(CONFIG.outlookUrl, { waitUntil: 'domcontentloaded' });

  await aguardarEnter(
    '\n>> Se for necessário, faça login manualmente (usuário/senha/MFA) na janela aberta.\n' +
      '>> Quando a caixa de entrada estiver carregada, volte aqui e pressione ENTER para continuar...\n'
  );

  return page;
}

function localizarCaixaBusca(page) {
  return page.locator(
    [
      'input[aria-label*="pesquis" i]',
      'input[aria-label*="search" i]',
      'input[placeholder*="pesquis" i]',
      'input[placeholder*="search" i]',
      'input[role="searchbox"]',
      '[role="searchbox"]',
    ].join(', ')
  );
}

async function buscarEmails(page, silencioso = false) {
  const intervaloMes = getIntervaloMesAnterior();
  const dataInicio = formatarDataOWA(intervaloMes.inicio);
  const dataFim = formatarDataOWA(intervaloMes.fim);

  const filtroAssunto = CONFIG.assuntosBusca.map((a) => `subject:"${a}"`).join(' OR ');
  const query = `(${filtroAssunto}) participants:${CONFIG.destinatario} (received:${dataInicio}..${dataFim} OR sent:${dataInicio}..${dataFim})`;

  const caixaBusca = localizarCaixaBusca(page);

  await caixaBusca.first().waitFor({ state: 'visible', timeout: 30000 });
  await caixaBusca.first().click();

  await page.keyboard.press('Control+A');
  await page.keyboard.press('Backspace');

  await caixaBusca.first().pressSequentially(query, { delay: 30 });
  await page.waitForTimeout(500);
  await page.keyboard.press('Enter');

  await page.waitForTimeout(4000);

  const itens = page.locator('[role="option"]');
  let total = await itens.count();

  if (total === 0) {
    const botaoBuscar = page.locator(
      'button[aria-label*="pesquis" i], button[aria-label*="search" i], button[title*="pesquis" i], button[title*="search" i]'
    );
    if (await botaoBuscar.count()) {
      await botaoBuscar.first().click();
      await page.waitForTimeout(4000);
      total = await itens.count();
    }
  }

  if (!silencioso) console.log(`\nEncontrados ${total} e-mail(s) com os critérios de busca.`);

  return { total, intervaloMes };
}

function extrairAssuntoDoTextoDaLista(textoLinha) {
  const linhas = textoLinha.split('\n').map((l) => l.trim()).filter(Boolean);
  return linhas.find((l) => CONFIG.assuntoRegex.test(l)) || null;
}

async function buscarTabelaEmContextos(contextos) {
  let htmlConteudo = '';
  const labelsEncontrados = [];
  let totalLinhasVistas = 0;
  let htmlSemRotulo = ''; // candidato quando a linha não tem o rótulo "Registro de origem"
  let linhaAlvo = null;
  let linhaSemRotulo = null;

  for (const ctx of contextos) {
    let linhas = [];
    try {
      linhas = await ctx.locator('table tr').all();
    } catch {
      continue;
    }
    totalLinhasVistas += linhas.length;

    for (const linha of linhas) {
      const celulas = linha.locator('td, th');
      const qtdCelulas = await celulas.count().catch(() => 0);
      if (qtdCelulas === 0) continue;

      // 1) com rótulo: "Registro de origem" na célula da esquerda, lista na da direita
      if (qtdCelulas >= 2) {
        const label = (await celulas.nth(0).innerText().catch(() => '')).trim();
        if (label) labelsEncontrados.push(label);
        if (label && CONFIG.labelRegistroOrigem.test(label)) {
          htmlConteudo = await celulas.nth(1).innerHTML();
          linhaAlvo = linha;
          break;
        }
      }

      // 2) sem rótulo (célula da esquerda vazia, com outro texto ou ausente): a última célula
      //    da linha começa com uma demanda ("745772 - ..." ou "User Story 745772 - ...")
      if (!htmlSemRotulo) {
        const textoUltima = (await celulas.nth(qtdCelulas - 1).innerText().catch(() => '')).trim();
        const primeiraLinha = textoUltima.split('\n').map((l) => l.trim()).find(Boolean) || '';
        if (CONFIG.regexLinhaDemanda.test(primeiraLinha)) {
          htmlSemRotulo = await celulas.nth(qtdCelulas - 1).innerHTML();
          linhaSemRotulo = linha;
        }
      }
    }
    if (htmlConteudo) break;
  }

  if (!htmlConteudo && htmlSemRotulo) {
    htmlConteudo = htmlSemRotulo;
    linhaAlvo = linhaSemRotulo;
  }

  return { htmlConteudo, labelsEncontrados, totalLinhasVistas, linhaAlvo };
}

async function buscarRegistroOrigemViaTexto(contextos) {
  for (const ctx of contextos) {
    let texto = '';
    try {
      texto = await ctx.locator('body').innerText();
    } catch {
      continue;
    }

    const linhas = texto.split('\n').map((l) => l.trim());
    const idxRotulo = linhas.findIndex(
      (l) => CONFIG.labelRegistroOrigem.test(l) && l.length <= 40
    );

    if (idxRotulo !== -1) {
      const demandas = [];
      for (let i = idxRotulo + 1; i < linhas.length; i++) {
        const linha = linhas[i];
        if (!linha) break;
        if (!CONFIG.regexLinhaDemanda.test(linha)) break;
        demandas.push(linha);
      }
      if (demandas.length > 0) return demandas;
    }

    // sem rótulo: parte do título "UAT - Implantação ..." e pega as linhas de demanda depois dele
    let idxTitulo = linhas.findIndex((l) => CONFIG.tituloTabelaRegex.test(l));
    if (idxTitulo === -1) {
      // sem rótulo e sem título: começa na primeira linha que parece uma demanda
      const idxPrimeira = linhas.findIndex((l) => CONFIG.regexLinhaDemanda.test(l.split('\t').pop().trim()));
      if (idxPrimeira === -1) continue;
      idxTitulo = idxPrimeira - 1;
    }

    const porTitulo = [];
    for (let i = idxTitulo + 1; i < linhas.length; i++) {
      const trecho = linhas[i].split('\t').pop().trim();
      if (CONFIG.regexLinhaDemanda.test(trecho)) {
        porTitulo.push(trecho);
      } else if (porTitulo.length > 0 && trecho) {
        break;
      }
    }
    if (porTitulo.length > 0) return porTitulo;
  }
  return [];
}

function construirEstrategiasBotao(nomesPt, nomesEn) {
  const alternativasPt = nomesPt.join('|');
  const alternativasEn = nomesEn.join('|');
  const regexPt = new RegExp(`^\\s*(${alternativasPt})\\s*$`, 'i');
  const regexEn = new RegExp(`^\\s*(${alternativasEn})\\s*$`, 'i');
  return [
    { desc: `role=menuitem name=/${alternativasPt}/i (exato)`, build: (ctx) => ctx.getByRole('menuitem', { name: regexPt }) },
    { desc: `role=button name=/${alternativasPt}/i (exato)`, build: (ctx) => ctx.getByRole('button', { name: regexPt }) },
    { desc: `role=menuitem name=/${alternativasEn}/i (exato)`, build: (ctx) => ctx.getByRole('menuitem', { name: regexEn }) },
    { desc: `role=button name=/${alternativasEn}/i (exato)`, build: (ctx) => ctx.getByRole('button', { name: regexEn }) },
    { desc: `texto exato "${nomesPt[0]}"`, build: (ctx) => ctx.getByText(regexPt, { exact: true }) },
  ];
}

async function localizarEmContextos(contexts, estrategias) {
  for (const ctx of contexts) {
    for (const { desc, build } of estrategias) {
      const alvo = build(ctx).first();
      const qtd = await alvo.count().catch(() => 0);
      if (qtd > 0) {
        return { alvo, desc };
      }
    }
  }
  return null;
}

const ESTRATEGIAS_ENCAMINHAR = construirEstrategiasBotao(['encaminhar'], ['forward']);
const ESTRATEGIAS_ENVIAR = construirEstrategiasBotao(['enviar'], ['send']);
const ESTRATEGIAS_DESCARTAR = construirEstrategiasBotao(['descartar', 'excluir rascunho'], ['discard', 'delete draft']);
const ESTRATEGIAS_FECHAR = construirEstrategiasBotao(['fechar'], ['close']);
const ESTRATEGIAS_CONFIRMAR = construirEstrategiasBotao(['ok', 'sim'], ['ok', 'yes']);

async function confirmarDescarteSeAparecer(page) {
  for (let tentativa = 0; tentativa < 5; tentativa++) {
    const botaoOk = await localizarEmContextos(todosOsContextos(page), ESTRATEGIAS_CONFIRMAR);
    if (botaoOk) {
      await botaoOk.alvo.click({ timeout: 3000 }).catch(() => {});
      await page.waitForTimeout(500);
      return true;
    }
    await page.waitForTimeout(300);
  }
  return false;
}

function todosOsContextos(page) {
  const frames = page.frames().filter((f) => f !== page.mainFrame());
  return [...frames, page];
}

async function cliqueNativo(alvo) {
  const elementHandle = await alvo.elementHandle().catch(() => null);
  if (!elementHandle) return false;
  try {
    await elementHandle.evaluate((el) => el.click());
    return true;
  } catch {
    return false;
  } finally {
    await elementHandle.dispose().catch(() => {});
  }
}

const ESTRATEGIAS_MOSTRAR_ANTERIOR = [
  { desc: 'texto "..." (três pontos, conteúdo citado colapsado)', build: (ctx) => ctx.getByText(/^\s*\.{3}\s*$/) },
  {
    desc: 'aria-label "mostrar/show" + "anterior/trimmed/previous"',
    build: (ctx) =>
      ctx.locator(
        '[aria-label*="mostrar" i][aria-label*="anterior" i], [aria-label*="show" i][aria-label*="trimmed" i], [aria-label*="show" i][aria-label*="previous" i], [aria-label*="mostrar" i][aria-label*="conteúdo" i]'
      ),
  },
];

async function expandirTodoConteudoColapsado(page, maxCliques = 30) {
  let cliques = 0;
  for (let tentativa = 0; tentativa < maxCliques; tentativa++) {
    let achou = null;
    for (const ctx of todosOsContextos(page)) {
      for (const { build } of ESTRATEGIAS_MOSTRAR_ANTERIOR) {
        const alvo = build(ctx).first();
        if (await alvo.count().catch(() => 0)) {
          achou = alvo;
          break;
        }
      }
      if (achou) break;
    }
    if (!achou) break;

    let clicou = await achou
      .click({ timeout: 1500 })
      .then(() => true)
      .catch(() => false);
    if (!clicou) clicou = await cliqueNativo(achou);
    if (!clicou) break;

    cliques += 1;
    await esperarCorpoEstabilizar(page, { estavelPorMs: 800, timeoutMs: 5000 });
  }
  return cliques > 0;
}

async function esperarTabelaCarregar(page, timeoutMs = 10000, intervaloMs = 400) {
  const inicio = Date.now();
  while (Date.now() - inicio < timeoutMs) {
    for (const ctx of todosOsContextos(page)) {
      const qtd = await ctx.locator('table tr').count().catch(() => 0);
      if (qtd > 0) return true;
    }
    await page.waitForTimeout(intervaloMs);
  }
  return false;
}

async function esperarBotaoEncaminhar(page, timeoutMs = CONFIG.tempos.botaoEncaminhar) {
  const inicio = Date.now();
  while (Date.now() - inicio < timeoutMs) {
    const encontrado = await localizarEmContextos(todosOsContextos(page), ESTRATEGIAS_ENCAMINHAR);
    if (encontrado) return encontrado;
    await page.waitForTimeout(500);
  }
  return null;
}

async function medirCorpo(page) {
  let texto = 0;
  let linhas = 0;
  for (const ctx of todosOsContextos(page)) {
    try {
      texto += (await ctx.locator('body').innerText({ timeout: 2000 })).length;
      linhas += await ctx.locator('table tr').count();
    } catch {
    }
  }
  return `${texto}|${linhas}`;
}

async function esperarCorpoEstabilizar(
  page,
  { estavelPorMs = CONFIG.tempos.corpoEstavelPor, timeoutMs = CONFIG.tempos.corpoEstabilizar } = {}
) {
  const inicio = Date.now();
  let ultima = await medirCorpo(page);
  let desde = Date.now();
  while (Date.now() - inicio < timeoutMs) {
    await page.waitForTimeout(300);
    const atual = await medirCorpo(page);
    if (atual !== ultima) {
      ultima = atual;
      desde = Date.now();
    } else if (Date.now() - desde >= estavelPorMs) {
      return true;
    }
  }
  return false;
}

async function esperarRegistroOrigem(page, timeoutMs = CONFIG.tempos.registroOrigem) {
  const inicio = Date.now();
  while (Date.now() - inicio < timeoutMs) {
    for (const ctx of todosOsContextos(page)) {
      const qtd = await ctx
        .locator('table tr td, table tr th')
        .filter({ hasText: CONFIG.labelRegistroOrigem })
        .count()
        .catch(() => 0);
      if (qtd > 0) return true;
      const qtdTitulo = await ctx
        .locator('table tr td, table tr th')
        .filter({ hasText: CONFIG.tituloTabelaRegex })
        .count()
        .catch(() => 0);
      if (qtdTitulo > 0) return true;
      const qtdDemandas = await ctx
        .locator('table tr td, table tr th')
        .filter({ hasText: /(?:user\s*story\s*)?\d{4,}\s*[:\-]\s*\S/i })
        .count()
        .catch(() => 0);
      if (qtdDemandas > 0) return true;
    }
    await page.waitForTimeout(500);
  }
  return false;
}

// Leva o painel de leitura (e qualquer área rolável) para o topo, onde ficam o cabeçalho e o início do e-mail.
// Em "Itens Enviados" o Outlook abre a conversa rolada até o fim (assinatura e botões Responder/Encaminhar).
async function rolarPainelParaTopo(page) {
  for (let tentativa = 0; tentativa < 2; tentativa++) {
    for (const ctx of todosOsContextos(page)) {
      await ctx
        .evaluate(() => {
          const els = [document.scrollingElement, ...document.querySelectorAll('*')];
          for (const el of els) {
            if (el && el.scrollHeight > el.clientHeight + 20) el.scrollTop = 0;
          }
        })
        .catch(() => {});
    }
    await page.waitForTimeout(700);
  }
}

async function rolarCorpoParaCarregar(page) {
  for (const destino of ['fim', 'topo']) {
    for (const ctx of todosOsContextos(page)) {
      await ctx
        .evaluate((d) => {
          const els = [document.scrollingElement, ...document.querySelectorAll('*')];
          for (const el of els) {
            if (el && el.scrollHeight > el.clientHeight + 50) el.scrollTop = d === 'fim' ? el.scrollHeight : 0;
          }
        }, destino)
        .catch(() => {});
    }
    await page.waitForTimeout(500);
  }
}

async function lerRemetentesDoRascunho(contextos) {
  const remetentes = [];
  for (const ctx of contextos) {
    let texto = '';
    try {
      texto = await ctx.locator('body').innerText({ timeout: 3000 });
    } catch {
      continue;
    }
    const linhas = texto.split('\n').map((l) => l.trim());
    for (let i = 0; i < linhas.length; i++) {
      const m = linhas[i].match(/^(?:De|From)\s*:\s*(.*)$/i);
      if (!m) continue;
      let valor = m[1].trim();
      if (!valor) valor = (linhas.slice(i + 1).find(Boolean) || '').trim();
      if (valor && !remetentes.includes(valor)) remetentes.push(valor);
    }
  }
  return remetentes;
}

// Tira o print do e-mail original (pedido de "de acordo") dentro do rascunho de Encaminhar, que já traz
// o histórico expandido: rola até a tabela e captura a região dela com o cabeçalho (De/Enviada/Para) logo acima.
// Funciona mesmo quando o pedido foi enviado pela gerente e o usuário só está em cópia (não está em Itens Enviados).
async function capturarPrintPedidoNoRascunho(page, linhaTabela, indice) {
  try {
    const tabela = linhaTabela.locator('xpath=ancestor::table[1]');

    // A tabela costuma ser mais larga que o painel: encaixa na largura disponível (o rascunho é descartado depois).
    await tabela
      .evaluate((t) => {
        t.style.width = '100%';
        t.style.maxWidth = '100%';
        t.querySelectorAll('td, th').forEach((c) => {
          c.style.whiteSpace = 'normal';
          c.style.wordBreak = 'break-word';
        });
      })
      .catch(() => {});

    await tabela.scrollIntoViewIfNeeded({ timeout: 3000 }).catch(() => {});
    await page.waitForTimeout(800);
    const box = await tabela.boundingBox();
    if (!box) return null;

    // Área visível do e-mail (corpo do rascunho): evita pegar a barra de ferramentas e as abas do Outlook.
    const vp = page.viewportSize() || { width: 1280, height: 720 };
    let area = { x: 0, y: 0, width: vp.width, height: vp.height };
    try {
      const handle = await tabela.elementHandle();
      const frame = await handle.ownerFrame();
      let caixaArea = null;
      if (frame && frame !== page.mainFrame()) {
        const frameEl = await frame.frameElement();
        caixaArea = await frameEl.boundingBox();
      } else {
        const rolavel = await tabela.evaluateHandle((t) => {
          let el = t.parentElement;
          while (el && el !== document.body) {
            const cs = getComputedStyle(el);
            if (['auto', 'scroll'].includes(cs.overflowY) && el.scrollHeight > el.clientHeight + 5) return el;
            el = el.parentElement;
          }
          return null;
        });
        const el = rolavel.asElement();
        if (el) caixaArea = await el.boundingBox();
      }
      if (caixaArea && caixaArea.width > 100 && caixaArea.height > 100) {
        const x1 = Math.max(0, caixaArea.x);
        const y1 = Math.max(0, caixaArea.y);
        area = {
          x: x1,
          y: y1,
          width: Math.min(vp.width, caixaArea.x + caixaArea.width) - x1,
          height: Math.min(vp.height, caixaArea.y + caixaArea.height) - y1,
        };
      }
    } catch {}

    const margemCima = 110; // mostra a frase do pedido acima da tabela, sem passar do começo do corpo do e-mail
    const x0 = Math.max(area.x, Math.floor(box.x - 12));
    const xFim = Math.min(area.x + area.width, Math.ceil(box.x + box.width + 12));
    const y0 = Math.max(area.y, Math.floor(box.y - margemCima));
    const yFim = Math.min(area.y + area.height, Math.ceil(box.y + box.height + 12));
    const w = xFim - x0;
    const h = yFim - y0;
    if (w < 80 || h < 80) return null;

    if (!fs.existsSync(CONFIG.outputDir)) fs.mkdirSync(CONFIG.outputDir, { recursive: true });
    const caminho = path.join(CONFIG.outputDir, `pedido-${indice}.png`);
    await page.screenshot({ path: caminho, clip: { x: x0, y: y0, width: w, height: h } });
    console.log(`  - Item ${indice}: print do pedido capturado do histórico do e-mail.`);
    return caminho;
  } catch (e) {
    console.log(`  - Item ${indice}: não consegui capturar o print do pedido no rascunho (${e.message}).`);
    return null;
  }
}

async function buscarTabelaViaEncaminhar(page, indice) {
  const encontrado = await esperarBotaoEncaminhar(page);
  if (!encontrado) {
    console.log(`  - Item ${indice}: não achei o botão "Encaminhar".`);
    return null;
  }

  await encontrado.alvo.scrollIntoViewIfNeeded({ timeout: 3000 }).catch(() => {});

  async function esperarRascunhoAbrir() {
    const inicio = Date.now();
    while (Date.now() - inicio < CONFIG.tempos.rascunhoAbrir) {
      const botaoEnviar = await localizarEmContextos(todosOsContextos(page), ESTRATEGIAS_ENVIAR);
      if (botaoEnviar) return true;
      await page.waitForTimeout(400);
    }
    return false;
  }

  await encontrado.alvo.click({ timeout: 5000 }).catch(() => {});
  let rascunhoAbriu = await esperarRascunhoAbrir();

  if (!rascunhoAbriu) {
    await encontrado.alvo.click({ timeout: 5000, force: true }).catch(() => {});
    rascunhoAbriu = await esperarRascunhoAbrir();
  }

  if (!rascunhoAbriu) {
    await cliqueNativo(encontrado.alvo);
    rascunhoAbriu = await esperarRascunhoAbrir();
  }

  if (!rascunhoAbriu) {
    console.log(`  - Item ${indice}: cliquei em "Encaminhar" mas o rascunho não abriu.`);
    return null;
  }

  await page.waitForTimeout(CONFIG.tempos.aposRascunhoAbrir);
  await esperarTabelaCarregar(page, CONFIG.tempos.tabelaAparecer);
  await esperarCorpoEstabilizar(page);

  let resultado = { htmlConteudo: '', labelsEncontrados: [], totalLinhasVistas: 0 };
  const maxRodadas = CONFIG.tempos.rodadasExpansao;
  for (let rodada = 1; rodada <= maxRodadas; rodada++) {
    await rolarCorpoParaCarregar(page);
    await expandirTodoConteudoColapsado(page);
    await esperarCorpoEstabilizar(page);
    await esperarRegistroOrigem(page, rodada === 1 ? CONFIG.tempos.registroOrigem : CONFIG.tempos.registroOrigem / 2);
    resultado = await buscarTabelaEmContextos(todosOsContextos(page));
    if (resultado.htmlConteudo) break;
    if (rodada < maxRodadas) {
      console.log(`  - Item ${indice}: rodada ${rodada}/${maxRodadas} sem achar a tabela "UAT - Implantação", esperando mais...`);
    }
  }

  let demandasFallback = [];
  if (!resultado.htmlConteudo) {
    demandasFallback = await buscarRegistroOrigemViaTexto(todosOsContextos(page));
  }

  if (!resultado.htmlConteudo && demandasFallback.length === 0) {
    if (!fs.existsSync(CONFIG.outputDir)) fs.mkdirSync(CONFIG.outputDir, { recursive: true });
    const printDebug = path.join(CONFIG.outputDir, `debug-rascunho-${indice}.png`);
    await page.screenshot({ path: printDebug, fullPage: true }).catch(() => {});

    const textoDebug = path.join(CONFIG.outputDir, `debug-rascunho-${indice}.txt`);
    let dump = '';
    for (const ctx of todosOsContextos(page)) {
      const texto = await ctx.locator('body').innerText().catch(() => '(sem acesso ao body desse contexto)');
      dump += `----- contexto -----\n${texto}\n\n`;
    }
    fs.writeFileSync(textoDebug, dump, 'utf-8');

    console.log(
      `  - Item ${indice}: total de linhas de tabela vistas: ${resultado.totalLinhasVistas}. Print e texto de diagnóstico salvos em output/debug-rascunho-${indice}.png/.txt`
    );
  }

  let printPedido = null;
  if (resultado.linhaAlvo) printPedido = await capturarPrintPedidoNoRascunho(page, resultado.linhaAlvo, indice);

  const remetentes = await lerRemetentesDoRascunho(todosOsContextos(page));

  const botaoDescartar = await localizarEmContextos(todosOsContextos(page), ESTRATEGIAS_DESCARTAR);
  if (botaoDescartar) {
    await botaoDescartar.alvo.click({ timeout: 3000 }).catch(() => {});
    await page.waitForTimeout(500);
    await confirmarDescarteSeAparecer(page);
  } else {
    const botaoFechar = await localizarEmContextos(todosOsContextos(page), ESTRATEGIAS_FECHAR);
    if (botaoFechar) {
      await botaoFechar.alvo.click({ timeout: 3000 }).catch(() => {});
      await page.waitForTimeout(500);
      const botaoDescartar2 = await localizarEmContextos(todosOsContextos(page), ESTRATEGIAS_DESCARTAR);
      if (botaoDescartar2) {
        await botaoDescartar2.alvo.click({ timeout: 3000 }).catch(() => {});
        await page.waitForTimeout(500);
        await confirmarDescarteSeAparecer(page);
      }
    } else {
      console.log(`  - Item ${indice}: não consegui descartar o rascunho de encaminhamento (pode ficar salvo em Rascunhos).`);
    }
  }

  return { ...resultado, demandasFallback, remetentes, printPedido };
}

async function processarEmail(page, indice, intervaloMes) {
  const itens = page.locator('[role="option"]');

  const textoLinha = (await itens.nth(indice).innerText().catch(() => '')) || '';

  const assuntoTexto = extrairAssuntoDoTextoDaLista(textoLinha);
  if (!assuntoTexto) {
    console.log(`  - Item ${indice}: assunto não bate na lista, pulando.`);
    return null;
  }

  console.log(`  - Item ${indice}: assunto OK, abrindo... [lista: ${textoLinha.replace(/\s+/g, ' ').slice(0, 140)}]`);

  await itens.nth(indice).click();
  await page.waitForTimeout(1000);

  if (!fs.existsSync(CONFIG.outputDir)) fs.mkdirSync(CONFIG.outputDir, { recursive: true });
  const printResposta = path.join(CONFIG.outputDir, `resposta-${indice}.png`);
  await page.screenshot({ path: printResposta }).catch(() => {});

  const resultado = await buscarTabelaViaEncaminhar(page, indice);
  if (resultado && CONFIG.remetenteAprovador) {
    const remetentes = resultado.remetentes || [];
    if (remetentes.length === 0) {
      console.log(`  - Item ${indice}: aviso — não consegui ler os remetentes do histórico; não dá pra confirmar que é do aprovador, seguindo mesmo assim.`);
    } else if (!remetentes.some((r) => CONFIG.remetenteAprovador.test(r)) && !CONFIG.remetenteAprovador.test(textoLinha)) {
      console.log(`  - Item ${indice}: IGNORADO — o aprovador não enviou nenhuma mensagem nessa conversa (remetentes vistos: ${remetentes.join(' | ')}).`);
      return null;
    }
  }

  const htmlConteudo = resultado ? resultado.htmlConteudo : '';
  const labelsEncontrados = resultado ? resultado.labelsEncontrados : [];
  const demandasFallback = resultado ? resultado.demandasFallback || [] : [];

  let demandas;
  if (htmlConteudo) {
    demandas = extrairLinhasDeHtml(htmlConteudo);
  } else if (demandasFallback.length > 0) {
    console.log(`  - Item ${indice}: tabela HTML não encontrada, mas consegui recuperar via texto puro (fallback).`);
    demandas = demandasFallback;
  } else {
    console.log(
      `  - Item ${indice}: não achei o rótulo "Registro de origem". Rótulos encontrados: [${labelsEncontrados.join(' | ')}].`
    );
    return null;
  }

  console.log(`  - Item ${indice}: ${demandas.length} demanda(s) extraída(s).`);
  return {
    assunto: assuntoTexto,
    demandas,
    printResposta,
    indiceLista: indice,
    printPedidoRascunho: resultado ? resultado.printPedido : null,
    printPedido: null,
  };
}

// Área do painel de leitura (janela 1280x720) com o topo da mensagem do pedido: título, foto, remetente,
// Para/Cc, data e hora, a frase do pedido e a parte de cima da tabela.
const CLIP_PEDIDO = { x: 775, y: 140, width: 485, height: 400 };

// O painel de leitura está mostrando a mensagem do PEDIDO (e não a resposta "DE ACORDO")?
// O pedido sempre traz a frase "Solicito de acordo ..." visível na metade direita da tela.
async function painelMostraPedido(page) {
  for (const ctx of todosOsContextos(page)) {
    const alvo = ctx.getByText(/solicit/i);
    const n = await alvo.count().catch(() => 0);
    for (let k = 0; k < Math.min(n, 6); k++) {
      const box = await alvo.nth(k).boundingBox().catch(() => null);
      if (box && box.x > 700 && box.y > 140 && box.y < 700) return true;
    }
  }
  return false;
}

// Cada resultado da busca é uma conversa (a resposta da aprovadora aparece no topo). Com a linha selecionada,
// a seta para a direita expande a conversa e o painel passa a mostrar o pedido; se não, desce pelas mensagens
// da conversa (seta para baixo) até o painel mostrar o pedido. Só então captura o topo da mensagem.
async function capturarPrintPedidoNaConversa(page, linhaIdx, indice) {
  const caminho = await capturarPrintPedidoNaConversaInterno(page, linhaIdx, indice);
  if (!caminho) {
    // guarda a tela no momento da falha, para ver o que o Outlook estava mostrando
    const debug = path.join(CONFIG.outputDir, `debug-pedido-${indice}.png`);
    await page.screenshot({ path: debug }).catch(() => {});
    console.log(`  - Item ${indice}: tela salva em ${debug} para diagnóstico.`);
  }
  return caminho;
}

async function capturarPrintPedidoNaConversaInterno(page, linhaIdx, indice) {
  try {
    const itens = page.locator('[role="option"]');
    const total = await itens.count();
    if (linhaIdx >= total) {
      console.log(`  - Item ${indice}: a linha ${linhaIdx} não existe na busca (só ${total}).`);
      return null;
    }

    await itens.nth(linhaIdx).click();
    await page.waitForTimeout(1500);

    let achou = await painelMostraPedido(page);
    let passo = 'já estava aberto';

    if (!achou) {
      await page.keyboard.press('ArrowRight'); // expande a conversa
      await page.waitForTimeout(1500);
      achou = await painelMostraPedido(page);
      passo = 'após expandir a conversa';
    }

    for (let k = 1; !achou && k <= 5; k++) {
      await page.keyboard.press('ArrowDown'); // próxima mensagem da conversa
      await page.waitForTimeout(1500);
      achou = await painelMostraPedido(page);
      passo = `${k}ª mensagem abaixo na conversa`;
    }

    if (!achou) {
      console.log(`  - Item ${indice}: não encontrei a mensagem do pedido (frase "Solicito de acordo") na conversa.`);
      return null;
    }

    await rolarPainelParaTopo(page);

    if (!fs.existsSync(CONFIG.outputDir)) fs.mkdirSync(CONFIG.outputDir, { recursive: true });
    const caminho = path.join(CONFIG.outputDir, `pedido-${indice}.png`);
    await page.screenshot({ path: caminho, clip: CLIP_PEDIDO });
    console.log(`  - Item ${indice}: print do pedido capturado (${passo}).`);
    return caminho;
  } catch (e) {
    console.log(`  - Item ${indice}: erro ao capturar o pedido pela conversa (${e.message}).`);
    return null;
  }
}

async function capturarPrintPedidoAprovacao(page, assuntoTexto, indice) {
  const linkItensEnviados = page.getByText(/^\s*(itens enviados|sent items)\s*$/i).first();
  if (!(await linkItensEnviados.count().catch(() => 0))) {
    console.log(`  - Item ${indice}: não achei a pasta "Itens Enviados" pra buscar o pedido de aprovação.`);
    return null;
  }
  await linkItensEnviados.click();
  await page.waitForTimeout(2000);

  const caixaBusca = localizarCaixaBusca(page);
  if (!(await caixaBusca.first().count().catch(() => 0))) {
    console.log(`  - Item ${indice}: não achei a caixa de busca dentro de "Itens Enviados".`);
    return null;
  }
  await caixaBusca.first().click();
  await page.keyboard.press('Control+A');
  await page.keyboard.press('Backspace');
  await caixaBusca.first().pressSequentially(`subject:"${assuntoTexto}"`, { delay: 20 });
  await page.waitForTimeout(500);
  await page.keyboard.press('Enter');
  await page.waitForTimeout(3000);

  const itens = page.locator('[role="option"]');
  const total = await itens.count().catch(() => 0);
  if (total === 0) {
    console.log(`  - Item ${indice}: não achei o e-mail de pedido em "Itens Enviados" (assunto: "${assuntoTexto}").`);
    return null;
  }

  const textoItemPedido = ((await itens.first().innerText().catch(() => '')) || '').replace(/\s+/g, ' ').slice(0, 140);
  console.log(`  - Item ${indice}: pedido de aprovação escolhido em Itens Enviados: [${textoItemPedido}]`);

  await itens.first().click();
  await page.waitForTimeout(2000);
  await rolarPainelParaTopo(page);

  const printPedido = path.join(CONFIG.outputDir, `pedido-${indice}.png`);
  await page.screenshot({ path: printPedido }).catch(() => {});

  return printPedido;
}

async function gerarPptxViaPython(resultados, intervaloMes) {
  if (!fs.existsSync(CONFIG.templatePptx)) {
    throw new Error(
      `Modelo de PPTX não encontrado em "${CONFIG.templatePptx}". Coloque o arquivo ` +
        `release_para_dev.pptx nessa pasta (ou ajuste CONFIG.templatePptx) antes de rodar.`
    );
  }

  const demandas = [];
  const aprovacoes = [];
  for (const r of resultados) {
    demandas.push(...r.demandas);
    if (r.printPedido && r.printResposta) {
      aprovacoes.push({ pedido: r.printPedido, resposta: r.printResposta });
    } else {
      console.log(`  - Aviso: e-mail "${r.assunto}" sem os dois prints de aprovação — não entra no slide de Aprovações.`);
    }
  }

  const nomeArquivo = path.join(
    CONFIG.outputDir,
    `GMUD-${intervaloMes.inicio.getFullYear()}-${String(intervaloMes.inicio.getMonth() + 1).padStart(2, '0')}.pptx`
  );

  const config = {
    template: CONFIG.templatePptx,
    output: nomeArquivo,
    mesAno: formatarMesAno(intervaloMes.inicio),
    demandas,
    aprovacoes,
  };

  const caminhoConfig = path.join(CONFIG.outputDir, 'config-pptx.json');
  fs.writeFileSync(caminhoConfig, JSON.stringify(config, null, 2), 'utf-8');

  const resultado = spawnSync(CONFIG.pythonBin, [CONFIG.gerarPptxScript, caminhoConfig], {
    encoding: 'utf-8',
  });

  if (resultado.error) {
    throw new Error(`Falha ao rodar o Python (${CONFIG.pythonBin} não encontrado?): ${resultado.error.message}`);
  }
  if (resultado.status !== 0) {
    throw new Error(`gerar_pptx.py terminou com erro:\n${resultado.stderr || resultado.stdout}`);
  }

  console.log(`\nPPTX gerado em: ${nomeArquivo}`);
  return nomeArquivo;
}

async function main() {
  const context = await chromium.launchPersistentContext(CONFIG.userDataDir, {
    headless: false,
    viewport: { width: 1280, height: 720 },
  });

  try {
    const page = await abrirOutlookELogar(context);
    const { total, intervaloMes } = await buscarEmails(page);

    const resultados = [];
    for (let i = 0; i < total; i++) {
      const resultado = await processarEmail(page, i, intervaloMes);
      if (resultado) resultados.push(resultado);
    }

    // Os pedidos são capturados do último item para o primeiro: expandir uma conversa só empurra as linhas
    // que vêm DEPOIS dela, então as linhas anteriores continuam nos mesmos índices e a busca não precisa
    // ser digitada de novo a cada item.
    if (resultados.length > 0 && (await page.locator('[role="option"]').count()) < total) {
      await buscarEmails(page, true); // só se a lista saiu do estado da busca (ex.: voltou pra caixa de entrada)
    }
    for (let i = resultados.length - 1; i >= 0; i--) {
      const print = await capturarPrintPedidoNaConversa(page, resultados[i].indiceLista, resultados[i].indiceLista);
      resultados[i].printPedido = print || resultados[i].printPedidoRascunho;
      if (!print && resultados[i].printPedido) {
        console.log(`  - Item ${resultados[i].indiceLista}: usando o print do pedido tirado no rascunho (reserva).`);
      }
    }

    if (resultados.length === 0) {
      console.log('\nNenhum e-mail válido processado. PPTX não foi gerado.');
    } else {
      await gerarPptxViaPython(resultados, intervaloMes);
    }

    await aguardarEnter(
      '\n>> Terminado. Dá uma olhada no PPTX (se gerado) na pasta output/.\n' +
        '>> Pressione ENTER quando quiser fechar o navegador...\n'
    );
  } finally {
    await context.close();
  }
}

main().catch((err) => {
  console.error('Erro ao executar o script:', err);
  process.exit(1);
});
