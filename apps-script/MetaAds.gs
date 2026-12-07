/**
 * OCEANIC — Meta Ads → aba META_ADS da planilha
 * ---------------------------------------------------------------------------
 * Puxa as métricas diárias por campanha da API de Insights da Meta e grava
 * na aba META_ADS. O dashboard (index.html) lê essa aba publicada como CSV.
 *
 * INSTALAÇÃO (uma vez só)
 *
 * Parte 1 — Token da Meta (Gerenciador de Negócios)
 *   1. Em developers.facebook.com, crie um app do tipo "Empresa" (grátis) e
 *      adicione o produto "API de Marketing".
 *   2. Em business.facebook.com → Configurações do negócio → Usuários →
 *      Usuários do sistema, crie um usuário do sistema (função Administrador).
 *   3. Em "Atribuir ativos", dê a esse usuário acesso à sua conta de anúncios
 *      e ao app criado no passo 1.
 *   4. Clique em "Gerar novo token", escolha o app, marque a permissão
 *      ads_read e, na validade, escolha "Nunca". Copie o token.
 *   5. Anote o ID da conta de anúncios (aparece no Gerenciador de Anúncios,
 *      ao lado do nome da conta). Aqui ele vai com o prefixo act_.
 *
 * Parte 1.5 — Conversões personalizadas das etapas da VSL
 *   A API de relatórios só separa eventos padrão (como Lead) e conversões
 *   personalizadas. Os eventos que o seu site manda com nome próprio precisam
 *   virar conversão personalizada para aparecerem no funil. Para cada linha:
 *     Gerenciador de Eventos → Conversões personalizadas → Criar conversão
 *     personalizada → origem: o pixel da VSL → evento: <evento> → nome: <nome>
 *
 *       evento               nome da conversão
 *       VSL_Iniciada         VSL Iniciada
 *       VSL_25               VSL 25%
 *       VSL_50               VSL 50%
 *       VSL_75               VSL 75%
 *       VSL_90               VSL 90%
 *       InicioQualificacao   Início do Quiz
 *       (o MQL você já criou)
 *
 *   O site dispara os quatro marcos do vídeo (25, 50, 75 e 90) desde sempre.
 *   Sem a conversão personalizada correspondente, o marco chega na Meta mas
 *   não aparece no relatório — é o que alimenta a curva de retenção da aba
 *   "Métricas do site" do dashboard.
 *
 *   Se usar outros nomes, ajuste CONFIG.CONVERSOES abaixo. A conversão pode
 *   começar a contar só a partir do dia em que foi criada.
 *
 * Parte 2 — Script na planilha
 *   1. Abra a planilha do dashboard → Extensões → Apps Script.
 *   2. Cole este arquivo inteiro no editor (pode substituir o Código.gs).
 *   3. Troque AD_ACCOUNT_ID logo abaixo pelo ID da sua conta.
 *   4. Engrenagem (Configurações do projeto) → Propriedades do script →
 *      Adicionar propriedade:  META_TOKEN  =  <o token da Parte 1>
 *      (o token fica só aqui, nunca no site.)
 *   5. Selecione a função testarConexao e clique em Executar. Na primeira vez
 *      o Google pede autorização; aceite. O log deve mostrar o nome da conta.
 *   6. Execute atualizarMetaAds. A aba META_ADS é criada e preenchida.
 *   7. Execute criarGatilho uma vez. A partir daí o script roda sozinho a
 *      cada hora.
 *
 * Parte 3 — Publicar
 *   1. Na planilha: Arquivo → Compartilhar → Publicar na web → escolha a aba
 *      META_ADS → formato CSV → Publicar. Copie o link.
 *   2. No index.html, cole o link em META_ADS_CSV_URL.
 * ---------------------------------------------------------------------------
 */

const CONFIG = {
  AD_ACCOUNT_ID: 'act_195019726910915', // conta "001 [JÁ AQUECIDA]" do BM 001
  API_VERSION: 'v23.0',                  // versão da Graph API (atualize se a Meta descontinuar)
  SHEET_NAME: 'META_ADS',
  START_DATE: '2026-08-01',              // a primeira carga baixa a partir desta data (aaaa-mm-dd)
  REFRESH_DAYS: 28,                      // a cada execução, baixa de novo os últimos N dias (a Meta ajusta números retroativamente)
  CHUNK_DAYS: 30,                        // tamanho de cada pedido à API, para não estourar limite em cargas grandes

  // Qual ação conta como "lead". Usa o primeiro tipo que aparecer, para não contar o mesmo lead duas vezes.
  LEAD_ACTIONS: ['lead', 'onsite_conversion.lead_grouped', 'offsite_conversion.fb_pixel_lead'],
  // Conversas iniciadas (WhatsApp, Messenger, Direct).
  MESSAGE_ACTIONS: ['onsite_conversion.messaging_conversation_started_7d'],

  // Visualizações da página de destino (evento padrão da Meta, não precisa configurar nada).
  LANDING_ACTIONS: ['landing_page_view'],

  // Etapas do funil que vêm de CONVERSÕES PERSONALIZADAS.
  // À direita, o nome exatamente como aparece no Gerenciador de Eventos → Conversões personalizadas
  // (maiúsculas e espaços sobrando não importam). O script acha o código de cada uma sozinho.
  // Deixe '' numa etapa que você não quiser acompanhar.
  CONVERSOES: {
    vsl_iniciada: 'VSL Iniciada',     // evento VSL_Iniciada
    vsl_25: 'VSL 25%',                // evento VSL_25
    vsl_50: 'VSL 50%',                // evento VSL_50
    vsl_75: 'VSL 75%',                // evento VSL_75
    vsl_90: 'VSL 90%',                // evento VSL_90
    inicio_quiz: 'Início do Quiz',    // evento InicioQualificacao
    // O nome abaixo é do tempo em que a VSL era de energia solar. Continua
    // funcionando porque o evento no site não mudou de nome; se um dia você
    // renomear a conversão na Meta, troque aqui também.
    mql: 'MQL | ENERGIA SOLAR | ICP', // evento MQL_EnergiaSolar_ICP
  },
};

// Ordem das colunas da aba META_ADS
const HEADERS = ['data_iso', 'campanha_id', 'campanha', 'investimento', 'impressoes', 'cliques_link', 'cliques',
  'visitas_pagina', 'vsl_iniciada', 'vsl_25', 'vsl_50', 'vsl_75', 'vsl_90', 'inicio_quiz', 'leads', 'conversas', 'mql'];

/** Função principal: chamada pelo gatilho de hora em hora. */
function atualizarMetaAds() {
  const token = lerToken_();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
  const today = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');

  const existing = lerLinhas_(sheet);
  const since = calcularInicio_(existing, today);
  const convTypes = resolverConversoes_(token).tipos;

  const fresh = [];
  for (let s = since; s <= today; s = addDaysIso_(s, CONFIG.CHUNK_DAYS)) {
    const u = minIso_(addDaysIso_(s, CONFIG.CHUNK_DAYS - 1), today);
    buscarInsights_(token, s, u).forEach(item => fresh.push(paraLinha_(item, convTypes)));
  }

  const kept = existing.filter(r => r[0] < since);
  const all = kept.concat(fresh).sort((a, b) =>
    a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : String(a[2]).localeCompare(String(b[2])));

  escrever_(sheet, all);
  console.log(`META_ADS atualizada: ${fresh.length} linhas novas de ${since} a ${today}, ${all.length} no total.`);
}

/** Cria (ou recria) o gatilho que roda atualizarMetaAds a cada hora. */
function criarGatilho() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'atualizarMetaAds')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('atualizarMetaAds').timeBased().everyHours(1).create();
  console.log('Gatilho criado: atualizarMetaAds vai rodar a cada hora.');
}

/** Confere se o token e o ID da conta estão certos. */
function testarConexao() {
  const token = lerToken_();
  const url = `https://graph.facebook.com/${CONFIG.API_VERSION}/${CONFIG.AD_ACCOUNT_ID}`
    + '?fields=name,currency,timezone_name,account_status&access_token=' + encodeURIComponent(token);
  const conta = chamarApi_(url);
  console.log(`Conectado: ${conta.name} | moeda ${conta.currency} | fuso ${conta.timezone_name} | status ${conta.account_status}`);

  const r = resolverConversoes_(token);
  console.log(r.todas.length
    ? 'Conversões personalizadas da conta: ' + r.todas.map(c => `"${c.name}"`).join(', ')
    : 'Nenhuma conversão personalizada encontrada nesta conta de anúncios.');
  Object.keys(CONFIG.CONVERSOES).forEach(col => {
    const nome = CONFIG.CONVERSOES[col];
    if (!nome) return;
    console.log(r.tipos[col].length
      ? `OK  ${col}: achei "${nome}".`
      : `ATENÇÃO  ${col}: não achei "${nome}". Crie a conversão ou copie o nome exato da lista acima para CONVERSOES.${col}.`);
  });
}

// ── internos ────────────────────────────────────────────────────────────────

function lerToken_() {
  const token = PropertiesService.getScriptProperties().getProperty('META_TOKEN');
  if (!token) throw new Error('Falta o token. Crie META_TOKEN em Configurações do projeto → Propriedades do script.');
  if (/^act_0+$/.test(CONFIG.AD_ACCOUNT_ID)) throw new Error('Troque AD_ACCOUNT_ID no topo do script pelo ID da sua conta de anúncios.');
  return token;
}

/** Primeira carga: START_DATE. Depois: só os últimos REFRESH_DAYS dias. */
function calcularInicio_(existing, today) {
  if (!existing.length) return CONFIG.START_DATE;
  const refresh = addDaysIso_(today, -(CONFIG.REFRESH_DAYS - 1));
  return refresh > CONFIG.START_DATE ? refresh : CONFIG.START_DATE;
}

function buscarInsights_(token, since, until) {
  const params = {
    level: 'campaign',
    time_increment: '1',
    time_range: JSON.stringify({ since, until }),
    fields: 'campaign_id,campaign_name,spend,impressions,clicks,inline_link_clicks,actions',
    limit: '500',
    access_token: token,
  };
  const query = Object.keys(params).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  let url = `https://graph.facebook.com/${CONFIG.API_VERSION}/${CONFIG.AD_ACCOUNT_ID}/insights?${query}`;
  const out = [];
  while (url) {
    const body = chamarApi_(url);
    (body.data || []).forEach(item => out.push(item));
    url = body.paging && body.paging.next;
  }
  return out;
}

function chamarApi_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const code = res.getResponseCode();
  let body;
  try { body = JSON.parse(res.getContentText()); } catch (e) { body = {}; }
  if (code !== 200 || body.error) {
    const msg = (body.error && body.error.message) || res.getContentText().slice(0, 300);
    throw new Error(`Meta API respondeu ${code}: ${msg}`);
  }
  return body;
}

/** Conversões personalizadas visíveis para a conta de anúncios: [{id, name}]. */
function listarConversoes_(token) {
  let url = `https://graph.facebook.com/${CONFIG.API_VERSION}/${CONFIG.AD_ACCOUNT_ID}/customconversions`
    + '?fields=id,name&limit=200&access_token=' + encodeURIComponent(token);
  const out = [];
  while (url) {
    const body = chamarApi_(url);
    (body.data || []).forEach(c => out.push(c));
    url = body.paging && body.paging.next;
  }
  return out;
}

/**
 * Acha cada conversão de CONFIG.CONVERSOES pelo nome.
 * Devolve { tipos: {coluna: ['offsite_conversion.custom.<id>']}, todas: [{id, name}] }.
 */
function resolverConversoes_(token) {
  const todas = listarConversoes_(token);
  const norm = s => String(s || '').trim().toLowerCase();
  const tipos = {};
  Object.keys(CONFIG.CONVERSOES).forEach(col => {
    const nome = CONFIG.CONVERSOES[col];
    const achadas = nome ? todas.filter(c => norm(c.name) === norm(nome)) : [];
    if (nome && !achadas.length) {
      console.warn(`Conversão "${nome}" não encontrada; a coluna ${col} vai ficar zerada. Rode testarConexao para ver os nomes disponíveis.`);
    }
    tipos[col] = achadas.map(c => 'offsite_conversion.custom.' + c.id);
  });
  return { tipos, todas };
}

function paraLinha_(item, convTypes) {
  const conv = convTypes || {};
  const valores = {
    data_iso: item.date_start,
    campanha_id: String(item.campaign_id || ''),
    campanha: item.campaign_name || 'Sem nome',
    investimento: num_(item.spend),
    impressoes: num_(item.impressions),
    cliques_link: num_(item.inline_link_clicks),
    cliques: num_(item.clicks),
    visitas_pagina: primeiraAcao_(item.actions, CONFIG.LANDING_ACTIONS),
    leads: primeiraAcao_(item.actions, CONFIG.LEAD_ACTIONS),
    conversas: primeiraAcao_(item.actions, CONFIG.MESSAGE_ACTIONS),
  };
  Object.keys(CONFIG.CONVERSOES).forEach(col => { valores[col] = somarAcoes_(item.actions, conv[col] || []); });
  return HEADERS.map(h => valores[h] !== undefined ? valores[h] : 0);
}

function somarAcoes_(actions, types) {
  let total = 0;
  (actions || []).forEach(a => { if (types.indexOf(a.action_type) >= 0) total += num_(a.value); });
  return total;
}

function primeiraAcao_(actions, types) {
  const map = {};
  (actions || []).forEach(a => { map[a.action_type] = num_(a.value); });
  for (const t of types) if (map[t] !== undefined) return map[t];
  return 0;
}

/** Lê a aba pelo nome das colunas: se um dia entrar coluna nova, as linhas antigas continuam valendo (com 0 nela). */
function lerLinhas_(sheet) {
  if (sheet.getLastRow() < 2 || sheet.getLastColumn() < 1) return [];
  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const idx = {};
  values[0].forEach((h, i) => { idx[String(h).trim()] = i; });
  if (idx.data_iso === undefined) return [];
  const texto = ['data_iso', 'campanha_id', 'campanha'];
  return values.slice(1)
    .filter(r => /^\d{4}-\d{2}-\d{2}$/.test(String(r[idx.data_iso])))
    .map(r => HEADERS.map(h => {
      const v = idx[h] === undefined ? '' : r[idx[h]];
      return texto.indexOf(h) >= 0 ? String(v) : num_(v);
    }));
}

function escrever_(sheet, rows) {
  sheet.clearContents();
  const n = rows.length + 1;
  // data e ID como texto: evita o Sheets converter a data e arredondar IDs longos
  sheet.getRange(1, 1, n, 2).setNumberFormat('@');
  sheet.getRange(1, 3, n, 1).setNumberFormat('@');
  sheet.getRange(1, 4, n, 1).setNumberFormat('0.00');
  sheet.getRange(1, 5, n, HEADERS.length - 4).setNumberFormat('0');
  sheet.getRange(1, 1, n, HEADERS.length).setValues([HEADERS].concat(rows));
  sheet.setFrozenRows(1);
}

function num_(v) {
  const n = Number(v);
  return Number.isFinite(n) ? n : 0;
}

function addDaysIso_(iso, days) {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + days));
  return dt.toISOString().slice(0, 10);
}

function minIso_(a, b) { return a < b ? a : b; }
