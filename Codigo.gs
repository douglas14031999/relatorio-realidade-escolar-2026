/**
 * Backend – Relatório da Realidade Escolar 2026 · SEMED Lagoa da Canoa (v4)
 *
 * Novidades da v4:
 * - Notificações automáticas por e-mail via MailApp:
 *   1) Para a escola quando a SEMED cadastra/reabre uma observação com link direto para a etapa.
 *   2) Para a SEMED (e-mail configurável no painel) quando a escola finaliza o relatório ou envia correção.
 * - Registro do e-mail do gestor/coordenador no vínculo da escola e gestão de e-mails no painel.
 * - Otimização de performance com cache de instâncias de abas e dados em memória por requisição.
 *
 * COMO ATUALIZAR:
 * 1) Na planilha: Extensões > Apps Script, substitua TODO o código por este arquivo.
 * 2) Troque SENHA_ADMIN abaixo pela senha do painel administrativo.
 * 3) Execute configurar() uma vez (autorize o acesso à planilha, ao Drive e ao envio de e-mails).
 * 4) Implantar > Gerenciar implantações > lápis (editar) > Versão: "Nova versão" > Implantar.
 *    Assim a URL do app da Web continua a mesma e o index.html não precisa mudar de endereço.
 *
 * ABAS (criadas automaticamente):
 *  Escolas      – Escola | CPF | Nome | Função | E-mail | Vinculado em
 *  Respostas    – CPF | Escola | Etapa | Título | Resposta | Atualizado em | Concluída
 *  Observacoes  – Escola | Etapa | Título | Observação | Criada em | Status | Atendida em
 *  Config       – Chave | Valor   (guarda prazo de edição, e-mail da SEMED e URL do app)
 */
const SENHA_ADMIN = 'semed2026';
const URL_PADRAO_SISTEMA = 'https://relatorio.provacanoa.tech/';
const TZ = 'America/Maceio';
const PASTA_FOTOS = 'Evidências – Relatório da Realidade Escolar 2026';
const CAB = {
  Escolas: ['Escola', 'CPF', 'Nome', 'Função', 'E-mail', 'Vinculado em'],
  Respostas: ['CPF', 'Escola', 'Etapa', 'Título', 'Resposta', 'Atualizado em', 'Concluída'],
  Observacoes: ['Escola', 'Etapa', 'Título', 'Observação', 'Criada em', 'Status', 'Atendida em'],
  Config: ['Chave', 'Valor']
};
const TEXTO = { Escolas: ['B:B'], Respostas: ['A:A'], Observacoes: ['E:E', 'G:G'], Config: ['B:B'] };

let _SS = null;
const _SHEETS = {};
let _CACHE = {};
let _ACTIVE_LOCK = null;

function releaseActiveLock() {
  if (_ACTIVE_LOCK) {
    try { _ACTIVE_LOCK.releaseLock(); } catch (x) { }
    _ACTIVE_LOCK = null;
  }
}

function getSS() {
  if (!_SS) _SS = SpreadsheetApp.getActiveSpreadsheet();
  return _SS;
}

let _COLUNAS_ESCOLAS_OK = false;
function garantirColunasEscolas(s) {
  if (!s || _COLUNAS_ESCOLAS_OK) return;
  const lastCol = s.getLastColumn();
  if (lastCol === 0) return;
  const header = s.getRange(1, 1, 1, Math.max(lastCol, 6)).getValues()[0].map(h => String(h || '').trim());
  if (header.indexOf('E-mail') === -1) {
    const vincIdx = header.indexOf('Vinculado em');
    if (vincIdx !== -1) {
      s.insertColumnBefore(vincIdx + 1);
      s.getRange(1, vincIdx + 1).setValue('E-mail').setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    } else {
      s.getRange(1, 5).setValue('E-mail').setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
      s.getRange(1, 6).setValue('Vinculado em').setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    }
  }
  _COLUNAS_ESCOLAS_OK = true;
}

function configurar() {
  const ss = getSS();
  Object.keys(CAB).forEach(n => {
    let s = ss.getSheetByName(n);
    const h = CAB[n];
    if (!s) {
      s = ss.insertSheet(n);
      s.setFrozenRows(1);
      (TEXTO[n] || []).forEach(r => s.getRange(r).setNumberFormat('@'));
    }
    if (n === 'Escolas') garantirColunasEscolas(s);
    const lastCol = s.getLastColumn();
    const lastRow = s.getLastRow();
    if (lastCol < h.length || lastRow === 0) {
      const atual = lastCol > 0 && lastRow > 0 ? s.getRange(1, 1, 1, Math.max(h.length, lastCol)).getValues()[0] : [];
      h.forEach((t, k) => { if (!atual[k]) s.getRange(1, k + 1).setValue(t); });
      s.getRange(1, 1, 1, h.length).setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    }
  });
  pasta();
}

function aba(nome) {
  if (_SHEETS[nome]) return _SHEETS[nome];
  const ss = getSS();
  let s = ss.getSheetByName(nome);
  const h = CAB[nome];
  if (!s) {
    s = ss.insertSheet(nome);
    s.setFrozenRows(1);
    (TEXTO[nome] || []).forEach(r => s.getRange(r).setNumberFormat('@'));
    if (h) {
      s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    }
  }
  _SHEETS[nome] = s;
  return s;
}

const so = c => String(c || '').replace(/\D/g, '');
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const hoje = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const dia = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '').slice(0, 10);
const quando = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'dd/MM/yyyy HH:mm') : String(v || '');
const sim = v => v === true || String(v).toUpperCase() === 'TRUE';
const br = iso => iso ? iso.split('-').reverse().join('/') : '';

function doGet() { return out({ ok: true, servico: 'Relatório da Realidade Escolar', versao: 4 }); }

function doPost(e) {
  _CACHE = {};
  _ACTIVE_LOCK = null;
  const READ_ACTIONS = { login: 1, disponiveis: 1, load: 1, foto: 1, admin_resumo: 1, admin_relatorio: 1, admin_lote: 1 };
  let req;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return out({ ok: false, erro: 'Requisição inválida.' });
    }
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return out({ ok: false, erro: 'JSON inválido: ' + err });
  }

  const action = String(req.action || '');
  const isRead = !!READ_ACTIONS[action];
  const lock = isRead ? null : LockService.getScriptLock();
  try {
    if (lock) {
      lock.waitLock(25000);
      _ACTIVE_LOCK = lock;
    }
    return out(roteia(req));
  } catch (err) {
    return out({ ok: false, erro: 'Erro no servidor: ' + err });
  } finally {
    releaseActiveLock();
  }
}

/* ---------- configuração: prazo, e-mail admin e appUrl ---------- */
function _configMap() {
  if (_CACHE.config) return _CACHE.config;
  const sc = CacheService.getScriptCache();
  try {
    const raw = sc.get('config_map');
    if (raw) {
      _CACHE.config = JSON.parse(raw);
      return _CACHE.config;
    }
  } catch (x) { }
  const map = {};
  const vals = aba('Config').getDataRange().getValues().slice(1);
  vals.forEach(x => {
    const k = String(x[0] || '').trim();
    if (!k) return;
    map[k] = k === 'prazo' ? dia(x[1]) : String(x[1] || '').trim();
  });
  _CACHE.config = map;
  try { sc.put('config_map', JSON.stringify(map), 300); } catch (x) { }
  return map;
}
function _setConfig(chave, valor) {
  const map = _configMap();
  map[chave] = valor;
  _CACHE.config = map;
  const s = aba('Config'), d = s.getDataRange().getValues();
  const n = d.findIndex((x, k) => k > 0 && String(x[0] || '').trim() === chave);
  if (n > 0) s.getRange(n + 1, 2).setValue(valor); else s.appendRow([chave, valor]);
  try { CacheService.getScriptCache().put('config_map', JSON.stringify(map), 300); } catch (x) { }
}
function prazo() { return _configMap().prazo || ''; }
function gravaPrazo(p) { _setConfig('prazo', p); }
function encerrado() { const p = prazo(); return !!p && hoje() > p; }

function adminEmail() { return _configMap().admin_email || ''; }
function gravaAdminEmail(email) { _setConfig('admin_email', email); }

function appUrl() {
  const saved = _configMap().app_url || '';
  return (/^https?:\/\//i.test(saved) ? saved : (typeof URL_PADRAO_SISTEMA !== 'undefined' ? URL_PADRAO_SISTEMA : ''));
}
function gravaAppUrl(url) {
  if (!url || !/^https?:\/\//i.test(url)) return;
  const atual = _configMap().app_url || '';
  if (atual === url) return;
  _setConfig('app_url', url);
}

/* ---------- leitura de dados ---------- */
function _invalidaEscolas() {
  _CACHE.escolas = null;
  try { CacheService.getScriptCache().remove('escolas_v1'); } catch (x) { }
}
function escolas() {
  if (_CACHE.escolas) return _CACHE.escolas;
  const sc = CacheService.getScriptCache();
  try {
    const raw = sc.get('escolas_v1');
    if (raw) {
      _CACHE.escolas = JSON.parse(raw);
      return _CACHE.escolas;
    }
  } catch (x) { }
  const values = aba('Escolas').getDataRange().getValues();
  if (values.length <= 1) return [];
  const header = values[0].map(h => String(h || '').trim());
  let colEmail = header.indexOf('E-mail');
  if (colEmail === -1) colEmail = 4;

  const list = values.slice(1).map((l, k) => {
    const c = so(l[1]);
    let email = '';
    if (colEmail !== -1 && l[colEmail] && String(l[colEmail]).includes('@')) {
      email = String(l[colEmail]).trim();
    }
    return {
      row: k + 2,
      escola: String(l[0] || '').trim(),
      cpf: c ? c.padStart(11, '0') : '',
      nome: l[2] || '',
      funcao: l[3] || '',
      email: email
    };
  }).filter(x => x.escola);
  _CACHE.escolas = list;
  try { sc.put('escolas_v1', JSON.stringify(list), 180); } catch (x) { }
  return list;
}

function resumo(cpf) {
  const m = escolas().filter(x => x.cpf === cpf);
  return {
    ok: true,
    nome: m[0] ? m[0].nome : '',
    email: m[0] ? m[0].email : '',
    escolas: m.map(x => x.escola),
    funcoes: Object.fromEntries(m.map(x => [x.escola, x.funcao])),
    emails: Object.fromEntries(m.map(x => [x.escola, x.email]))
  };
}

function obsEscola(escola) {
  if (!_CACHE.obs) {
    const all = {};
    aba('Observacoes').getDataRange().getValues().slice(1).forEach(l => {
      const esc = String(l[0]).trim();
      if (!all[esc]) all[esc] = {};
      all[esc][l[1]] = { texto: l[3], data: dia(l[4]), status: String(l[5] || 'pendente'), atendida: dia(l[6]) };
    });
    _CACHE.obs = all;
  }
  return _CACHE.obs[escola] || {};
}

function pendente(escola, etapa) { const o = obsEscola(escola)[etapa]; return !!o && o.status === 'pendente'; }

function respostasEscola(escola) {
  const respostas = {}, concluidas = [];
  aba('Respostas').getDataRange().getValues().slice(1).forEach(l => {
    if (String(l[1]).trim() === escola) { respostas[l[2]] = l[4]; if (sim(l[6])) concluidas.push(l[2]); }
  });
  return { respostas, concluidas };
}

function dono(cpf, escola) {
  if (cpf.length !== 11) return 'CPF inválido.';
  const x = escolas().find(y => y.escola === escola);
  return x && x.cpf === cpf ? '' : 'Escola não vinculada a este CPF.';
}

/* ---------- envio de notificações por e-mail ---------- */

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function emailLayoutBase(title, greetingHtml, cardsHtml, btnText, btnLink, disclaimerText) {
  const cleanLink = /^https?:\/\//i.test(btnLink || '') ? btnLink : '';
  const disc = disclaimerText || 'Mensagem automática do Relatório da Realidade Escolar 2026. Em caso de dúvida, responda a este e-mail.';

  return `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${escapeHtml(title)}</title>
</head>
<body style="margin:0;padding:0;background-color:#EEF3F0;font-family:Arial,Helvetica,sans-serif;-webkit-font-smoothing:antialiased;">

<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#EEF3F0;margin:0;padding:24px 0;">
<tr>
  <td align="center" style="padding:0 12px;">

    <!-- Container Principal -->
    <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:100%;max-width:600px;background-color:#FFFFFF;border-radius:12px;overflow:hidden;border:1px solid #DCE6E1;">

      <!-- Faixa tricolor (identidade Lagoa da Canoa) -->
      <tr>
        <td height="6" style="font-size:0;line-height:0;padding:0;">
          <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
            <tr>
              <td width="60%" height="6" bgcolor="#3A8266" style="font-size:0;line-height:0;background-color:#3A8266;">&nbsp;</td>
              <td width="22%" height="6" bgcolor="#FF7A2B" style="font-size:0;line-height:0;background-color:#FF7A2B;">&nbsp;</td>
              <td width="18%" height="6" bgcolor="#E8005F" style="font-size:0;line-height:0;background-color:#E8005F;">&nbsp;</td>
            </tr>
          </table>
        </td>
      </tr>

      <!-- Título Principal -->
      <tr>
        <td style="padding:28px 36px 0 36px;">
          <div style="font-family:Arial,Helvetica,sans-serif;font-size:12px;font-weight:bold;color:#3A8266;text-transform:uppercase;letter-spacing:1px;margin-bottom:8px;">
            SEMED · Prefeitura de Lagoa da Canoa
          </div>
          <h1 style="margin:0;font-family:Georgia,'Times New Roman',serif;font-size:23px;line-height:31px;font-weight:bold;color:#1F5A45;">
            ${escapeHtml(title)}
          </h1>
        </td>
      </tr>

      <!-- Mensagem / Saudação -->
      <tr>
        <td style="padding:16px 36px 0 36px;font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:24px;color:#33413B;">
          ${greetingHtml}
        </td>
      </tr>

      <!-- Cards de Informação -->
      ${cardsHtml}

      <!-- Botão de Ação (compatível com todos os clientes sem VML) -->
      ${cleanLink ? `
      <tr>
        <td align="center" style="padding:28px 36px 0 36px;">
          <table role="presentation" border="0" cellpadding="0" cellspacing="0" style="margin:0 auto;">
            <tr>
              <td align="center" bgcolor="#1F5A45" style="border-radius:8px;background-color:#1F5A45;">
                <a href="${cleanLink}" target="_blank" style="font-family:Arial,Helvetica,sans-serif;font-size:16px;font-weight:bold;color:#FFFFFF;text-decoration:none;padding:14px 34px;display:inline-block;border-radius:8px;background-color:#1F5A45;border-bottom:3px solid #14402F;">
                  ${escapeHtml(btnText)}
                </a>
              </td>
            </tr>
          </table>
        </td>
      </tr>

      <!-- Link Alternativo para Copiar -->
      <tr>
        <td align="center" style="padding:18px 36px 28px 36px;font-family:Arial,Helvetica,sans-serif;font-size:12px;line-height:18px;color:#7A8882;">
          O botão não abriu? Acesse pelo endereço abaixo:<br>
          <a href="${cleanLink}" target="_blank" style="color:#1F5A45;word-break:break-all;">${cleanLink}</a>
        </td>
      </tr>
      ` : `
      <!-- Margem inferior entre os cards e o rodapé quando não há botão -->
      <tr>
        <td height="28" style="height:28px;font-size:0;line-height:0;padding:0;mso-line-height-rule:exactly;">&nbsp;</td>
      </tr>
      `}

      <!-- Rodapé Institucional Verde -->
      <tr>
        <td align="center" bgcolor="#1F5A45" style="padding:20px 32px;background-color:#1F5A45;">
          <div style="font-family:Georgia,'Times New Roman',serif;font-size:16px;line-height:22px;font-weight:bold;color:#FFFFFF;">
            Nossa gente, nosso orgulho.
          </div>
          <div style="margin-top:6px;font-family:Arial,Helvetica,sans-serif;font-size:12px;line-height:18px;color:#B9D4C8;">
            Prefeitura Municipal de Lagoa da Canoa · Secretaria Municipal de Educação
          </div>
        </td>
      </tr>

    </table>

    <!-- Aviso inferior -->
    <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:100%;max-width:600px;">
      <tr>
        <td align="center" style="padding:16px 20px 0 20px;font-family:Arial,Helvetica,sans-serif;font-size:11px;line-height:16px;color:#7A8882;">
          ${escapeHtml(disc)}
        </td>
      </tr>
    </table>

  </td>
</tr>
</table>

</body>
</html>`;
}

function enviarEmailObservacao(escolaNome, etapaId, etapaTitulo, obsTexto, appUrlParam) {
  try {
    if (!escolaNome) {
      Logger.log('Aviso: Nenhum nome de escola informado.');
      return false;
    }
    const esc = escolas().find(x => x.escola === escolaNome);
    if (!esc || !esc.email) {
      Logger.log('Aviso: Escola sem e-mail cadastrado para envio de observação: ' + escolaNome);
      return false;
    }
    const rawBase = appUrlParam || appUrl() || URL_PADRAO_SISTEMA || '';
    const base = /^https?:\/\//i.test(rawBase) ? rawBase : '';
    const link = base ? (base + (base.includes('?') ? '&' : '?') + 'escola=' + encodeURIComponent(escolaNome) + '&etapa=' + encodeURIComponent(etapaId)) : '';

    const title = 'A SEMED deixou uma observação no relatório da sua escola';
    const greeting = `Olá, <b>${escapeHtml(esc.nome || 'Gestor(a)')}</b> (${escapeHtml(esc.funcao || 'Equipe Gestora')}).<br>A equipe da SEMED analisou o relatório da sua unidade escolar e registrou o ajuste abaixo.`;

    const cards = `
    <!-- Escola e etapa -->
    <tr>
      <td style="padding:20px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EEF5F1" style="padding:14px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:12px;line-height:16px;color:#5B6B64;">Escola</div>
              <div style="margin-top:2px;font-size:16px;line-height:22px;font-weight:bold;color:#1F5A45;">${escapeHtml(escolaNome)}</div>
              <div style="margin-top:10px;font-size:12px;line-height:16px;color:#5B6B64;">Etapa do relatório</div>
              <div style="margin-top:2px;font-size:15px;line-height:21px;font-weight:bold;color:#1B2621;">${escapeHtml(etapaTitulo || etapaId)}</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>

    <!-- Ajuste solicitado -->
    <tr>
      <td style="padding:14px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#FF7A2B" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#FFF4EB" style="padding:16px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:13px;line-height:18px;font-weight:bold;color:#B8470A;">Ajuste solicitado</div>
              <div style="margin-top:6px;font-size:16px;line-height:25px;color:#2A2018;">${escapeHtml(obsTexto).replace(/\n/g, '<br>')}</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>`;

    const html = emailLayoutBase(title, greeting, cards, 'Abrir etapa no relatório', link);

    const plainText = `A SEMED deixou uma observação no relatório da sua escola

Olá, ${esc.nome || 'Gestor(a)'} (${esc.funcao || 'Equipe Gestora'}),

A equipe da SEMED analisou o relatório da sua unidade escolar e registrou o seguinte ajuste:

Escola: ${escolaNome}
Etapa: ${etapaTitulo || etapaId}

Ajuste Solicitado:
${obsTexto}

Para acessar e ajustar diretamente esta etapa no sistema, acesse:
${link || '(Acesse o sistema e abra a etapa indicada)'}

---
Prefeitura Municipal de Lagoa da Canoa · Secretaria Municipal de Educação
Mensagem automática do Relatório da Realidade Escolar 2026.`;

    MailApp.sendEmail({
      to: esc.email,
      subject: '[SEMED] Ajuste solicitado no Relatório Escolar – ' + escolaNome,
      body: plainText,
      htmlBody: html,
      name: 'Relatório Escolar 2026'
    });
    return true;
  } catch (err) {
    Logger.log('Erro ao enviar e-mail de observação: ' + err);
    return false;
  }
}

function enviarEmailFinalizacao(escolaNome, responsavelNome, responsavelFuncao, appUrlParam) {
  try {
    if (!escolaNome) {
      Logger.log('Aviso: Nenhum nome de escola informado.');
      return false;
    }
    const dest = adminEmail();
    if (!dest) {
      Logger.log('Aviso: E-mail da SEMED não configurado. Notificação de finalização não enviada.');
      return false;
    }
    const rawBase = appUrlParam || appUrl() || URL_PADRAO_SISTEMA || '';
    const base = /^https?:\/\//i.test(rawBase) ? rawBase : '';
    const link = base ? (base + (base.includes('?') ? '&' : '?') + 'admin=1') : '';

    const title = 'Relatório da Realidade Escolar 2026 Finalizado';
    const greeting = `Olá, equipe da SEMED.<br>A unidade escolar abaixo concluiu o preenchimento e assinou todas as etapas do Relatório da Realidade Escolar 2026:`;

    const cards = `
    <!-- Resumo de Conclusão -->
    <tr>
      <td style="padding:20px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EEF5F1" style="padding:16px 20px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:12px;line-height:16px;color:#5B6B64;">Unidade escolar</div>
              <div style="margin-top:2px;font-size:17px;line-height:23px;font-weight:bold;color:#1F5A45;">${escapeHtml(escolaNome)}</div>
              
              <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Responsável pelo envio</div>
              <div style="margin-top:2px;font-size:15px;line-height:21px;font-weight:bold;color:#1B2621;">${escapeHtml(responsavelNome || 'Gestor(a)')} (${escapeHtml(responsavelFuncao || 'Equipe Diretiva')})</div>
              
              <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Data de finalização</div>
              <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${quando(new Date())}</div>

              <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Situação</div>
              <div style="margin-top:2px;font-size:14px;line-height:20px;font-weight:bold;color:#2F7A62;">✓ Todas as 30 etapas concluídas e assinadas</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>`;

    const html = emailLayoutBase(title, greeting, cards, 'Abrir painel administrativo', link);

    const plainText = `Relatório da Realidade Escolar 2026 Finalizado

Unidade Escolar: ${escolaNome}
Responsável: ${responsavelNome || 'Gestor(a)'} (${responsavelFuncao || 'Equipe Diretiva'})
Data: ${quando(new Date())}
Status: Todas as 30 etapas concluídas e assinadas

Acesse o painel administrativo da SEMED para consultar ou imprimir:
${link || '(Acesse o painel administrativo)'}

---
Prefeitura Municipal de Lagoa da Canoa · Secretaria Municipal de Educação`;

    MailApp.sendEmail({
      to: dest,
      subject: '[SEMED] Relatório Finalizado – ' + escolaNome,
      body: plainText,
      htmlBody: html,
      name: 'Relatório Escolar 2026'
    });
    return true;
  } catch (err) {
    Logger.log('Erro ao enviar e-mail de finalização: ' + err);
    return false;
  }
}

function enviarEmailCorrecao(escolaNome, responsavelNome, responsavelFuncao, etapaId, etapaTitulo, appUrlParam) {
  try {
    if (!escolaNome) {
      Logger.log('Aviso: Nenhum nome de escola informado.');
      return false;
    }
    const dest = adminEmail();
    if (!dest) {
      Logger.log('Aviso: E-mail da SEMED não configurado. Notificação de correção não enviada.');
      return false;
    }
    const rawBase = appUrlParam || appUrl() || URL_PADRAO_SISTEMA || '';
    const base = /^https?:\/\//i.test(rawBase) ? rawBase : '';
    const link = base ? (base + (base.includes('?') ? '&' : '?') + 'admin=1') : '';

    const title = 'Ajuste enviado para revisão da SEMED';
    const greeting = `Olá, equipe da SEMED.<br>A unidade escolar abaixo enviou o ajuste solicitado no Relatório da Realidade Escolar 2026. Acesse o painel para analisar e aprovar:`;

    const cards = `
    <!-- Escola e etapa -->
    <tr>
      <td style="padding:20px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EEF5F1" style="padding:14px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:12px;line-height:16px;color:#5B6B64;">Escola</div>
              <div style="margin-top:2px;font-size:16px;line-height:22px;font-weight:bold;color:#1F5A45;">${escapeHtml(escolaNome)}</div>
              <div style="margin-top:10px;font-size:12px;line-height:16px;color:#5B6B64;">Etapa corrigida</div>
              <div style="margin-top:2px;font-size:15px;line-height:21px;font-weight:bold;color:#1B2621;">${escapeHtml(etapaTitulo || etapaId)}</div>
              <div style="margin-top:10px;font-size:12px;line-height:16px;color:#5B6B64;">Responsável pelo envio</div>
              <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${escapeHtml(responsavelNome || 'Gestor(a)')} (${escapeHtml(responsavelFuncao || 'Equipe Diretiva')})</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>

    <!-- Status da revisão -->
    <tr>
      <td style="padding:14px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#2B6CB0" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EBF8FF" style="padding:16px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:13px;line-height:18px;font-weight:bold;color:#2B6CB0;">Situação da etapa</div>
              <div style="margin-top:6px;font-size:16px;line-height:24px;color:#1A365D;">Aguardando análise e aprovação da SEMED</div>
              <div style="margin-top:6px;font-size:12px;color:#4A5568;">Enviado em: ${quando(new Date())}</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>`;

    const html = emailLayoutBase(title, greeting, cards, 'Ver e aprovar no painel', link);

    const plainText = `Ajuste enviado para revisão da SEMED

Unidade Escolar: ${escolaNome}
Etapa Corrigida: ${etapaTitulo || etapaId}
Responsável: ${responsavelNome || 'Gestor(a)'} (${responsavelFuncao || 'Equipe Diretiva'})
Data: ${quando(new Date())}

Acesse o painel administrativo da SEMED para analisar e aprovar:
${link || '(Acesse o painel administrativo)'}

---
Prefeitura Municipal de Lagoa da Canoa · Secretaria Municipal de Educação`;

    MailApp.sendEmail({
      to: dest,
      subject: '[SEMED] Correção Enviada – ' + escolaNome + ' (' + (etapaTitulo || etapaId) + ')',
      body: plainText,
      htmlBody: html,
      name: 'Relatório Escolar 2026'
    });
    return true;
  } catch (err) {
    Logger.log('Erro ao enviar e-mail de correção: ' + err);
    return false;
  }
}

/**
 * Função para testar o envio de e-mails e autorizar as permissões do Google diretamente pelo editor do Apps Script.
 * Selecione esta função no menu superior do Apps Script e clique em "Executar".
 */
function testarEnvioEmail() {
  const emailAdmin = adminEmail() || (typeof Session !== 'undefined' && Session.getActiveUser ? Session.getActiveUser().getEmail() : '');
  const escComEmail = escolas().find(x => x.email);
  const dest = emailAdmin || (escComEmail ? escComEmail.email : '');

  if (!dest) {
    Logger.log('Atenção: Nenhum e-mail de destino encontrado para o teste. Configure o e-mail da SEMED no painel de administração ou cadastre um e-mail para alguma escola.');
    return false;
  }

  const link = appUrl() || URL_PADRAO_SISTEMA || '';
  const title = 'Teste de Notificação por E-mail';
  const greeting = 'Olá!<br>Este e-mail confirma que o serviço de envio do <strong>Relatório da Realidade Escolar 2026</strong> está ativo, com alta entregabilidade diretamente na Caixa de Entrada.';

  const cards = `
  <tr>
    <td style="padding:20px 36px 0 36px;">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
        <tr>
          <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
          <td bgcolor="#EEF5F1" style="padding:16px 20px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
            <div style="font-size:12px;line-height:16px;color:#5B6B64;">Status do serviço</div>
            <div style="margin-top:2px;font-size:16px;line-height:22px;font-weight:bold;color:#1F5A45;">✓ MailApp operacional (Alta Entregabilidade)</div>
            
            <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Data e hora do teste</div>
            <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${new Date().toLocaleString('pt-BR')}</div>
            
            <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Endereço de destino</div>
            <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${escapeHtml(dest)}</div>

            <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Endereço do sistema (GitHub Pages)</div>
            <div style="margin-top:2px;font-size:13px;line-height:19px;color:#1F5A45;word-break:break-all;"><b>${escapeHtml(link)}</b></div>
          </td>
        </tr>
      </table>
    </td>
  </tr>`;

  const html = emailLayoutBase(title, greeting, cards, 'Acessar Relatório Escolar 2026', link, 'Mensagem de teste gerada pelo editor do Apps Script.');

  const plainText = `Teste de Notificação por E-mail – Relatório da Realidade Escolar 2026

Olá!
Este e-mail confirma que o serviço de envio do Relatório da Realidade Escolar 2026 está ativo e configurado com alta entregabilidade.

Destino: ${dest}
Data: ${new Date().toLocaleString('pt-BR')}
Link: ${link}

---
Prefeitura Municipal de Lagoa da Canoa · Secretaria Municipal de Educação`;

  MailApp.sendEmail({
    to: dest,
    subject: 'Relatório Escolar 2026 – Confirmação de Notificações SEMED',
    body: plainText,
    htmlBody: html,
    name: 'Relatório Escolar 2026'
  });

  Logger.log('Sucesso! E-mail de teste enviado para: ' + dest);
  return true;
}
/* ---------- roteador ---------- */
function roteia(r) {
  const a = String(r.action || ''), cpf = so(r.cpf);
  if (r.appUrl) gravaAppUrl(r.appUrl);

  if (a.indexOf('admin_') === 0) {
    const s = String(r.senha || '').trim().toLowerCase();
    const esperada = String(SENHA_ADMIN || '').trim().toLowerCase();
    if (s !== esperada) return { ok: false, erro: 'Senha incorreta.' };
    return admin(r);
  }
  if (a === 'foto') {
    const s = String(r.senha || '').trim().toLowerCase();
    const esperada = String(SENHA_ADMIN || '').trim().toLowerCase();
    if (s !== esperada) { const e = dono(cpf, r.escola); if (e) return { ok: false, erro: e }; }
    return foto(r.id);
  }

  if (a === 'login') {
    if (cpf.length !== 11) return { ok: false, erro: 'CPF inválido. Confira os 11 números.' };
    return resumo(cpf);
  }
  if (a === 'disponiveis') return { ok: true, escolas: escolas().filter(x => !x.cpf).map(x => x.escola) };
  
  if (a === 'vincular') {
    const nome = String(r.nome || '').trim();
    const email = String(r.email || '').trim().toLowerCase();
    if (cpf.length !== 11) return { ok: false, erro: 'CPF inválido.' };
    if (nome.split(/\s+/).length < 2) return { ok: false, erro: 'Informe seu nome completo.' };
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { ok: false, erro: 'Informe um e-mail válido para receber notificações da SEMED.' };
    }
    const x = escolas().find(y => y.escola === r.escola);
    if (!x) return { ok: false, erro: 'Escola não encontrada.' };
    if (x.cpf && x.cpf !== cpf) return { ok: false, ocupada: true, erro: 'Esta escola acabou de ser vinculada por outra pessoa. Escolha outra.' };
    
    garantirColunasEscolas(aba('Escolas'));
    aba('Escolas').getRange(x.row, 2, 1, 5).setValues([[cpf, nome, r.funcao || '', email, new Date()]]);
    _invalidaEscolas();
    return resumo(cpf);
  }

  if (a === 'atualizar_email') {
    const email = String(r.email || '').trim().toLowerCase();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, erro: 'Informe um e-mail válido.' };
    const x = escolas().find(y => y.escola === r.escola && y.cpf === cpf);
    if (!x) return { ok: false, erro: 'Escola não vinculada a este CPF.' };
    garantirColunasEscolas(aba('Escolas'));
    aba('Escolas').getRange(x.row, 5).setValue(email);
    _invalidaEscolas();
    return { ok: true, email };
  }

  const erro = dono(cpf, r.escola);
  if (erro) return { ok: false, erro };

  if (a === 'load') {
    const d = respostasEscola(r.escola);
    const esc = escolas().find(x => x.escola === r.escola);
    return {
      ok: true,
      respostas: d.respostas,
      concluidas: d.concluidas,
      prazo: prazo(),
      encerrado: encerrado(),
      obs: obsEscola(r.escola),
      email: esc ? (esc.email || '') : ''
    };
  }
  if (a === 'save') {
    if (!r.etapa) return { ok: false, erro: 'Etapa inválida.' };
    if (encerrado() && !pendente(r.escola, r.etapa))
      return { ok: false, erro: 'O prazo para edição terminou em ' + br(prazo()) + '. O relatório está disponível apenas para visualização e impressão.' };
    salva(cpf, r);

    const esc = escolas().find(x => x.escola === r.escola);
    const respNome = esc ? esc.nome : (r.nome || '');
    const respFunc = esc ? esc.funcao : '';

    const deveEnviarCorrecao = !!(r.concluida && pendente(r.escola, r.etapa));
    if (deveEnviarCorrecao) atende(r.escola, r.etapa);
    const deveEnviarFim = !!(r.etapa === 'fim' && r.concluida);

    if (deveEnviarCorrecao || deveEnviarFim) {
      releaseActiveLock();
      if (deveEnviarCorrecao) enviarEmailCorrecao(r.escola, respNome, respFunc, r.etapa, r.titulo || '', r.appUrl);
      if (deveEnviarFim) enviarEmailFinalizacao(r.escola, respNome, respFunc, r.appUrl);
    }

    return { ok: true };
  }
  if (a === 'upload') {
    if (encerrado() && !pendente(r.escola, 'anexo')) return { ok: false, erro: 'O prazo para edição terminou.' };
    if (!r.data) return { ok: false, erro: 'Imagem inválida.' };
    const blob = Utilities.newBlob(Utilities.base64Decode(r.data), 'image/jpeg', String(r.escola).slice(0, 40) + ' – ' + (r.nome || 'evidencia.jpg'));
    return { ok: true, id: pasta().createFile(blob).getId() };
  }
  return { ok: false, erro: 'Ação inválida.' };
}

function salva(cpf, r) {
  const s = aba('Respostas');
  const lastRow = s.getLastRow();
  let n = -1;
  if (lastRow > 1) {
    const bc = s.getRange(2, 2, lastRow - 1, 2).getValues();
    n = bc.findIndex(l => String(l[0]).trim() === r.escola && l[1] === r.etapa);
  }
  const valor = String(r.valor == null ? '' : r.valor).slice(0, 49000);
  const agora = new Date();
  if (n >= 0) {
    const rowNum = n + 2;
    const concl = !!r.concluida || sim(s.getRange(rowNum, 7).getValue());
    s.getRange(rowNum, 1, 1, 7).setValues([[cpf, r.escola, r.etapa, r.titulo || '', valor, agora, concl]]);
  } else {
    s.appendRow([cpf, r.escola, r.etapa, r.titulo || '', valor, agora, !!r.concluida]);
  }
}

function atende(escola, etapa) {
  const s = aba('Observacoes'), d = s.getDataRange().getValues();
  const n = d.findIndex((l, k) => k > 0 && String(l[0]).trim() === escola && l[1] === etapa);
  if (n > 0) s.getRange(n + 1, 6, 1, 2).setValues([['atendida', hoje()]]);
  _CACHE.obs = null;
}

/* ---------- painel administrativo ---------- */
function admin(r) {
  const a = r.action;
  if (a === 'admin_resumo') {
    const agg = {}, pend = {}, rev = {};
    const sResp = aba('Respostas'), lrResp = sResp.getLastRow();
    if (lrResp > 1) {
      const bc = sResp.getRange(2, 2, lrResp - 1, 2).getValues();
      const fg = sResp.getRange(2, 6, lrResp - 1, 2).getValues();
      for (let idx = 0; idx < bc.length; idx++) {
        const k = String(bc[idx][0]).trim(); if (!k) continue;
        const g = agg[k] = agg[k] || { c: {}, n: 0, u: null };
        g.n++; if (sim(fg[idx][1])) g.c[bc[idx][1]] = 1;
        if (fg[idx][0] instanceof Date && (!g.u || fg[idx][0] > g.u)) g.u = fg[idx][0];
      }
    }
    const sObs = aba('Observacoes'), lrObs = sObs.getLastRow();
    if (lrObs > 1) {
      sObs.getRange(2, 1, lrObs - 1, 6).getValues().forEach(l => {
        const st = String(l[5] || '');
        const k = String(l[0]).trim();
        if (st === 'pendente') { pend[k] = (pend[k] || 0) + 1; }
        else if (st === 'atendida' || st === 'revisao') { rev[k] = (rev[k] || 0) + 1; }
      });
    }
    return {
      ok: true,
      prazo: prazo(),
      emailAdmin: adminEmail(),
      escolas: escolas().map(x => {
        const g = agg[x.escola] || { c: {}, n: 0, u: null };
        return {
          escola: x.escola,
          responsavel: x.nome,
          funcao: x.funcao,
          email: x.email || '',
          cpf: x.cpf ? '***.' + x.cpf.slice(3, 6) + '.' + x.cpf.slice(6, 9) + '-**' : '',
          feitas: Object.keys(g.c).length,
          total: r.total,
          fim: !!g.c.fim,
          iniciada: g.n > 0,
          pend: pend[x.escola] || 0,
          rev: rev[x.escola] || 0,
          atualizado: g.u ? quando(g.u) : ''
        };
      })
    };
  }
  if (a === 'admin_relatorio') {
    const d = respostasEscola(r.escola);
    const escObj = escolas().find(x => x.escola === r.escola);
    return {
      ok: true,
      respostas: d.respostas,
      concluidas: d.concluidas,
      obs: obsEscola(r.escola),
      email: escObj ? (escObj.email || '') : '',
      responsavel: escObj ? (escObj.nome || '') : ''
    };
  }
  if (a === 'admin_lote') {
    const respPorEsc = {}, concPorEsc = {};
    const sResp = aba('Respostas'), lrResp = sResp.getLastRow();
    if (lrResp > 1) {
      sResp.getRange(2, 2, lrResp - 1, 6).getValues().forEach(l => {
        const esc = String(l[0] || '').trim(); if (!esc) return;
        if (!respPorEsc[esc]) { respPorEsc[esc] = {}; concPorEsc[esc] = []; }
        respPorEsc[esc][l[1]] = l[3];
        if (sim(l[5])) concPorEsc[esc].push(l[1]);
      });
    }
    const obsPorEsc = {};
    const sObs = aba('Observacoes'), lrObs = sObs.getLastRow();
    if (lrObs > 1) {
      sObs.getRange(2, 1, lrObs - 1, 7).getValues().forEach(l => {
        const esc = String(l[0] || '').trim(); if (!esc) return;
        if (!obsPorEsc[esc]) obsPorEsc[esc] = {};
        obsPorEsc[esc][l[1]] = { texto: l[3], data: dia(l[4]), status: String(l[5] || 'pendente'), atendida: dia(l[6]) };
      });
    }
    const lote = {};
    escolas().forEach(x => {
      lote[x.escola] = {
        ok: true,
        respostas: respPorEsc[x.escola] || {},
        concluidas: concPorEsc[x.escola] || [],
        obs: obsPorEsc[x.escola] || {},
        email: x.email || '',
        responsavel: x.nome || ''
      };
    });
    return { ok: true, lote };
  }
  if (a === 'admin_add') {
    const n = String(r.escola || '').trim();
    if (n.length < 3) return { ok: false, erro: 'Informe o nome da escola.' };
    if (escolas().some(x => x.escola.toLowerCase() === n.toLowerCase())) return { ok: false, erro: 'Esta escola já está cadastrada.' };
    garantirColunasEscolas(aba('Escolas'));
    aba('Escolas').appendRow([n, '', '', '', '', '']);
    _invalidaEscolas();
    return { ok: true };
  }
  if (a === 'admin_liberar') {
    const x = escolas().find(y => y.escola === r.escola);
    if (x) aba('Escolas').getRange(x.row, 2, 1, 5).clearContent();
    _invalidaEscolas();
    return { ok: true };
  }
  if (a === 'admin_excluir') {
    const x = escolas().find(y => y.escola === r.escola);
    if (x) aba('Escolas').deleteRow(x.row);
    _invalidaEscolas();
    return { ok: true };
  }
  if (a === 'admin_prazo') {
    const p = String(r.prazo || '');
    if (p && !/^\d{4}-\d{2}-\d{2}$/.test(p)) return { ok: false, erro: 'Data inválida.' };
    gravaPrazo(p);
    return { ok: true, prazo: p };
  }
  if (a === 'admin_email') {
    const em = String(r.email || '').trim().toLowerCase();
    if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) return { ok: false, erro: 'Informe um e-mail válido.' };
    gravaAdminEmail(em);
    return { ok: true, email: em };
  }
  if (a === 'admin_set_email') {
    const em = String(r.email || '').trim().toLowerCase();
    if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) return { ok: false, erro: 'Informe um e-mail válido.' };
    const x = escolas().find(y => y.escola === r.escola);
    if (!x) return { ok: false, erro: 'Escola não encontrada.' };
    garantirColunasEscolas(aba('Escolas'));
    aba('Escolas').getRange(x.row, 5).setValue(em);
    _invalidaEscolas();
    return { ok: true, email: em };
  }
  if (a === 'admin_obs') {
    if (!escolas().some(x => x.escola === r.escola)) return { ok: false, erro: 'Escola não encontrada.' };
    const texto = String(r.texto || '').trim().slice(0, 4000);
    const s = aba('Observacoes'), d = s.getDataRange().getValues();
    const n = d.findIndex((l, k) => k > 0 && String(l[0]).trim() === r.escola && l[1] === r.etapa);
    _CACHE.obs = null;
    if (!texto) { if (n > 0) s.deleteRow(n + 1); return { ok: true }; }
    const linha = [r.escola, r.etapa, r.titulo || '', texto, hoje(), 'pendente', ''];
    if (n > 0) s.getRange(n + 1, 1, 1, 7).setValues([linha]); else s.appendRow(linha);
    
    // Libera o lock antes de enviar e-mail (evita travar outras requisições)
    releaseActiveLock();
    const enviado = enviarEmailObservacao(r.escola, r.etapa, r.titulo || '', texto, r.appUrl);
    return { ok: true, emailEnviado: enviado };
  }
  if (a === 'admin_aprovar') {
    const s = aba('Observacoes'), d = s.getDataRange().getValues();
    const n = d.findIndex((l, k) => k > 0 && String(l[0]).trim() === r.escola && l[1] === r.etapa);
    _CACHE.obs = null;
    if (n > 0) s.getRange(n + 1, 6, 1, 2).setValues([['aprovada', hoje()]]);
    return { ok: true };
  }
  return { ok: false, erro: 'Ação inválida.' };
}

/* ---------- fotos no Drive ---------- */
function pasta() {
  if (_CACHE.pasta) return _CACHE.pasta;
  const props = PropertiesService.getScriptProperties();
  const fid = props.getProperty('FOLDER_ID_FOTOS');
  if (fid) {
    try {
      const f = DriveApp.getFolderById(fid);
      if (f && !f.isTrashed()) { _CACHE.pasta = f; return f; }
    } catch (x) { }
  }
  const it = DriveApp.getFoldersByName(PASTA_FOTOS);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_FOTOS);
  try { props.setProperty('FOLDER_ID_FOTOS', folder.getId()); } catch (x) { }
  _CACHE.pasta = folder;
  return folder;
}
function foto(id) {
  try {
    const f = DriveApp.getFileById(id), pid = pasta().getId(), p = f.getParents();
    let dentro = false;
    while (p.hasNext()) if (p.next().getId() === pid) dentro = true;
    if (!dentro) return { ok: false, erro: 'Arquivo não permitido.' };
    return { ok: true, data: 'data:' + (f.getMimeType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(f.getBlob().getBytes()) };
  } catch (err) {
    return { ok: false, erro: 'Foto não encontrada.' };
  }
}
