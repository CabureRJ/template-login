// ==================== TEMPLATE DE SISTEMA DE AUTENTICAÇÃO ====================
// Sistema completo de login + recuperação de senha para Google Apps Script
// Versão: 1.0 | Data: 21/10/2025
//
// INSTRUÇÕES DE USO:
// 1. Crie uma planilha Google Sheets e pegue o ID
// 2. Substitua SPREADSHEET_ID abaixo
// 3. Crie 3 arquivos HTML: login.html, redefinir-senha.html, dashboard.html
// 4. Execute setupSistemaAutenticacao() para criar aba Logins
// 5. Execute criarPrimeiroUsuario() para criar admin inicial
// 6. Faça deploy como Web App (Executar como: Eu, Acesso: Qualquer pessoa)
// ==================== CONFIGURAÇÕES ====================

const NOME_SISTEMA = 'Nome do Sistema'; // ⬅️ ALTERE AQUI
// Branding (logo) centralizado
const BRAND_LOGO_URL = 'https://placehold.co/200x200/EEE/31343C?text=SEU+LOGO'; // ⬅️ ALTERE AQUI
const BRAND_LOGO_ALT = 'Logo do Sistema';
const SPREADSHEET_ID = '1Yl59ohPhkSBuu2T28xOWOMMfp0nZ0Rgr7koIDbiH_cg'; // ⬅️ ALTERE AQUI
const LOGINS_SHEET_NAME = 'Logins';
const SESSION_DURATION_HOURS = 8;
const RECUPERACAO_COOLDOWN_MINUTOS = 5;

// ==================== FUNÇÕES DE INCLUDE ====================

/**
 * Inclui arquivos HTML (usado para CSS e scripts compartilhados)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ==================== ROTEAMENTO (doGet) ====================

/**
 * Função principal de roteamento
 * URLs disponíveis:
 * - /exec (padrão) → index.html ou dashboard.html
 * - /exec?page=login → login.html
 * - /exec?page=redefinir-senha&token=XXX → redefinir-senha.html
 * - /exec?page=dashboard → dashboard.html (página protegida)
 */
function doGet(e) {
  const page = e.parameter.page || 'index';
  
  // ===== PÁGINA DE LOGIN =====
  if (page === 'login') {
    const template = HtmlService.createTemplateFromFile('login');
    // Injeta branding
    template.LOGO_URL = BRAND_LOGO_URL;
    template.LOGO_ALT = BRAND_LOGO_ALT;
    template.NOME_SISTEMA = NOME_SISTEMA;
    return template.evaluate()
      .setTitle('Login - ' + NOME_SISTEMA)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  
  // ===== PÁGINA DE REDEFINIÇÃO DE SENHA =====
  if (page === 'redefinir-senha') {
    const template = HtmlService.createTemplateFromFile('redefinir-senha');
    // CRÍTICO: Injeção server-side do token (solução para CORS em iframes)
    template.tokenFromUrl = e.parameter.token || '';
    template.scriptUrl = ScriptApp.getService().getUrl();
    // Injeta branding
    template.LOGO_URL = BRAND_LOGO_URL;
    template.LOGO_ALT = BRAND_LOGO_ALT;
    template.NOME_SISTEMA = NOME_SISTEMA;
    return template.evaluate()
      .setTitle('Redefinir Senha - ' + NOME_SISTEMA)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  
  // ===== PÁGINA PROTEGIDA (DASHBOARD) =====
  if (page === 'dashboard') {
    const template = HtmlService.createTemplateFromFile('dashboard');
    template.scriptUrl = ScriptApp.getService().getUrl();
    // Injeta branding
    template.LOGO_URL = BRAND_LOGO_URL;
    template.LOGO_ALT = BRAND_LOGO_ALT;
    template.NOME_SISTEMA = NOME_SISTEMA;
    return template.evaluate()
      .setTitle('Dashboard - ' + NOME_SISTEMA)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  // ===== PÁGINA ADMIN (CRUD DE USUÁRIOS) =====
  if (page === 'admin') {
    const template = HtmlService.createTemplateFromFile('admin-usuarios');
    template.scriptUrl = ScriptApp.getService().getUrl();
    // Injeta branding
    template.LOGO_URL = BRAND_LOGO_URL;
    template.LOGO_ALT = BRAND_LOGO_ALT;
    template.NOME_SISTEMA = NOME_SISTEMA;
    return template.evaluate()
      .setTitle('Admin - ' + NOME_SISTEMA)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  
  // ===== PÁGINA PADRÃO =====
  const template = HtmlService.createTemplateFromFile('index');
  // Injeta a URL do script para uso nos links (ex.: botão Entrar)
  template.scriptUrl = ScriptApp.getService().getUrl();
  // Injeta branding
  template.LOGO_URL = BRAND_LOGO_URL;
  template.LOGO_ALT = BRAND_LOGO_ALT;
  template.NOME_SISTEMA = NOME_SISTEMA;
  return template.evaluate()
    .setTitle(NOME_SISTEMA)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ==================== FUNÇÕES DE SHEETS ====================

/**
 * Retorna ou cria a aba de logins
 */
function getLoginsSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(LOGINS_SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(LOGINS_SHEET_NAME);
    
    // Cabeçalhos
    const headers = [
      'Email',                  // A
      'Senha Hash',             // B
      'Nivel_Acesso',           // C (Admin/User)
      'Ativo',                  // D
      'Último Acesso',          // E
      'Token Recuperação',      // F
      'Token Expira',           // G
      'Último Token Enviado'    // H
    ];
    sheet.appendRow(headers);
    
    // Formatação do cabeçalho
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#4285F4');
    headerRange.setFontColor('#FFFFFF');
    
    // Larguras das colunas
    sheet.setColumnWidth(1, 250); // Email
    sheet.setColumnWidth(2, 150); // Senha Hash
  sheet.setColumnWidth(3, 100); // Nivel_Acesso
  sheet.setColumnWidth(4, 80);  // Ativo
  sheet.setColumnWidth(5, 180); // Último Acesso
  sheet.setColumnWidth(6, 150); // Token Recuperação
  sheet.setColumnWidth(7, 180); // Token Expira
  sheet.setColumnWidth(8, 180); // Último Token Enviado
    
    // Formatação de data/hora
  sheet.getRange(2, 5, sheet.getMaxRows() - 1, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  sheet.getRange(2, 7, sheet.getMaxRows() - 1, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  sheet.getRange(2, 8, sheet.getMaxRows() - 1, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  }
  
  return sheet;
}

// ==================== CRIPTOGRAFIA ====================

/**
 * Gera hash SHA-256 de uma senha
 */
function hashSenha(senha) {
  const rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, senha);
  let hash = '';
  for (let i = 0; i < rawHash.length; i++) {
    const byte = rawHash[i];
    if (byte < 0) {
      hash += (byte + 256).toString(16).padStart(2, '0');
    } else {
      hash += byte.toString(16).padStart(2, '0');
    }
  }
  return hash;
}

/**
 * Gera token aleatório único
 */
function gerarToken() {
  return Utilities.getUuid().replace(/-/g, '');
}

// ==================== VALIDAÇÕES ====================

/**
 * Valida formato básico de e-mail (pragmático)
 */
function isEmailValido(email) {
  // Alinhado com a validação do frontend (validarEmailInteligente)
  if (!email) return false;
  // Normaliza e remove caracteres invisíveis/conversões comuns
  let e = String(email);
  try { e = e.normalize('NFKC'); } catch (_) { /* ignore */ }
  // Mapa de caracteres confusos para ASCII
  e = e.replace(/[\uFF20\uFF0E\u3002\uFF61\u00B7\u2219]/g, function(ch){
    if (ch === '\uFF20') return '@';
    return '.';
  });
  // Remove zero-width/NBSP e bidi marks
  e = e.replace(/[\u2000-\u200F\u2028\u2029\u202A-\u202E\u2060-\u206F\uFEFF\u00A0]/g, '').trim();
  if (!e) return false;

  // Sem espaços, contém @, domínio com ponto e TLD >= 2
  const basic = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
  if (!basic.test(e)) return false;

  // Bloqueia ".." (duplo ponto) e pontos nas extremidades das partes
  if (e.includes('..')) return false;
  const parts = e.split('@');
  if (parts.length !== 2) return false;
  const local = parts[0];
  const domain = parts[1].toLowerCase();
  if (!local || !domain) return false;
  if (local.startsWith('.') || local.endsWith('.')) return false;
  if (domain.startsWith('.') || domain.endsWith('.')) return false;

  // Mantém pragmatismo: aceita qualquer domínio que passe pelo formato básico
  return true;
}

// ==================== GERENCIAMENTO DE SESSÕES ====================

/**
 * Salva sessão no Properties Service (server-side)
 */
function salvarSessao(token, email) {
  try {
    const scriptProperties = PropertiesService.getScriptProperties();
    const agora = new Date().getTime();
    const expira = agora + (SESSION_DURATION_HOURS * 60 * 60 * 1000);
    
    const sessionData = {
      email: email,
      criado: agora,
      expira: expira
    };
    
    scriptProperties.setProperty('session_' + token, JSON.stringify(sessionData));
    Logger.log('Sessão criada: ' + email);
    return true;
  } catch (error) {
    Logger.log('Erro ao salvar sessão: ' + error.message);
    return false;
  }
}

/**
 * Valida se token de sessão é válido
 */
function validarSessao(token) {
  try {
    if (!token || token.trim() === '') {
      return { valid: false, message: 'Token não fornecido' };
    }
    
    const scriptProperties = PropertiesService.getScriptProperties();
    const sessionJson = scriptProperties.getProperty('session_' + token);
    
    if (!sessionJson) {
      return { valid: false, message: 'Sessão não encontrada' };
    }
    
    const session = JSON.parse(sessionJson);
    const agora = new Date().getTime();
    
    // Verifica expiração
    if (agora > session.expira) {
      scriptProperties.deleteProperty('session_' + token);
      return { 
        valid: false, 
        expired: true, 
        message: 'Sessão expirada. Faça login novamente.' 
      };
    }
    
    return { 
      valid: true, 
      email: session.email,
      expira: session.expira
    };
  } catch (error) {
    Logger.log('Erro ao validar sessão: ' + error.message);
    return { 
      valid: false, 
      message: 'Erro ao validar sessão' 
    };
  }
}

/**
 * Invalida sessão (logout)
 */
function invalidarSessao(token) {
  try {
    if (!token) {
      return { success: false, message: 'Token não fornecido' };
    }
    
    const scriptProperties = PropertiesService.getScriptProperties();
    scriptProperties.deleteProperty('session_' + token);
    
    Logger.log('Sessão encerrada');
    return { success: true, message: 'Logout realizado com sucesso' };
  } catch (error) {
    Logger.log('Erro ao encerrar sessão: ' + error.message);
    return { 
      success: false, 
      message: 'Erro ao encerrar sessão' 
    };
  }
}

/**
 * Altera a própria senha do usuário autenticado
 */
function alterarSenhaAutenticado(token, novaSenha) {
  const sess = validarSessao(token);
  if (!sess.valid) {
    return { success: false, message: sess.message || 'Sessão inválida' };
  }
  return alterarSenhaUsuario(sess.email, novaSenha);
}

/**
 * Remove sessões expiradas (manutenção - executar periodicamente)
 */
function limparSessoesExpiradas() {
  try {
    const scriptProperties = PropertiesService.getScriptProperties();
    const allProps = scriptProperties.getProperties();
    let removidas = 0;
    const agora = new Date().getTime();
    
    for (const key in allProps) {
      if (key.startsWith('session_')) {
        try {
          const session = JSON.parse(allProps[key]);
          
          if (agora > session.expira) {
            scriptProperties.deleteProperty(key);
            removidas++;
          }
        } catch (e) {
          scriptProperties.deleteProperty(key);
          removidas++;
        }
      }
    }
    
    Logger.log(removidas + ' sessão(ões) expirada(s) removida(s)');
    return { 
      success: true, 
      removidas: removidas 
    };
  } catch (error) {
    Logger.log('Erro ao limpar sessões: ' + error.message);
    return { 
      success: false, 
      message: 'Erro ao limpar sessões' 
    };
  }
}

// ==================== AUTENTICAÇÃO ====================
/**
 * Ping leve para pré-aquecer o runtime
 */
function ping() {
  return { ok: true, ts: Date.now() };
}

/** Localiza a linha do usuário pelo e-mail (coluna A) de forma eficiente */
function _findUserRowByEmail(sheet, emailLower) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  const range = sheet.getRange(2, 1, lastRow - 1, 1); // apenas coluna A (emails)
  const finder = range.createTextFinder(emailLower)
    .matchCase(false)
    .matchEntireCell(true);
  const found = finder.findNext();
  return found ? found.getRow() : -1; // índice absoluto na planilha
}

/**
 * Verifica se token pertence a um admin válido
 */
function verificarAdmin(token) {
  const sess = validarSessao(token);
  if (!sess.valid) return { authorized: false, message: sess.message };
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    const target = String(sess.email).toLowerCase().trim();
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dbEmail = String(row[0] || '').toLowerCase().trim();
      if (dbEmail === target) {
        const nivel = String(row[2] || '').toLowerCase(); // C: Nivel_Acesso
        const authorized = nivel === 'admin';
        return { authorized, email: sess.email, nivelAcesso: row[2] || '' };
      }
    }
    return { authorized: false, message: 'Usuário não encontrado' };
  } catch (e) {
    Logger.log('Erro em verificarAdmin: ' + e.message);
    return { authorized: false, message: 'Erro ao verificar permissão' };
  }
}

/**
 * Valida credenciais de login
 */
function validarLogin(email, senha) {
  try {
    const sheet = getLoginsSheet();
    const emailLower = String(email).toLowerCase().trim();
    const senhaHash = hashSenha(senha);

    // Localiza rapidamente a linha pelo e-mail
    const rowIndex = _findUserRowByEmail(sheet, emailLower);
    if (rowIndex === -1) {
      return { success: false, message: 'E-mail ou senha incorretos.' };
    }

    // Busca apenas a linha encontrada (colunas A-D pelo menos)
    const row = sheet.getRange(rowIndex, 1, 1, 4).getValues()[0];
    const dbEmail = String(row[0]).toLowerCase().trim();
    const dbSenhaHash = String(row[1]).trim();
    const ativo = row[3]; // D: Ativo

    if (dbEmail !== emailLower) {
      return { success: false, message: 'E-mail ou senha incorretos.' };
    }
    // Verifica se está ativo
    if (ativo !== true && String(ativo).toLowerCase() !== 'true' && String(ativo).toLowerCase() !== 'sim') {
      return { success: false, message: 'Usuário inativo. Entre em contato com o administrador.' };
    }
    // Verifica senha
    if (dbSenhaHash !== senhaHash) {
      return { success: false, message: 'E-mail ou senha incorretos.' };
    }

    // Atualiza último acesso (sem formatar para reduzir latência)
    try { sheet.getRange(rowIndex, 5).setValue(new Date()); } catch (_) {}

    // Gera token de sessão
    const token = gerarToken();
    salvarSessao(token, emailLower);

    // URL da página protegida (dashboard)
    const dashboardUrl = ScriptApp.getService().getUrl() + '?page=dashboard';

    Logger.log('Login bem-sucedido: ' + emailLower);
    return { success: true, message: 'Login realizado com sucesso', token, email: emailLower, dashboardUrl };
    
  } catch (error) {
    Logger.log('Erro ao validar login: ' + error.message);
    return {
      success: false,
      message: 'Erro ao validar login'
    };
  }
}

/**
 * Recupera senha enviando e-mail com link de redefinição
 */
function recuperarSenha(email) {
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    
    const emailLower = email.toLowerCase().trim();
    
    // Procura usuário
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dbEmail = String(row[0]).toLowerCase().trim();
      
      if (dbEmail === emailLower) {
        const rowIndex = i + 1;
        
        // Rate limiting - impede spam
  const ultimoEnvio = row[7]; // H: Último Token Enviado
        if (ultimoEnvio) {
          const agora = new Date();
          const diffMinutos = (agora - new Date(ultimoEnvio)) / 1000 / 60;
          
          if (diffMinutos < RECUPERACAO_COOLDOWN_MINUTOS) {
            const minutosRestantes = Math.ceil(RECUPERACAO_COOLDOWN_MINUTOS - diffMinutos);
            return {
              success: false,
              message: `Aguarde ${minutosRestantes} minuto(s) antes de solicitar novamente.`
            };
          }
        }
        
        // Gera token de recuperação
        const token = gerarToken();
        const expira = new Date();
        expira.setHours(expira.getHours() + 24); // Token válido por 24 horas
        
        // Salva token na planilha
  sheet.getRange(rowIndex, 6).setValue(token); // F: Token Recuperação
        
  const expiracaoCell = sheet.getRange(rowIndex, 7); // G: Token Expira
        expiracaoCell.setValue(expira);
        expiracaoCell.setNumberFormat('dd/MM/yyyy HH:mm:ss');
        
  const ultimoEnvioCell = sheet.getRange(rowIndex, 8); // H: Último Token Enviado
        ultimoEnvioCell.setValue(new Date());
        ultimoEnvioCell.setNumberFormat('dd/MM/yyyy HH:mm:ss');
        
        // Gera link de redefinição
        const baseUrl = ScriptApp.getService().getUrl();
        const linkRedefinicao = baseUrl + '?page=redefinir-senha&token=' + token;
        
        // Monta e-mail
        const assunto = 'Recuperação de Senha - ' + NOME_SISTEMA;
        const corpo = `
Olá!

Você solicitou a recuperação de senha.

Para redefinir sua senha, clique no link abaixo:

${linkRedefinicao}

Este link é válido até ${Utilities.formatDate(expira, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')}.

Se você não solicitou esta recuperação, ignore este e-mail.

Atenciosamente,
Equipe ${NOME_SISTEMA}
        `.trim();
        
        try {
          MailApp.sendEmail(emailLower, assunto, corpo);
          
          return {
            success: true,
            message: 'Instruções de recuperação enviadas para seu e-mail.'
          };
        } catch (mailError) {
          Logger.log('Erro ao enviar e-mail: ' + mailError.message);
          
          // Fallback: retorna o link na mensagem
          return {
            success: true,
            message: 'Link de recuperação gerado. Acesse: ' + linkRedefinicao
          };
        }
      }
    }
    
    // Usuário não encontrado - Por segurança, não informa
    return {
      success: true,
      message: 'Se o e-mail estiver cadastrado, você receberá instruções de recuperação.'
    };
    
  } catch (error) {
    Logger.log('Erro em recuperarSenha: ' + error.message);
    return {
      success: false,
      message: 'Erro ao processar recuperação'
    };
  }
}

/**
 * Redefine senha usando token de recuperação
 */
function redefinirSenha(token, novaSenha) {
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    
    if (!token || !novaSenha) {
      return {
        success: false,
        message: 'Token e nova senha são obrigatórios'
      };
    }
    
    if (novaSenha.length < 6) {
      return {
        success: false,
        message: 'A senha deve ter no mínimo 6 caracteres'
      };
    }
    
    const tokenLimpo = String(token).trim();
    const agora = new Date();
    
    // Procura token válido
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
  const dbToken = String(row[5]).trim(); // F: Token Recuperação
  const dbExpira = row[6];              // G: Token Expira
      
      // Comparação case-insensitive
      if (dbToken.toLowerCase() === tokenLimpo.toLowerCase() && dbToken.length > 0) {
        const dataExpiracao = new Date(dbExpira);
        
        if (agora > dataExpiracao) {
          return {
            success: false,
            message: 'Este link de recuperação expirou. Solicite um novo link.'
          };
        }
        
        // Token válido - atualiza senha
        const rowIndex = i + 1;
        const novaSenhaHash = hashSenha(novaSenha);
        
  sheet.getRange(rowIndex, 2).setValue(novaSenhaHash);
        
        // Limpa token (uso único)
  sheet.getRange(rowIndex, 6).setValue(''); // Limpa Token Recuperação
  sheet.getRange(rowIndex, 7).setValue(''); // Limpa Token Expira
        
        Logger.log('Senha redefinida para usuário na linha: ' + rowIndex);
        
        return {
          success: true,
          message: 'Senha redefinida com sucesso'
        };
      }
    }
    
    // Token não encontrado ou já usado
    return {
      success: false,
      message: 'Link inválido ou já utilizado. Solicite um novo link.'
    };
    
  } catch (error) {
    Logger.log('Erro em redefinirSenha: ' + error.message);
    return {
      success: false,
      message: 'Erro ao redefinir senha'
    };
  }
}

// ==================== FUNÇÕES ADMINISTRATIVAS ====================

/**
 * Setup inicial - cria aba Logins
 * Execute esta função MANUALMENTE no Editor do Apps Script
 */
function setupSistemaAutenticacao() {
  try {
    getLoginsSheet(); // Cria aba se não existir
    Logger.log('✅ Sistema de autenticação configurado com sucesso!');
    Logger.log('Execute agora: criarPrimeiroUsuario()');
  } catch (error) {
    Logger.log('❌ Erro no setup: ' + error.message);
  }
}

/**
 * Migra planilha existente para adicionar a coluna C: Nivel_Acesso
 * Uso: execute manualmente se sua aba Logins já existia antes da atualização
 */
function migrarEstruturaNivelAcesso() {
  try {
    const sheet = getLoginsSheet();
    const lastCol = sheet.getLastColumn();
    const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    
    // Se já existir a coluna, não faz nada
    if (header[2] && String(header[2]).toLowerCase() === 'nivel_acesso') {
      Logger.log('⚠️ Nível de Acesso já presente na coluna C. Nenhuma alteração.');
      return;
    }
    
    // Insere coluna C para Nivel_Acesso
    sheet.insertColumnAfter(2); // Nova coluna C
    sheet.getRange(1, 3).setValue('Nivel_Acesso');
    
    // Preenche padrão 'User' nas linhas existentes
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 3, lastRow - 1, 1).setValue('User');
    }
    
    Logger.log('✅ Migração concluída: adicionada coluna C (Nivel_Acesso) com padrão "User".');
  } catch (error) {
    Logger.log('❌ Erro na migração: ' + error.message);
  }
}

/**
 * Cria primeiro usuário admin
 * PERSONALIZE email e senha antes de executar!
 */
function criarPrimeiroUsuario() {
  const EMAIL = 'andre.figueira@gmail.com';    // ⬅️ ALTERE AQUI
  const SENHA = 'senha123';                 // ⬅️ ALTERE AQUI
  
  const resultado = criarUsuario(EMAIL, SENHA, true, 'Admin');
  
  if (resultado.success) {
    Logger.log('✅ Primeiro usuário criado!');
    Logger.log('Email: ' + EMAIL);
    Logger.log('Senha: ' + SENHA);
    Logger.log('⚠️ ALTERE A SENHA APÓS PRIMEIRO LOGIN!');
  } else {
    Logger.log('❌ Erro: ' + resultado.message);
  }
}

/**
 * Cria novo usuário
 */
function criarUsuario(email, senha, ativo, nivelAcesso) {
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    
    if (!email || !senha) {
      return {
        success: false,
        message: 'E-mail e senha são obrigatórios'
      };
    }
    
    const emailLower = String(email).toLowerCase().trim();
    
    // Verifica duplicata
    for (let i = 1; i < data.length; i++) {
      const dbEmail = String(data[i][0]).toLowerCase().trim();
      if (dbEmail === emailLower) {
        return {
          success: false,
          message: 'Usuário já existe'
        };
      }
    }
    
  const senhaHash = hashSenha(senha);
    const statusAtivo = ativo !== false ? 'Sim' : 'Não';
    const perfil = (nivelAcesso && String(nivelAcesso).trim()) || 'User';
    
    const novaLinha = [
      emailLower,     // A: Email
      senhaHash,      // B: Senha Hash
      perfil,         // C: Nivel_Acesso (Admin/User)
      statusAtivo,    // D: Ativo
      new Date(),     // E: Último Acesso
      '',             // F: Token Recuperação
      '',             // G: Token Expira
      ''              // H: Último Token Enviado
    ];
    
    sheet.appendRow(novaLinha);
    
    Logger.log('✅ Usuário criado: ' + emailLower);
    
    return {
      success: true,
      message: 'Usuário criado com sucesso'
    };
    
  } catch (error) {
    Logger.log('Erro em criarUsuario: ' + error.message);
    return {
      success: false,
      message: 'Erro ao criar usuário'
    };
  }
}

/**
 * Lista todos os usuários
 */
function listarUsuarios() {
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    
    Logger.log('===== USUÁRIOS CADASTRADOS =====');
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      Logger.log(`${i}. ${row[0]} | Nivel: ${row[2]} | Ativo: ${row[3]} | Último acesso: ${row[4]}`);
    }
    Logger.log(`Total: ${data.length - 1} usuário(s)`);
    
  } catch (error) {
    Logger.log('Erro ao listar usuários: ' + error.message);
  }
}

// ==================== ADMIN API (CRUD) ====================

/**
 * Lista usuários (Admin)
 */
function adminListarUsuarios(token) {
  const check = verificarAdmin(token);
  if (!check.authorized) return { success: false, message: 'Acesso negado' };
  // Usa cache de curta duração para reduzir latência em leituras repetidas
  const cache = CacheService.getScriptCache();
  const cacheKey = 'admin_users_v1';
  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      const users = JSON.parse(cached);
      return { success: true, users };
    } catch (_) { /* ignora parse e segue lendo da planilha */ }
  }

  const sheet = getLoginsSheet();
  const lastRow = sheet.getLastRow();
  let values = [];
  if (lastRow > 1) {
    // Lê apenas as linhas usadas (sem cabeçalho)
    values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  }
  const users = values.map((row, idx) => ({
    email: String(row[0] || ''),
    nivelAcesso: String(row[2] || ''),
    ativo: String(row[3] || ''),
    ultimoAcesso: row[4] ? Utilities.formatDate(new Date(row[4]), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss') : '',
    rowIndex: idx + 2
  }));
  // TTL curto (30s) para equilibrar frescor x performance
  cache.put(cacheKey, JSON.stringify(users), 30);
  return { success: true, users };
}

/** Invalida cache da listagem de usuários */
function _invalidateUsersCache() {
  try { CacheService.getScriptCache().remove('admin_users_v1'); } catch (_) {}
}

/**
 * Cria usuário (Admin)
 */
function adminCriarUsuario(token, email, senha, ativo, nivelAcesso) {
  const check = verificarAdmin(token);
  if (!check.authorized) return { success: false, message: 'Acesso negado' };
  const res = criarUsuario(email, senha, ativo !== false, nivelAcesso);
  _invalidateUsersCache();
  return res;
}

/**
 * Ativa/Desativa usuário (Admin)
 */
function adminSetAtivo(token, email, ativo) {
  const check = verificarAdmin(token);
  if (!check.authorized) return { success: false, message: 'Acesso negado' };
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    const emailLower = String(email).toLowerCase().trim();
    const requester = String(check.email || '').toLowerCase().trim();
    if (!ativo && emailLower === requester) {
      return { success: false, message: 'Você não pode desativar sua própria conta.' };
    }

    // Localiza alvo e coleta estatísticas de admins ativos
    let alvoEhAdmin = false;
    let alvoAtivo = false;
    let activeAdmins = 0;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dbEmail = String(row[0] || '').toLowerCase().trim();
      const nivel = String(row[2] || '').toLowerCase().trim();
      const isAtivo = (row[3] === true) || (String(row[3]).toLowerCase() === 'sim') || (String(row[3]).toLowerCase() === 'true');
      if (nivel === 'admin' && isAtivo) activeAdmins++;
      if (dbEmail === emailLower) {
        alvoEhAdmin = (nivel === 'admin');
        alvoAtivo = isAtivo;
      }
    }

    // Se tentativa é desativar e alvo é Admin, não permitir se for o último Admin ativo
    if (!ativo && alvoEhAdmin) {
      // Se ele já está inativo, apenas retorna sucesso idempotente
      if (!alvoAtivo) {
        return { success: true, message: 'Usuário já está inativo' };
      }
      if (activeAdmins <= 1) {
        return { success: false, message: 'Não é possível desativar o último Admin ativo do sistema.' };
      }
    }

    const res = ativo ? reativarUsuario(email) : desativarUsuario(email);
    _invalidateUsersCache();
    return res;
  } catch (error) {
    Logger.log('Erro em adminSetAtivo: ' + error.message);
    return { success: false, message: 'Erro ao atualizar status' };
  }
}

/**
 * Define o nível de acesso (Admin/User) do usuário
 */
function adminSetNivelAcesso(token, email, novoNivel) {
  const check = verificarAdmin(token);
  if (!check.authorized) return { success: false, message: 'Acesso negado' };
  try {
    const nivelTarget = String(novoNivel || '').trim();
    if (!nivelTarget || !/^admin|user$/i.test(nivelTarget)) {
      return { success: false, message: 'Nível inválido. Use "Admin" ou "User".' };
    }
    const nivelNormalizado = nivelTarget[0].toUpperCase() + nivelTarget.slice(1).toLowerCase();

    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    const emailLower = String(email).toLowerCase().trim();
    const requester = String(check.email || '').toLowerCase().trim();
    if (emailLower === requester) {
      return { success: false, message: 'Você não pode alterar seu próprio nível.' };
    }
    
    let rowIndex = -1;
    let nivelAtual = '';
    let totalAdmins = 0;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dbEmail = String(row[0] || '').toLowerCase().trim();
      const nivel = String(row[2] || '').toLowerCase().trim();
      if (nivel === 'admin') totalAdmins++;
      if (dbEmail === emailLower) {
        rowIndex = i + 1;
        nivelAtual = String(row[2] || '');
      }
    }
    if (rowIndex === -1) return { success: false, message: 'Usuário não encontrado' };

    // Se for rebaixar de Admin para User, impedir quando for o último Admin
    if (/^admin$/i.test(nivelAtual) && /^user$/i.test(nivelNormalizado) && totalAdmins <= 1) {
      return { success: false, message: 'Não é possível rebaixar o último Admin do sistema.' };
    }

    sheet.getRange(rowIndex, 3).setValue(nivelNormalizado); // C: Nivel_Acesso
    _invalidateUsersCache();
    return { success: true, message: 'Nível atualizado com sucesso' };
  } catch (error) {
    Logger.log('Erro em adminSetNivelAcesso: ' + error.message);
    return { success: false, message: 'Erro ao atualizar nível de acesso' };
  }
}

/**
 * Altera senha (Admin)
 */
function adminAlterarSenha(token, email, novaSenha) {
  const check = verificarAdmin(token);
  if (!check.authorized) return { success: false, message: 'Acesso negado' };
  return alterarSenhaUsuario(email, novaSenha);
}

/**
 * Exclui usuário (Admin)
 */
function adminExcluirUsuario(token, email) {
  const check = verificarAdmin(token);
  if (!check.authorized) return { success: false, message: 'Acesso negado' };
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    const emailLower = String(email).toLowerCase().trim();
    const requester = String(check.email || '').toLowerCase().trim();
    if (emailLower === requester) {
      return { success: false, message: 'Você não pode excluir sua própria conta.' };
    }
    
    // Conta quantos Admin existem e se o alvo é Admin
    let totalAdmins = 0;
    let alvoEhAdmin = false;
    let alvoRowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dbEmail = String(row[0] || '').toLowerCase().trim();
      const nivel = String(row[2] || '').toLowerCase().trim();
      if (nivel === 'admin') totalAdmins++;
      if (dbEmail === emailLower) {
        alvoEhAdmin = (nivel === 'admin');
        alvoRowIndex = i + 1;
      }
    }
    
    if (alvoRowIndex === -1) {
      return { success: false, message: 'Usuário não encontrado' };
    }
    
    if (alvoEhAdmin && totalAdmins <= 1) {
      return { success: false, message: 'Não é possível excluir o último Admin do sistema.' };
    }
    sheet.deleteRow(alvoRowIndex);
    _invalidateUsersCache();
    return { success: true, message: 'Usuário excluído' };
  } catch (error) {
    Logger.log('Erro em adminExcluirUsuario: ' + error.message);
    return { success: false, message: 'Erro ao excluir usuário' };
  }
}

/**
 * Endpoint único: valida admin e retorna a lista de usuários (reduz 1 ida/volta)
 */
function adminBootstrap(token) {
  const check = verificarAdmin(token);
  if (!check.authorized) return { authorized: false, message: 'Acesso negado' };
  const list = adminListarUsuarios(token);
  return { authorized: true, users: list.success ? list.users : [], email: check.email, nivelAcesso: check.nivelAcesso };
}

/**
 * Desativa usuário
 */
function desativarUsuario(email) {
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    const emailLower = email.toLowerCase().trim();
    
    for (let i = 1; i < data.length; i++) {
      const dbEmail = String(data[i][0]).toLowerCase().trim();
      if (dbEmail === emailLower) {
        sheet.getRange(i + 1, 4).setValue('Não');
        Logger.log('✅ Usuário desativado: ' + emailLower);
        return { success: true, message: 'Usuário desativado' };
      }
    }
    
    return { success: false, message: 'Usuário não encontrado' };
    
  } catch (error) {
    Logger.log('Erro ao desativar usuário: ' + error.message);
    return { success: false, message: 'Erro ao desativar usuário' };
  }
}

/**
 * Reativa usuário
 */
function reativarUsuario(email) {
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    const emailLower = email.toLowerCase().trim();
    
    for (let i = 1; i < data.length; i++) {
      const dbEmail = String(data[i][0]).toLowerCase().trim();
      if (dbEmail === emailLower) {
        sheet.getRange(i + 1, 4).setValue('Sim');
        Logger.log('✅ Usuário reativado: ' + emailLower);
        return { success: true, message: 'Usuário reativado' };
      }
    }
    
    return { success: false, message: 'Usuário não encontrado' };
    
  } catch (error) {
    Logger.log('Erro ao reativar usuário: ' + error.message);
    return { success: false, message: 'Erro ao reativar usuário' };
  }
}

/**
 * Altera senha de usuário (admin)
 */
function alterarSenhaUsuario(email, novaSenha) {
  try {
    const sheet = getLoginsSheet();
    const data = sheet.getDataRange().getValues();
    const emailLower = email.toLowerCase().trim();
    
    if (novaSenha.length < 6) {
      return { success: false, message: 'Senha deve ter no mínimo 6 caracteres' };
    }
    
    for (let i = 1; i < data.length; i++) {
      const dbEmail = String(data[i][0]).toLowerCase().trim();
      if (dbEmail === emailLower) {
        const novaSenhaHash = hashSenha(novaSenha);
        sheet.getRange(i + 1, 2).setValue(novaSenhaHash);
        Logger.log('✅ Senha alterada para: ' + emailLower);
        return { success: true, message: 'Senha alterada com sucesso' };
      }
    }
    
    return { success: false, message: 'Usuário não encontrado' };
    
  } catch (error) {
    Logger.log('Erro ao alterar senha: ' + error.message);
    return { success: false, message: 'Erro ao alterar senha' };
  }
}

/**
 * Menu de ajuda com instruções
 */
function ajuda() {
  Logger.log(`
╔══════════════════════════════════════════════════════════════╗
║       TEMPLATE DE SISTEMA DE AUTENTICAÇÃO - GUIA RÁPIDO      ║
╚══════════════════════════════════════════════════════════════╝

📋 PASSO A PASSO:

1️⃣ CONFIGURAÇÃO INICIAL
  → Edite no topo do código: NOME_SISTEMA, SPREADSHEET_ID
  → (Opcional) Ajuste: SESSION_DURATION_HOURS, RECUPERACAO_COOLDOWN_MINUTOS
  → Execute: setupSistemaAutenticacao()
  → Execute: criarPrimeiroUsuario() (edite email/senha antes)

2️⃣ ARQUIVOS HTML E INCLUDES COMPARTILHADOS
  Páginas:
  → index.html (pública)
  → login.html (tela de login)
  → redefinir-senha.html (recuperação de senha)
  → dashboard.html (página protegida)
  → admin-usuarios.html (CRUD de usuários - admin)

  Includes compartilhados (na pasta includes/):
  → includes/styles.html (CSS global e variáveis de tema)
  → includes/vendor-head.html (CSS de terceiros: Bootstrap, Icons, SweetAlert2)
  → includes/vendor-body.html (JS de terceiros: Bootstrap bundle, SweetAlert2)
  → includes/scripts.html (helpers JS compartilhados, ex.: validação de e-mail)

  Ordem recomendada nos HTMLs:
  → <head>: <?!= include('includes/vendor-head'); ?>, <?!= include('includes/styles'); ?>
  → Final do <body>: <?!= include('includes/vendor-body'); ?>, depois <?!= include('includes/scripts'); ?>, e por fim o script inline da página

  Branding (logo):
  → Configure BRAND_LOGO_URL e BRAND_LOGO_ALT no topo do code.js
  → As páginas usam <?= LOGO_URL ?> e <?= LOGO_ALT ?> injetados via doGet()
  Observação: include() é processado no servidor (Apps Script), não gera requisições extras.

3️⃣ DEPLOY
   → Menu: Implantar > Nova implantação
   → Tipo: Aplicativo da Web
   → Executar como: Eu
   → Acesso: Qualquer pessoa
   → Copie a URL gerada

4️⃣ FUNÇÕES DISPONÍVEIS

   🔐 AUTENTICAÇÃO:
   • validarLogin(email, senha) → Login do usuário
   • recuperarSenha(email) → Envia email de recuperação
   • redefinirSenha(token, novaSenha) → Redefine senha
   • validarSessao(token) → Valida sessão ativa
   • invalidarSessao(token) → Logout

  👥 GERENCIAMENTO DE USUÁRIOS (Admin):
  • listarUsuarios() → Lista todos os usuários (log)
  • criarUsuario(email, senha, ativo[, nivelAcesso]) → Cria novo usuário (padrão: 'User')
  • desativarUsuario(email) / reativarUsuario(email)
  • alterarSenhaUsuario(email, novaSenha)

  • adminListarUsuarios(token) → Lista usuários para a UI admin
  • adminCriarUsuario(token, email, senha, ativo, nivelAcesso)
  • adminSetAtivo(token, email, ativo) → Bloqueia desativar o último Admin e a si mesmo
  • adminSetNivelAcesso(token, email, novoNivel) → Bloqueia rebaixar o último Admin e alterar o próprio nível
  • adminExcluirUsuario(token, email) → Bloqueia excluir o último Admin e a si mesmo

  🧹 MANUTENÇÃO:
  • limparSessoesExpiradas() → Remove sessões expiradas
  • migrarEstruturaNivelAcesso() → Adiciona coluna C (Nivel_Acesso) em planilhas antigas

5️⃣ ESTRUTURA DA ABA LOGINS
  A: Email
  B: Senha Hash (SHA-256)
  C: Nivel_Acesso (Admin/User)
  D: Ativo (Sim/Não)
  E: Último Acesso
  F: Token Recuperação
  G: Token Expira
  H: Último Token Enviado (rate limiting)

  • Primeiro usuário criado por criarPrimeiroUsuario() é Admin
  • Demais usuários criados com perfil padrão 'User' (pode informar 'Admin' na criação)
  • Regras de segurança: nunca permitir que o último Admin seja desativado, rebaixado ou excluído

6️⃣ PERSONALIZAÇÕES
  → Logo: configure BRAND_LOGO_URL e BRAND_LOGO_ALT no topo do code.js
  → Vendors: centralizados em vendor-head.html (CSS) e vendor-body.html (JS)
  → Helpers JS: centralizados em scripts.html (ex.: validarEmailInteligente / validarEmail)
  → CSS/tema: edite variáveis em styles.html (ex.: --primary-color)
  → Configure SESSION_DURATION_HOURS (padrão: 8h)
  → Configure RECUPERACAO_COOLDOWN_MINUTOS (padrão: 5min)

📧 VALIDAÇÃO DE E-MAIL
  → Backend: isEmailValido(email)
  → Frontend: validarEmailInteligente() / validarEmail() em scripts.html (com sugestão de domínio)

📚 DOCUMENTAÇÃO COMPLETA:
  https://github.com/seu-projeto/docs

⚠️ IMPORTANTE:
   • Nunca compartilhe hashes de senha
   • Use HTTPS em produção
   • Ative 2FA para contas admin
   • Faça backup regular da planilha

════════════════════════════════════════════════════════════════
  `);
}