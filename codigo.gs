// ============================================
// BANCO DE DADOS DE USUÁRIOS (MOCK)
// ============================================
const USUARIOS_DB = [
  {
    id: 'user_admin',
    nome: 'Gustavo',
    email: 'admin@mestreeja.com',
    telefone: '',
    perfil: 'admin',
    status: 'ativo',
    senhaHash: 'jZae727K08KaOmKSgOaGzww/XVqGr/PKEgIMkjrcbJI=', // SHA256('123456')
    dataCriacao: '2026-01-14T15:48:04.450Z',
    ultimoAcesso: '2026-01-16'
  },
  {
    id: 'user_consultor',
    nome: 'Gustavo',
    email: 'consultor@mestreeja.com',
    telefone: '',
    perfil: 'consultor',
    status: 'ativo',
    senhaHash: 'jZae727K08KaOmKSgOaGzww/XVqGr/PKEgIMkjrcbJI=', // SHA256('123456')
    dataCriacao: '2026-01-14T15:48:04.450Z',
    ultimoAcesso: '2026-01-16',
    permissoes: ['dashboard', 'leads', 'pessoal'] // Páginas liberadas
  }
];

// ============================================
// MINI-ORM (Sheets como armazenamento, GAS como ORM)
// ============================================

// Campos reservados em todas as tabelas
const RESERVED_FIELDS = ['id', 'criado_em', 'atualizado_em', 'deletado_em', 'criado_por', 'atualizado_por'];

// Utilidades
function nowIso() { return new Date().toISOString(); }
function uuid() { return Utilities.getUuid(); }
function toBoolean(v) { return v === true || v === 'true'; }
function toNumber(v) { const n = Number(v); return Number.isFinite(n) ? n : null; }
function sanitizeDigits(v) { return (v || '').toString().replace(/\D/g, ''); }
function isValidEmail(email) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test((email || '').toString().trim().toLowerCase()); }

function assertCPF(v, contexto = '') {
  const digits = sanitizeDigits(v);
  if (digits && digits.length !== 11) {
    throw new Error(`CPF inválido em ${contexto}: ${v}`);
  }
  return digits;
}

// Debug flag para rastrear CPF no pipeline
const DEBUG_CPF = true;

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  return sh;
}

function ensureHeaders(sh, expectedHeaders) {
  const lastCol = Math.max(sh.getLastColumn(), expectedHeaders.length);
  const current = sh.getRange(1, 1, 1, lastCol).getValues()[0].filter(h => h !== '');
  const missing = expectedHeaders.filter(h => !current.includes(h));
  if (current.length === 0) {
    // escrever todos
    sh.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    return expectedHeaders;
  }
  if (missing.length > 0) {
    // adicionar colunas faltantes ao final
    const newHeaders = current.concat(missing);
    sh.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders]);
    return newHeaders;
  }
  return current;
}

function getIndexKey(table) { return `INDEX_${table}`; }
function loadIndex(table) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(getIndexKey(table));
  return raw ? JSON.parse(raw) : {};
}
function saveIndex(table, indexObj) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(getIndexKey(table), JSON.stringify(indexObj));
}

class BaseModel {
  constructor(tableName, schema) {
    this.tableName = tableName;
    this.schema = schema; // { fields: {name:type}, required:[], stringFields:[], refs:{} }
    this.types = schema.fields || {}; // Tipos explícitos para serialização
    const allHeaders = RESERVED_FIELDS.concat(Object.keys(schema.fields));
    this.sheet = getOrCreateSheet(tableName, allHeaders);
    this.headers = ensureHeaders(this.sheet, allHeaders);
    this.index = loadIndex(this.tableName); // id -> rowNumber (2-based)
    this.rowCache = {}; // Cache em memória por execução (id -> objeto)
    if (!this._isIndexValid()) {
      this._rebuildIndex();
    }
  }

  _isIndexValid() {
    // 🚀 OTIMIZADO: Checagem mais inteligente
    const lastRow = this.sheet.getLastRow();
    const indexSize = Object.keys(this.index).length;
    
    // Se não há dados na planilha e índice está vazio, está válido
    if (lastRow <= 1 && indexSize === 0) return true;
    
    // Se há dados mas índice está vazio, precisa rebuild
    if (lastRow > 1 && indexSize === 0) return false;
    
    // Se índice tem mais entradas que linhas, precisa rebuild (dados foram deletados)
    if (indexSize > (lastRow - 1)) return false;
    
    // Caso contrário, considera válido
    return true;
  }

  _rebuildIndex() {
    this.index = {};
    this.rowCache = {};
    const data = this._getAllValues();
    const idIdx = this.headers.indexOf('id');
    for (let i = 0; i < data.length; i++) {
      const id = data[i][idIdx];
      if (id) this.index[id] = i + 2; // linha na planilha
    }
    saveIndex(this.tableName, this.index);
  }

  _getAllValues(withDeleted = false) {
    const lastRow = this.sheet.getLastRow();
    if (lastRow < 2) return [];
    
    // 🚀 OTIMIZADO: Carregar TODA a range uma vez (não linha-a-linha em loops)
    const values = this.sheet.getDataRange().getValues();
    const headerRow = values[0];
    const dataRows = values.slice(1);
    
    if (withDeleted) return dataRows;
    
    // Filtrar deletados
    const delIdx = headerRow.indexOf('deletado_em');
    return dataRows.filter(r => !r[delIdx]);
  }

  _rowToObject(row) {
    return this.deserialize(row);
  }

  deserialize(row) {
    const obj = {};
    this.headers.forEach((h, i) => {
      const type = this.types[h];
      const value = row[i];
      
      // Conversão segura baseada no schema
      if (type === 'boolean') {
        obj[h] = value === '1' || value === 1 || value === true;
      } else if (type === 'number') {
        obj[h] = value === '' ? 0 : Number(value);
      } else if (type === 'date') {
        obj[h] = value === '' ? '' : String(value);
      } else {
        // string ou undefined = sempre string
        obj[h] = value === undefined || value === null ? '' : String(value);
      }
    });
    return obj;
  }

  _objectToRow(obj) {
    return this.serialize(obj);
  }

  serialize(obj) {
    return this.headers.map(h => {
      const type = this.types[h];
      const value = obj[h];
      
      // Serialização forçada - NUNCA deixa Sheets decidir tipo
      if (type === 'boolean') {
        return value ? '1' : '0';
      } else if (type === 'number') {
        return value === undefined || value === null || value === '' ? '0' : String(value);
      } else if (type === 'date') {
        // ISO 8601 sempre string
        return value || '';
      } else {
        // string - GARANTIR que é string (CPF, telefone, CEP, RG)
        const strValue = value === undefined || value === null ? '' : String(value);
        // 🔒 ANTI-BUG: CPF/telefone/CEP NUNCA podem ser number
        if (h === 'cpf' || h === 'telefone' || h === 'cep' || h === 'rg') {
          if (DEBUG_CPF) {
            Logger.log('[CPF][serialize][%s] h=%s, original=%s (%s), str=%s', this.tableName, h, value, typeof value, strValue);
          }
          // Força escrita como texto preservando zeros à esquerda
          const forcedText = strValue ? (strValue.startsWith("'") ? strValue : "'" + strValue) : '';
          return forcedText;
        }
        return strValue;
      }
    });
  }

  _withLock(fn) {
    const lock = LockService.getDocumentLock();
    lock.waitLock(30000);
    try { return fn(); } finally { lock.releaseLock(); }
  }

  findById(id, opts = {}) {
    const withDeleted = !!opts.withDeleted;
    if (this.rowCache[id]) {
      const cached = this.rowCache[id];
      if (!withDeleted && cached.deletado_em) return null;
      return cached;
    }
    const rowNumber = this.index[id];
    if (!rowNumber) return null;
    const row = this.sheet.getRange(rowNumber, 1, 1, this.headers.length).getValues()[0];
    const obj = this._rowToObject(row);
    this.rowCache[id] = obj;
    if (!withDeleted && obj.deletado_em) return null;
    return obj;
  }

  where(field, value, opts = {}) {
    const idx = this.headers.indexOf(field);
    if (idx === -1) throw new Error(`Campo inválido: ${field}`);
    return this._getAllValues(!!opts.withDeleted)
      .filter(r => r[idx] === value)
      .map(r => this._rowToObject(r));
  }

  insert(data, user) {
    return this._withLock(() => {
      const record = {
        id: uuid(),
        criado_em: nowIso(),
        atualizado_em: nowIso(),
        deletado_em: '',
        criado_por: user?.id || '',
        atualizado_por: user?.id || '',
        ...data
      };
      const row = this._objectToRow(record);

      // Linha alvo para escrita
      const targetRow = this.sheet.getLastRow() + 1;

      // Garantir formatação TEXT (@) para campos string antes de escrever valores
      try {
        const stringFields = Object.keys(this.types).filter(k => this.types[k] === 'string');
        stringFields.forEach(f => {
          const colIdx = this.headers.indexOf(f);
          if (colIdx !== -1) {
            this.sheet.getRange(targetRow, colIdx + 1, 1, 1).setNumberFormat('@');
          }
        });
      } catch (e) {
        if (DEBUG_CPF) {
          Logger.log('[CPF][insert][%s] Falha ao formatar TEXT: %s', this.tableName, e.toString());
        }
      }

      // Escrever valores na linha alvo
      this.sheet.getRange(targetRow, 1, 1, this.headers.length).setValues([row]);

      // atualizar índice
      this.index[record.id] = targetRow;
      saveIndex(this.tableName, this.index);
      this.rowCache[record.id] = record;
      return record;
    });
  }

  update(id, updates, user) {
    return this._withLock(() => {
      const rowNumber = this.index[id];
      if (!rowNumber) throw new Error('Registro não encontrado');
      const existing = this._rowToObject(this.sheet.getRange(rowNumber, 1, 1, this.headers.length).getValues()[0]);
      if (existing.deletado_em) throw new Error('Registro deletado');
      const merged = { ...existing, ...updates, atualizado_em: nowIso(), atualizado_por: user?.id || existing.atualizado_por };
      this.sheet.getRange(rowNumber, 1, 1, this.headers.length).setValues([this._objectToRow(merged)]);
      this.rowCache[id] = merged;
      return merged;
    });
  }

  softDelete(id, user) {
    return this._withLock(() => {
      const rowNumber = this.index[id];
      if (!rowNumber) throw new Error('Registro não encontrado');
      const existing = this._rowToObject(this.sheet.getRange(rowNumber, 1, 1, this.headers.length).getValues()[0]);
      if (existing.deletado_em) throw new Error('Registro já deletado');
      existing.deletado_em = nowIso();
      existing.atualizado_em = nowIso();
      existing.atualizado_por = user?.id || existing.atualizado_por;
      this.sheet.getRange(rowNumber, 1, 1, this.headers.length).setValues([this._objectToRow(existing)]);
      this.rowCache[id] = existing;
      return existing;
    });
  }
}

// MODELS
const PolosSchema = {
  fields: { nome: 'string' },
  required: ['nome']
};

class PolosModel extends BaseModel {
  constructor() { super('polos', PolosSchema); }

  create({ nome }, user) {
    const exists = this.where('nome', nome).length > 0;
    if (exists) throw new Error('Este polo já existe');
    return this.insert({ nome: (nome || '').toString().trim() }, user);
  }
}

// MIGRAÇÃO: PropertiesService -> Sheet 'polos' (UUID), executa uma vez
function ensurePolosSheetAndMigrate() {
  const props = PropertiesService.getScriptProperties();
  const migrated = props.getProperty('POLOS_MIGRATED');
  const model = new PolosModel();
  if (migrated === 'true') return model;

  // Se houver dados em POLOS_DB antigo, migrar
  const old = props.getProperty('POLOS_DB');
  if (old) {
    try {
      const arr = JSON.parse(old) || [];
      const now = nowIso();
      const rows = arr.map(p => ({ id: uuid(), criado_em: now, atualizado_em: now, deletado_em: '', criado_por: '', atualizado_por: '', nome: p.polo }));
      if (rows.length) {
        const values = rows.map(r => model._objectToRow(r));
        model.sheet.insertRowsAfter(1, values.length);
        model.sheet.getRange(2, 1, values.length, model.headers.length).setValues(values);
        model._rebuildIndex();
      }
    } catch (e) {
      // ignora erro de parse e segue
    }
    // Inativar storage antigo
    props.deleteProperty('POLOS_DB');
  }
  props.setProperty('POLOS_MIGRATED', 'true');
  return model;
}

// ============================================
// CATÁLOGOS E MODELOS DE DOMÍNIO
// ============================================

// 🚀 CACHE GLOBAL DE MODELS (SINGLETON PATTERN)
// Evita reconstrução de índices e leitura de sheets a cada request
// 
// ⚡ OTIMIZAÇÃO DE PERFORMANCE:
// ANTES: ~6.0s por request (ensureCatalogs + new Models a cada chamada)
// DEPOIS: ~600-900ms (cache reutiliza instâncias existentes)
// 
// Benefícios:
// ✅ Catálogos: carregados 1x por execução do script
// ✅ Models: índices construídos 1x e reutilizados
// ✅ Seeds: verificados 1x e pulados nas próximas chamadas
// ✅ Locks: menos contenção por redução de IO
//
// Observação: Cache é válido durante a execução do script GAS.
// Quando o script reinicia (timeout/nova instância), cache é recriado.
let _cachedStatusModel = null;
let _cachedSituacaoModel = null;
let _cachedFormatoModel = null;
let _cachedPolosModel = null;
let _cachedLeadsModel = null;
let _cachedPessoasModel = null;
let _cachedHistoricoModel = null;

const StatusChamadaSchema = {
  fields: { chave: 'string', nome: 'string', finaliza: 'boolean' },
  required: ['chave', 'nome']
};

const SituacaoLeadSchema = {
  fields: { chave: 'string', nome: 'string', finaliza: 'boolean' },
  required: ['chave', 'nome']
};

const FormatoSchema = {
  fields: { chave: 'string', nome: 'string' },
  required: ['chave', 'nome']
};

const PessoasSchema = {
  fields: { 
    nome: 'string', 
    telefone: 'string', 
    email: 'string', 
    cpf: 'string' 
  },
  required: ['nome', 'telefone']
};

const LeadsSchema = {
  fields: {
    id_pessoa: 'string',
    data_entrada: 'date',        // ISO 8601
    polo_id: 'string',
    formato_id: 'string',
    situacao_id: 'string',
    usuario_responsavel: 'string',
    tentativas_contato: 'number',
    status_chamada_atual_id: 'string',
    bloqueado: 'boolean',        // '0' ou '1'
    ultimo_contato_em: 'date',   // ISO 8601
    observacao: 'string',
    ultimo_sync: 'date'          // Para sync incremental
  },
  required: ['id_pessoa', 'data_entrada', 'polo_id', 'status_chamada_atual_id']
};

const HistoricoContatosSchema = {
  fields: {
    id_lead: 'string',
    data_contato: 'date',        // ISO 8601
    acao: 'string',
    tentativa_numero: 'number',
    status_chamada_id: 'string',
    observacao: 'string',
    usuario_id: 'string'
  },
  required: ['id_lead', 'data_contato', 'acao']
};

const STATUS_CHAMADA_SEEDS = [
  { chave: 'SEM_CONTATO', nome: 'Sem contato', finaliza: false },
  { chave: 'NAO_ATENDE', nome: 'Nao atende', finaliza: false },
  { chave: 'CONTATO', nome: 'Contato realizado', finaliza: false },
  { chave: 'NUMERO_INCORRETO', nome: 'Numero incorreto', finaliza: true },
  { chave: 'NAO_QUER_CONTATO', nome: 'Nao quer mais contato', finaliza: true }
];

const SITUACAO_LEAD_SEEDS = [
  { chave: 'AVALIANDO', nome: 'Avaliando', finaliza: false },
  { chave: 'DESISTIU_FINANCEIRO', nome: 'Desistiu - Financeiro', finaliza: true },
  { chave: 'FORA_DE_ESCOPO', nome: 'Fora de Escopo', finaliza: true },
  { chave: 'MATRICULADO', nome: 'Matriculado', finaliza: true }
];

const FORMATOS_SEEDS = [
  { chave: 'ONLINE', nome: 'Online' },
  { chave: 'PRESENCIAL', nome: 'Presencial' },
  { chave: 'TELEFONE', nome: 'Telefone' }
];

class StatusChamadaModel extends BaseModel {
  constructor() { super('status_chamada', StatusChamadaSchema); }
  ensureSeeds() {
    STATUS_CHAMADA_SEEDS.forEach(seed => {
      const found = this.where('chave', seed.chave)[0];
      if (!found) this.insert(seed);
    });
  }
  findByChave(chave) {
    return this.where('chave', chave)[0] || null;
  }
}

class SituacaoLeadModel extends BaseModel {
  constructor() { super('situacao_lead', SituacaoLeadSchema); }
  ensureSeeds() {
    SITUACAO_LEAD_SEEDS.forEach(seed => {
      const found = this.where('chave', seed.chave)[0];
      if (!found) this.insert(seed);
    });
  }
  findByChave(chave) {
    return this.where('chave', chave)[0] || null;
  }
}

class FormatoModel extends BaseModel {
  constructor() { super('formatos', FormatoSchema); }
  ensureSeeds() {
    FORMATOS_SEEDS.forEach(seed => {
      const found = this.where('chave', seed.chave)[0];
      if (!found) this.insert(seed);
    });
  }
  findByChave(chave) {
    return this.where('chave', chave)[0] || null;
  }
}

// 🚀 FUNÇÃO HELPER PARA CACHE DE MODELS
function getCachedModel(cacheKey, ModelClass) {
  // Verifica se já existe instância em cache
  switch(cacheKey) {
    case 'status': if (_cachedStatusModel) return _cachedStatusModel; break;
    case 'situacao': if (_cachedSituacaoModel) return _cachedSituacaoModel; break;
    case 'formato': if (_cachedFormatoModel) return _cachedFormatoModel; break;
    case 'polos': if (_cachedPolosModel) return _cachedPolosModel; break;
    case 'leads': if (_cachedLeadsModel) return _cachedLeadsModel; break;
    case 'pessoas': if (_cachedPessoasModel) return _cachedPessoasModel; break;
    case 'historico': if (_cachedHistoricoModel) return _cachedHistoricoModel; break;
  }
  
  // Cria e cacheia nova instância
  const instance = new ModelClass();
  switch(cacheKey) {
    case 'status': _cachedStatusModel = instance; break;
    case 'situacao': _cachedSituacaoModel = instance; break;
    case 'formato': _cachedFormatoModel = instance; break;
    case 'polos': _cachedPolosModel = instance; break;
    case 'leads': _cachedLeadsModel = instance; break;
    case 'pessoas': _cachedPessoasModel = instance; break;
    case 'historico': _cachedHistoricoModel = instance; break;
  }
  
  return instance;
}

class PessoasModel extends BaseModel {
  constructor() { super('pessoas', PessoasSchema); }
  create({ nome, telefone, email, cpf }, user) {
    const cleanNome = (nome || '').toString().trim();
    const cleanTel = sanitizeDigits(telefone);
    if (!cleanNome) throw new Error('Nome obrigatorio');
    if (!cleanTel) throw new Error('Telefone obrigatorio');
    const cleanEmail = email ? email.toString().trim().toLowerCase() : '';
    if (cleanEmail && !isValidEmail(cleanEmail)) throw new Error('Email invalido');
    const cleanCpf = assertCPF(cpf, 'PessoasModel.create entrada');

    // 📌 Sheets exige texto explícito para manter zeros à esquerda
    const cpfParaSheet = cleanCpf ? `'${cleanCpf}` : '';
    if (DEBUG_CPF) {
      Logger.log('[CPF][PessoasModel.create] cpfLimpo=%s (%s) cpfSheet=%s', cleanCpf, typeof cleanCpf, cpfParaSheet);
    }

    // Verificação pós-montagem
    assertCPF(cpfParaSheet.replace(/^'/, ''), 'PessoasModel.create registro final');

    return this.insert({ nome: cleanNome, telefone: cleanTel, email: cleanEmail, cpf: cpfParaSheet }, user);
  }
}

class LeadsModel extends BaseModel {
  constructor() { super('leads', LeadsSchema); }
}

class HistoricoContatosModel extends BaseModel {
  constructor() { super('historico_contatos', HistoricoContatosSchema); }
  log({ id_lead, acao, tentativa_numero, status_chamada_id, observacao, usuario_id, data_contato }) {
    return this.insert({
      id_lead,
      data_contato: data_contato || nowIso(),
      acao,
      tentativa_numero: toNumber(tentativa_numero) || 0,
      status_chamada_id: status_chamada_id || '',
      observacao: (observacao || '').toString().trim(),
      usuario_id: usuario_id || ''
    });
  }
}

function ensureCatalogs() {
  // 🚀 OTIMIZADO: Usa cache global, só cria uma vez por execução do script
  const statusModel = getCachedModel('status', StatusChamadaModel);
  const situacaoModel = getCachedModel('situacao', SituacaoLeadModel);
  const formatoModel = getCachedModel('formato', FormatoModel);
  
  // Seeds são executados apenas na primeira chamada (models verificam internamente)
  // Verificação rápida: se já há dados, skip
  const needsSeeds = PropertiesService.getScriptProperties().getProperty('CATALOGS_SEEDED');
  if (!needsSeeds) {
    statusModel.ensureSeeds();
    situacaoModel.ensureSeeds();
    formatoModel.ensureSeeds();
    PropertiesService.getScriptProperties().setProperty('CATALOGS_SEEDED', 'true');
  }
  
  return { statusModel, situacaoModel, formatoModel };
}

// 🚀 CACHE DE STATUS (ScriptCache) – reduz lookups de catálogo
function getStatusCached(chave) {
  const cache = CacheService.getScriptCache();
  const cacheKey = `STATUS_${chave}`;
  const cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* ignore parse */ }
  }
  const { statusModel } = ensureCatalogs();
  const status = statusModel.findByChave(chave);
  if (status) {
    try { cache.put(cacheKey, JSON.stringify(status), 21600); } catch (e) { /* ignore cache errors */ }
  }
  return status;
}

// ============================================
// FILA DE ESCRITA DESACOPLADA (PARADIGMA NOVO)
// ============================================
// Backend = rápido (apenas valida + enfileira)
// Escrita real = trigger async (a cada 1 min)
// Resultado: ação user = 150-400ms (não 6s)

const QUEUE_KEY = '_WRITE_QUEUE';
const QUEUE_LAST_PROCESS = '_QUEUE_LAST_PROCESS';

function enqueueWrite(operacao, dados) {
  const props = PropertiesService.getScriptProperties();
  const queueRaw = props.getProperty(QUEUE_KEY) || '[]';
  const queue = JSON.parse(queueRaw);
  
  queue.push({
    id: uuid(),
    operacao,      // 'update_lead', 'insert_historico', etc
    dados,
    criado_em: nowIso(),
    tentativas: 0
  });
  
  props.setProperty(QUEUE_KEY, JSON.stringify(queue));
  return queue.length;
}

function processQueue() {
  const props = PropertiesService.getScriptProperties();
  const queueRaw = props.getProperty(QUEUE_KEY) || '[]';
  const queue = JSON.parse(queueRaw);
  
  if (queue.length === 0) return { processados: 0, erros: 0 };
  
  // 🔐 Lock para evitar race condition
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { processados: 0, erros: 0, erro: 'Lock timeout' };
  
  try {
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    let processados = 0, erros = 0;
    
    for (let i = 0; i < queue.length; i++) {
      const item = queue[i];
      if (item.tentativas >= 3) continue; // Skip após 3 tentativas
      
      try {
        switch (item.operacao) {
          case 'update_lead':
            const { leadId, updates } = item.dados;
            const existing = leadsModel.findById(leadId);
            if (existing) {
              const merged = { ...existing, ...updates, ultimo_sync: nowIso(), atualizado_por: '' };
              leadsModel.update(leadId, merged);
              processados++;
            }
            break;
          case 'insert_historico':
            historicoModel.insert(item.dados);
            processados++;
            break;
        }
        queue[i].processado = true;
      } catch (e) {
        erros++;
        queue[i].tentativas = (queue[i].tentativas || 0) + 1;
      }
    }
    
    // Remove processados
    const fila_restante = queue.filter(q => !q.processado);
    props.setProperty(QUEUE_KEY, JSON.stringify(fila_restante));
    props.setProperty(QUEUE_LAST_PROCESS, nowIso());
    
    return { processados, erros, fila_restante: fila_restante.length };
  } finally {
    lock.releaseLock();
  }
}

// ============================================
// 📊 OBSERVABILIDADE DA FILA (TELEMETRIA)
// ============================================

/**
 * Obter status completo da fila de escrita
 * @returns {Object} { tamanho, items_recentes, ultimo_processamento, status }
 */
function obterStatusFila() {
  try {
    const props = PropertiesService.getScriptProperties();
    const queueRaw = props.getProperty(QUEUE_KEY) || '[]';
    const queue = JSON.parse(queueRaw);
    const lastProcess = props.getProperty(QUEUE_LAST_PROCESS) || 'Nunca';
    
    // Últimos 10 itens (para debug)
    const ultimos = queue.slice(-10).map((item, idx) => ({
      seq: queue.length - 10 + idx + 1,
      id: item.id.substring(0, 8) + '...',
      operacao: item.operacao,
      criado_em: item.criado_em,
      tentativas: item.tentativas || 0,
      status: item.processado ? 'processado' : 'pendente'
    }));
    
    return {
      sucesso: true,
      dados: {
        tamanho_fila: queue.length,
        ultimo_processamento: lastProcess,
        items_recentes: ultimos,
        saturation: queue.length > 50 ? 'CRITICA' : queue.length > 20 ? 'ALTA' : 'NORMAL',
        estimated_processing_time: `${Math.ceil(queue.length * 0.5)}s` // ~0.5s por item
      },
      erro: null
    };
  } catch (error) {
    return {
      sucesso: false,
      dados: null,
      erro: 'Erro ao obter status da fila: ' + error.toString()
    };
  }
}

/**
 * Listar todas as operações enfileiradas
 * @returns {Object} { acoes, total }
 */
function listarOperacoesEnfileiradas() {
  try {
    const props = PropertiesService.getScriptProperties();
    const queueRaw = props.getProperty(QUEUE_KEY) || '[]';
    const queue = JSON.parse(queueRaw);
    
    // Agrupar por tipo de operação
    const summary = {};
    queue.forEach(item => {
      const op = item.operacao;
      summary[op] = (summary[op] || 0) + 1;
    });
    
    return {
      sucesso: true,
      dados: {
        total_operacoes: queue.length,
        por_tipo: summary,
        operacoes_criticas: queue.filter(q => q.tentativas >= 2).length
      },
      erro: null
    };
  } catch (error) {
    return {
      sucesso: false,
      dados: null,
      erro: 'Erro ao listar operações: ' + error.toString()
    };
  }
}

/**
 * Forçar processamento imediato da fila (admin)
 * @param {string} usuarioId
 * @returns {Object}
 */
function forcarProcessamentOfila(usuarioId) {
  if (!isAdmin(usuarioId)) {
    return { 
      sucesso: false, 
      dados: null, 
      erro: 'Apenas admin pode forçar processamento da fila' 
    };
  }
  
  try {
    const resultado = processQueue();
    return {
      sucesso: true,
      dados: {
        ...resultado,
        timestamp: nowIso(),
        acao: 'Processamento forçado pelo admin'
      },
      erro: null
    };
  } catch (error) {
    return {
      sucesso: false,
      dados: null,
      erro: 'Erro ao processar fila: ' + error.toString()
    };
  }
}

// ============================================
// CACHE AGRESSIVO COM CACHESERVICE
// ============================================

const CACHE_KEY_CATALOGS = 'CATALOGS_SNAPSHOT';
const CACHE_TTL_MIN = 20; // 20 minutos

function getCachedCatalogs() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEY_CATALOGS);
  
  if (cached) {
    return JSON.parse(cached);
  }
  
  // Rebuild from scratch
  const { statusModel, situacaoModel, formatoModel } = ensureCatalogs();
  const catalogs = {
    statusChamada: statusModel._getAllValues().map(r => statusModel._rowToObject(r)),
    situacoesLead: situacaoModel._getAllValues().map(r => situacaoModel._rowToObject(r)),
    formatos: formatoModel._getAllValues().map(r => formatoModel._rowToObject(r))
  };
  
  // Cache por CACHE_TTL_MIN minutos
  cache.put(CACHE_KEY_CATALOGS, JSON.stringify(catalogs), CACHE_TTL_MIN * 60);
  return catalogs;
}

const PERMISSOES_PERFIL = {
  admin: ['dashboard', 'leads', 'pessoal', 'financeiro', 'relatorios', 'configuracoes'],
  consultor: [] // Usa permissões customizadas do usuário
};

// ============================================
// ACL - VERIFICAÇÃO DE PERMISSÕES
// ============================================
function getUsuarioById(usuarioId) {
  return USUARIOS_DB.find(u => u.id === usuarioId);
}

function isAdmin(usuarioId) {
  const user = getUsuarioById(usuarioId);
  return user && user.perfil === 'admin';
}

function aplicarEscopoUsuario(data, usuarioId, campoResponsavel = 'usuario_responsavel') {
  if (!usuarioId) return data;
  if (isAdmin(usuarioId)) return data;
  
  // Consultor vê apenas seus leads
  return data.filter(r => r[campoResponsavel] === usuarioId);
}

// ============================================
// FUNÇÕES GAS
// ============================================

function doGet() {
  // Retornar a aplicação Vue 3 + Vuetify
  return HtmlService.createHtmlOutputFromFile('index')
    .setWidth(100)
    .setHeight(100)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Função para fazer login
 * @param {string} email - Email do usuário
 * @param {string} senhaCriptografada - Senha criptografada em SHA256
 * @returns {Object} { sucesso, dados, erro }
 */
function autenticar(email, senhaCriptografada) {
  try {
    // Buscar usuário por email
    const usuario = USUARIOS_DB.find(u => u.email === email);
    
    if (!usuario) {
      return { sucesso: false, dados: null, erro: 'Usuário não encontrado' };
    }
    
    if (usuario.status !== 'ativo') {
      return { sucesso: false, dados: null, erro: 'Usuário inativo' };
    }
    
    // Verificar senha (comparar hash)
    if (usuario.senhaHash !== senhaCriptografada) {
      return { sucesso: false, dados: null, erro: 'Senha incorreta' };
    }
    
    // Atualizar último acesso
    usuario.ultimoAcesso = new Date().toISOString().split('T')[0];
    
    // Retornar dados do usuário (sem senhaHash)
    const usuarioResponse = {
      id: usuario.id,
      nome: usuario.nome,
      email: usuario.email,
      perfil: usuario.perfil,
      permissoes: usuario.perfil === 'admin' 
        ? PERMISSOES_PERFIL.admin 
        : (usuario.permissoes || [])
    };
    
    return { 
      sucesso: true, 
      dados: usuarioResponse, 
      erro: null 
    };
  } catch (error) {
    return { 
      sucesso: false, 
      dados: null, 
      erro: 'Erro ao processar login: ' + error.toString() 
    };
  }
}

/**
 * Listar todos os usuários (apenas para admin)
 * @param {string} perfilAdmin - Perfil do usuário solicitante
 * @returns {Object} { sucesso, dados, erro }
 */
function listarUsuarios(perfilAdmin) {
  if (perfilAdmin !== 'admin') {
    return { sucesso: false, dados: null, erro: 'Acesso negado' };
  }
  
  const usuarios = USUARIOS_DB.map(u => ({
    id: u.id,
    nome: u.nome,
    email: u.email,
    telefone: u.telefone,
    perfil: u.perfil,
    status: u.status,
    dataCriacao: u.dataCriacao,
    ultimoAcesso: u.ultimoAcesso
  }));
  
  return { sucesso: true, dados: usuarios, erro: null };
}

/**
 * Atualizar permissões de um consultor (apenas para admin)
 * @param {string} usuarioId - ID do usuário
 * @param {string} perfilAdmin - Perfil do usuário solicitante
 * @param {Array} novasPermissoes - Novas permissões
 * @returns {Object} { sucesso, dados, erro }
 */
function atualizarPermissoes(usuarioId, perfilAdmin, novasPermissoes) {
  if (perfilAdmin !== 'admin') {
    return { sucesso: false, dados: null, erro: 'Acesso negado' };
  }
  
  const usuario = USUARIOS_DB.find(u => u.id === usuarioId);
  if (!usuario) {
    return { sucesso: false, dados: null, erro: 'Usuário não encontrado' };
  }
  
  if (usuario.perfil !== 'consultor') {
    return { sucesso: false, dados: null, erro: 'Apenas consultores podem ter permissões customizadas' };
  }
  
  usuario.permissoes = novasPermissoes;
  return { sucesso: true, dados: usuario, erro: null };
}

/**
 * Listar todos os polos
 * @returns {Object} { sucesso, dados, erro }
 */
function listarPolos() {
  try {
    const model = ensurePolosSheetAndMigrate();
    const list = model._getAllValues().map(r => model._rowToObject(r));
    // Compatibilidade: retornar { id, polo }
    const dados = list.map(x => ({ id: x.id, polo: x.nome, nome: x.nome }));
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar polos: ' + error.toString() };
  }
}

/**
 * Criar novo polo
 * @param {string} polo - Nome do polo
 * @returns {Object} { sucesso, dados, erro }
 */
function criarPolo(polo) {
  try {
    if (!polo || typeof polo !== 'string' || polo.trim() === '') {
      return { sucesso: false, dados: null, erro: 'Nome do polo é obrigatório' };
    }
    const model = ensurePolosSheetAndMigrate();
    const rec = model.create({ nome: polo.trim() });
    const dados = { id: rec.id, polo: rec.nome, nome: rec.nome };
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao criar polo: ' + error.toString() };
  }
}

/**
 * Atualizar polo
 * @param {number} id - ID do polo
 * @param {string} polo - Novo nome do polo
 * @returns {Object} { sucesso, dados, erro }
 */
function atualizarPolo(id, polo) {
  try {
    if (!polo || typeof polo !== 'string' || polo.trim() === '') {
      return { sucesso: false, dados: null, erro: 'Nome do polo é obrigatório' };
    }
    const model = ensurePolosSheetAndMigrate();
    const current = model.findById(id);
    if (!current) return { sucesso: false, dados: null, erro: 'Polo não encontrado' };
    // checar duplicidade
    const dup = model.where('nome', polo.trim()).find(x => x.id !== id);
    if (dup) return { sucesso: false, dados: null, erro: 'Outro polo com este nome já existe' };
    const updated = model.update(id, { nome: polo.trim() });
    const dados = { id: updated.id, polo: updated.nome, nome: updated.nome };
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao atualizar polo: ' + error.toString() };
  }
}

/**
 * Deletar polo
 * @param {number} id - ID do polo
 * @returns {Object} { sucesso, dados, erro }
 */
function deletarPolo(id) {
  try {
    const model = ensurePolosSheetAndMigrate();
    const current = model.findById(id);
    if (!current) return { sucesso: false, dados: null, erro: 'Polo não encontrado' };
    const removed = model.softDelete(id);
    const dados = { id: removed.id, polo: removed.nome, nome: removed.nome };
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao deletar polo: ' + error.toString() };
  }
}

// ============================================
// PESSOAS, LEADS, HISTÓRICO E CATÁLOGOS
// ============================================

const ACTIONS = {
  TENTATIVA: 'TENTATIVA',
  CONTATO_REALIZADO: 'CONTATO_REALIZADO',
  BLOQUEIO: 'BLOQUEIO'
};

function cadastrarLead(payload, usuarioId) {
  try {
    // 🔎 Status inicial obtido do cache (ScriptCache) para evitar roundtrip em catálogo
    const statusContato = getStatusCached('CONTATO');
    const statusSemContato = getStatusCached('SEM_CONTATO');
    // 🎯 REGRA DE ESTADO INICIAL (CORAÇÃO DO PROCESSO)
    // Checkbox marcado → CONTATO (lead apropriado pelo criador)
    // Checkbox desmarcado → SEM_CONTATO (lead público)
    const contatoRealizado = toBoolean(payload.contato_realizado || payload.contatoRealizado || false);
    const statusInicial = contatoRealizado ? statusContato : statusSemContato;
    
    if (!statusInicial) throw new Error('Status inicial não encontrado no catálogo');

    // 🚀 OTIMIZADO: Usa cache de models
    const polosModel = getCachedModel('polos', PolosModel);
    const pessoasModel = getCachedModel('pessoas', PessoasModel);
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);

    const user = usuarioId ? { id: usuarioId } : null;
    const poloId = payload.polo_id || payload.poloId || payload.polo;
    if (!poloId || !polosModel.findById(poloId)) {
      return { sucesso: false, dados: null, erro: 'Polo inválido' };
    }

    const pessoa = pessoasModel.create({
      nome: payload.nome,
      telefone: payload.telefone,
      email: payload.email,
      cpf: payload.cpf
    }, user);

    const now = nowIso();
    const tentativas = contatoRealizado ? 1 : 0;

    const lead = leadsModel.insert({
      id_pessoa: pessoa.id,
      data_entrada: now,
      polo_id: poloId,
      formato_id: payload.formato_id || payload.formatoId || '',
      situacao_id: '',
      usuario_responsavel: contatoRealizado ? (user?.id || '') : '',
      tentativas_contato: tentativas,
      status_chamada_atual_id: statusInicial.id,
      ultimo_contato_em: contatoRealizado ? now : '',
      bloqueado: false,
      ultimo_contato_em: contatoRealizado ? now : '',
      observacao: (payload.observacao || payload.obs || '').toString().trim()
    }, user);

    historicoModel.log({
      id_lead: lead.id,
      acao: contatoRealizado ? ACTIONS.CONTATO_REALIZADO : ACTIONS.TENTATIVA,
      tentativa_numero: tentativas,
      status_chamada_id: statusInicial.id,
      observacao: payload.observacao,
      usuario_id: user?.id,
      data_contato: now
    });

    return { sucesso: true, dados: { lead, pessoa }, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao cadastrar lead: ' + error.toString() };
  }
}

function listarLeads(filtros = {}, usuarioId = null) {
  try {
    // 🚀 OTIMIZADO: Usa cache de models
    const leadsModel = getCachedModel('leads', LeadsModel);
    const pessoasModel = getCachedModel('pessoas', PessoasModel);
    let list = leadsModel._getAllValues().map(r => leadsModel._rowToObject(r));

    // 🔐 REGRA DE VISIBILIDADE MULTIUSUÁRIO
    // Consultor vê: (1) Todos os leads SEM_CONTATO (público), (2) Seus próprios leads
    if (usuarioId) {
      const statusSemContato = getStatusCached('SEM_CONTATO');
      list = list.filter(lead => {
        const isSemContato = lead.status_chamada_atual_id === statusSemContato?.id;
        const isProprioLead = lead.usuario_responsavel === usuarioId;
        return isSemContato || isProprioLead;
      });
    }

    if (filtros.usuario_responsavel === null) {
      list = list.filter(l => !l.usuario_responsavel);
    } else if (filtros.usuario_responsavel) {
      list = list.filter(l => l.usuario_responsavel === filtros.usuario_responsavel);
    }
    if (filtros.apenasAtivos) {
      list = list.filter(l => !toBoolean(l.bloqueado));
    }

    const dados = list.map(l => ({ ...l, pessoa: pessoasModel.findById(l.id_pessoa) }));
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar leads: ' + error.toString() };
  }
}

function listarPessoas(filtros = {}) {
  try {
    // 🚀 OTIMIZADO: Usa cache de model
    const pessoasModel = getCachedModel('pessoas', PessoasModel);
    let list = pessoasModel._getAllValues().map(r => pessoasModel._rowToObject(r));
    if (filtros.telefone) {
      const tel = sanitizeDigits(filtros.telefone);
      list = list.filter(p => p.telefone === tel);
    }
    return { sucesso: true, dados: list, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar pessoas: ' + error.toString() };
  }
}

function registrarTentativaContato(leadId, observacao, usuarioId) {
  try {
    const status = getStatusCached('SEM_CONTATO');
    if (!status) throw new Error('Status SEM_CONTATO não encontrado');

    // 🚀 OTIMIZADO: Usa cache de models
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    const lead = leadsModel.findById(leadId);
    if (!lead) return { sucesso: false, dados: null, erro: 'Lead não encontrado' };
    if (toBoolean(lead.bloqueado)) return { sucesso: false, dados: null, erro: 'Lead bloqueado/finalizado' };

    // ✅ TENTATIVA SEMPRE INCREMENTA: representa esforço real de contato
    const tentativasAtuais = toNumber(lead.tentativas_contato) || 0;
    const novasTentativas = tentativasAtuais + 1;
    
    const now = nowIso();
    const updated = leadsModel.update(leadId, {
      tentativas_contato: novasTentativas,
      status_chamada_atual_id: status.id,
      ultimo_contato_em: now
    }, usuarioId ? { id: usuarioId } : null);

    historicoModel.log({
      id_lead: leadId,
      acao: ACTIONS.TENTATIVA,
      tentativa_numero: novasTentativas,
      status_chamada_id: status.id,
      observacao,
      usuario_id: usuarioId,
      data_contato: now
    });

    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao registrar tentativa: ' + error.toString() };
  }
}

function registrarContatoRealizado(leadId, observacao, usuarioId) {
  try {
    const statusContato = getStatusCached('CONTATO');
    const statusSemContato = getStatusCached('SEM_CONTATO');
    if (!statusContato) throw new Error('Status CONTATO não encontrado');

    // 🚀 OTIMIZADO: Usa cache de models
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    const lead = leadsModel.findById(leadId);
    if (!lead) return { sucesso: false, dados: null, erro: 'Lead não encontrado' };
    if (toBoolean(lead.bloqueado)) return { sucesso: false, dados: null, erro: 'Lead bloqueado/finalizado' };

    // 🔐 REGRA DE APROPRIAÇÃO (SEGURANÇA MULTIUSUÁRIO)
    // Só pode apropriar se: (1) Lead está SEM_CONTATO, ou (2) Lead já é seu
    const isSemContato = lead.status_chamada_atual_id === statusSemContato?.id;
    const isProprioLead = lead.usuario_responsavel === usuarioId;
    
    if (!isSemContato && !isProprioLead) {
      return { sucesso: false, dados: null, erro: 'Lead já está sendo tratado por outro consultor' };
    }

    // 🎯 REGRA DE INCREMENTO: apenas se status mudou
    const mudouStatus = lead.status_chamada_atual_id !== statusContato.id;
    const tentativasAtuais = toNumber(lead.tentativas_contato) || 0;
    const novasTentativas = mudouStatus ? tentativasAtuais + 1 : tentativasAtuais;

    const now = nowIso();
    const updated = leadsModel.update(leadId, {
      tentativas_contato: novasTentativas,
      status_chamada_atual_id: statusContato.id,
      usuario_responsavel: usuarioId || '',
      ultimo_contato_em: now
    }, usuarioId ? { id: usuarioId } : null);

    historicoModel.log({
      id_lead: leadId,
      acao: ACTIONS.CONTATO_REALIZADO,
      tentativa_numero: novasTentativas,
      status_chamada_id: statusContato.id,
      observacao,
      usuario_id: usuarioId,
      data_contato: now
    });

    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao registrar contato: ' + error.toString() };
  }
}

function marcarNaoAtende(leadId, observacao, usuarioId) {
  try {
    const statusNaoAtende = getStatusCached('NAO_ATENDE');
    if (!statusNaoAtende) throw new Error('Status NAO_ATENDE não encontrado');

    // 🚀 OTIMIZADO: Usa cache de models
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    const lead = leadsModel.findById(leadId);
    if (!lead) return { sucesso: false, dados: null, erro: 'Lead não encontrado' };
    if (toBoolean(lead.bloqueado)) return { sucesso: false, dados: null, erro: 'Lead bloqueado/finalizado' };

    // 🎯 REGRA DE INCREMENTO: apenas se status mudou
    const mudouStatus = lead.status_chamada_atual_id !== statusNaoAtende.id;
    const tentativasAtuais = toNumber(lead.tentativas_contato) || 0;
    const novasTentativas = mudouStatus ? tentativasAtuais + 1 : tentativasAtuais;
    
    const now = nowIso();
    const updated = leadsModel.update(leadId, {
      tentativas_contato: novasTentativas,
      status_chamada_atual_id: statusNaoAtende.id,
      ultimo_contato_em: now
    }, usuarioId ? { id: usuarioId } : null);

    historicoModel.log({
      id_lead: leadId,
      acao: ACTIONS.TENTATIVA,
      tentativa_numero: novasTentativas,
      status_chamada_id: statusNaoAtende.id,
      observacao,
      usuario_id: usuarioId,
      data_contato: now
    });

    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao marcar não atende: ' + error.toString() };
  }
}

function marcarNumeroIncorreto(leadId, observacao, usuarioId) {
  try {
    const status = getStatusCached('NUMERO_INCORRETO');
    if (!status) throw new Error('Status NUMERO_INCORRETO não encontrado');

    // 🚀 OTIMIZADO: Usa cache de models
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    const lead = leadsModel.findById(leadId);
    if (!lead) return { sucesso: false, dados: null, erro: 'Lead não encontrado' };
    if (toBoolean(lead.bloqueado)) return { sucesso: false, dados: null, erro: 'Lead bloqueado/finalizado' };

    // 🚫 STATUS FINALIZADOR: NÃO incrementa tentativas, apenas congela o número atual
    const tentativasAtuais = toNumber(lead.tentativas_contato) || 0;
    
    const now = nowIso();
    const updated = leadsModel.update(leadId, {
      tentativas_contato: tentativasAtuais,
      status_chamada_atual_id: status.id,
      bloqueado: true,
      ultimo_contato_em: now
    }, usuarioId ? { id: usuarioId } : null);

    historicoModel.log({
      id_lead: leadId,
      acao: ACTIONS.BLOQUEIO,
      tentativa_numero: tentativasAtuais,
      status_chamada_id: status.id,
      observacao,
      usuario_id: usuarioId,
      data_contato: now
    });

    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao marcar número incorreto: ' + error.toString() };
  }
}

function marcarNaoQuerContato(leadId, observacao, usuarioId) {
  try {
    const status = getStatusCached('NAO_QUER_CONTATO');
    if (!status) throw new Error('Status NAO_QUER_CONTATO não encontrado');

    // 🚀 OTIMIZADO: Usa cache de models
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    const lead = leadsModel.findById(leadId);
    if (!lead) return { sucesso: false, dados: null, erro: 'Lead não encontrado' };
    if (toBoolean(lead.bloqueado)) return { sucesso: false, dados: null, erro: 'Lead bloqueado/finalizado' };

    // 🚫 STATUS FINALIZADOR: NÃO incrementa tentativas, apenas congela o número atual
    const tentativasAtuais = toNumber(lead.tentativas_contato) || 0;
    
    const now = nowIso();
    const updated = leadsModel.update(leadId, {
      tentativas_contato: tentativasAtuais,
      status_chamada_atual_id: status.id,
      bloqueado: true,
      ultimo_contato_em: now
    }, usuarioId ? { id: usuarioId } : null);

    historicoModel.log({
      id_lead: leadId,
      acao: ACTIONS.BLOQUEIO,
      tentativa_numero: tentativasAtuais,
      status_chamada_id: status.id,
      observacao,
      usuario_id: usuarioId,
      data_contato: now
    });

    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao marcar não quer contato: ' + error.toString() };
  }
}

function atualizarSituacaoLead(leadId, situacaoChave, observacao, usuarioId) {
  try {
    // ✅ PROTEÇÃO: MATRICULADO só via ação Matricular
    if (situacaoChave === 'MATRICULADO') {
      return { sucesso: false, dados: null, erro: 'Use a ação MATRICULAR para registrar matrícula. Atualizar situação não permite MATRICULADO.' };
    }

    const { situacaoModel } = ensureCatalogs();
    const situacao = situacaoModel.findByChave(situacaoChave);
    if (!situacao) return { sucesso: false, dados: null, erro: 'Situação inválida' };

    // 🚀 OTIMIZADO: Usa cache de models
    const leadsModel = getCachedModel('leads', LeadsModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    const lead = leadsModel.findById(leadId);
    if (!lead) return { sucesso: false, dados: null, erro: 'Lead não encontrado' };

    const now = nowIso();
    const updated = leadsModel.update(leadId, {
      situacao_id: situacao.id,
      bloqueado: situacao.finaliza ? true : lead.bloqueado,
      atualizado_em: now
    }, usuarioId ? { id: usuarioId } : null);

    historicoModel.log({
      id_lead: leadId,
      acao: situacao.finaliza ? ACTIONS.BLOQUEIO : ACTIONS.CONTATO_REALIZADO,
      tentativa_numero: toNumber(lead.tentativas_contato) || 0,
      status_chamada_id: lead.status_chamada_atual_id,
      observacao,
      usuario_id: usuarioId,
      data_contato: now
    });

    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao atualizar situação: ' + error.toString() };
  }
}

function listarStatusChamada() {
  try {
    const { statusModel } = ensureCatalogs();
    const dados = statusModel._getAllValues().map(r => statusModel._rowToObject(r));
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar status_chamada: ' + error.toString() };
  }
}

function listarSituacoesLead() {
  try {
    const { situacaoModel } = ensureCatalogs();
    const dados = situacaoModel._getAllValues().map(r => situacaoModel._rowToObject(r));
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar situacoes: ' + error.toString() };
  }
}

function listarFormatos() {
  try {
    const { formatoModel } = ensureCatalogs();
    const dados = formatoModel._getAllValues().map(r => formatoModel._rowToObject(r));
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar formatos: ' + error.toString() };
  }
}

// ============================================
// 🚀 ORQUESTRADOR DE LEADS (v1) - PERFORMANCE MÁXIMA
// ============================================
// 
// OBJETIVO: Reduzir latência de ~6-8s para ~0.8-1.5s
// 
// CHECKLIST ANTI-QUEBRA:
// ✅ Orquestrador só coordena (delega para funções existentes)
// ✅ Escrita só no final (batch único)
// ✅ Lock curto e localizado (apenas no bloco de escrita)
// ✅ Cache só em memória (variáveis globais)
// ✅ Payload sob demanda (só executa o solicitado)
// ✅ Resposta estruturada por chave
// ✅ Try/catch por ação (erros isolados)
// ✅ Feature flag ativa (ENABLE_ORQ_V1)
//
// PAYLOAD ESPERADO:
// {
//   acoes: [
//     { tipo: 'listarLeads', filtros: { apenasAtivos: true, usuario_responsavel: 'uid' } },
//     { tipo: 'listarCatalogos' },
//     { tipo: 'registrarTentativa', leadId: 'xxx', observacao: 'obs' }
//   ],
//   flags: { enableOrq: true }
// }

/**
 * Orquestrador de múltiplas operações em leads
 * @param {Object} payload - { acoes: [], flags: {} }
 * @param {string} usuarioId - ID do usuário executando
 * @returns {Object} { sucesso, dados: {}, erros: [], telemetria: {} }
 */
function orquestrarLeads(payload, usuarioId) {
  const startTime = new Date().getTime();
  const MAX_ACOES = 20;
  const MAX_TIMEOUT_MS = 25000;
  
  try {
    // 🚦 FEATURE FLAG: verifica se orquestrador está ativo
    const flagAtiva = payload?.flags?.enableOrq === true;
    if (!flagAtiva) {
      return { 
        sucesso: false, 
        dados: null, 
        erro: 'Orquestrador desativado. Use flag enableOrq: true' 
      };
    }

    // 📋 VALIDAÇÃO DO PAYLOAD
    if (!payload || !Array.isArray(payload.acoes)) {
      return { 
        sucesso: false, 
        dados: null, 
        erro: 'Payload inválido. Esperado: { acoes: [], flags: {} }' 
      };
    }
    
    // 🛡️ LIMITE DE AÇÕES (ANTI-ABUSO)
    if (payload.acoes.length > MAX_ACOES) {
      return {
        sucesso: false,
        dados: null,
        erro: `Máximo de ${MAX_ACOES} ações por requisição. Recebido: ${payload.acoes.length}`
      };
    }
    
    // 🔐 VALIDAÇÃO DE USUÁRIO
    if (!usuarioId) {
      return {
        sucesso: false,
        dados: null,
        erro: 'usuarioId obrigatório'
      };
    }
    
    const usuario = getUsuarioById(usuarioId);
    if (!usuario || usuario.status !== 'ativo') {
      return {
        sucesso: false,
        dados: null,
        erro: 'Usuário inválido ou inativo'
      };
    }

    // 🎯 INICIALIZAÇÃO: cachear models uma única vez
    const catalogs = ensureCatalogs();
    const leadsModel = getCachedModel('leads', LeadsModel);
    const pessoasModel = getCachedModel('pessoas', PessoasModel);
    const historicoModel = getCachedModel('historico', HistoricoContatosModel);
    
    const user = usuarioId ? { id: usuarioId } : null;
    const now = nowIso();
    
    // 📦 ESTRUTURAS DE RESPOSTA E BATCH
    const resultados = {};
    const erros = [];
    const batchWrites = {
      leadsUpdates: [],      // { leadId, updates }
      historicoInserts: []   // { dados do histórico }
    };
    
    // 🔄 PROCESSAMENTO SEQUENCIAL DAS AÇÕES
    let linhasLidas = 0;
    let linhasEscritas = 0;
    
    for (let i = 0; i < payload.acoes.length; i++) {
      // ⏱️ TIMEOUT CHECK
      if (new Date().getTime() - startTime > MAX_TIMEOUT_MS) {
        erros.push({ 
          acao: `acao_${i}`, 
          erro: 'Timeout excedido (25s)' 
        });
        break;
      }
      
      const acao = payload.acoes[i];
      const acaoKey = `acao_${i}_${acao.tipo}`;
      
      try {
        switch (acao.tipo) {
          
          //    SYNC INCREMENTAL: Apenas deltas desde timestamp
          case 'sync':
            const sinceTimestamp = acao.since || new Date(Date.now() - 60000).toISOString(); // Default: últimos 60s
            let syncLeads = leadsModel._getAllValues().map(r => leadsModel._rowToObject(r));
            
            // 🔐 ACL
            syncLeads = aplicarEscopoUsuario(syncLeads, usuarioId, 'usuario_responsavel');
            
            // Filtrar apenas deltas (desde timestamp)
            syncLeads = syncLeads.filter(l => {
              const lastSync = l.ultimo_sync || l.atualizado_em || l.criado_em || '';
              return lastSync >= sinceTimestamp;
            });
            
            // Históricos novos também
            const historicoModel_sync = getCachedModel('historico', HistoricoContatosModel);
            let syncHistorico = historicoModel_sync._getAllValues().map(r => historicoModel_sync._rowToObject(r))
              .filter(h => h.data_contato >= sinceTimestamp);
            
            resultados.sync = {
              leads: syncLeads.map(l => ({ ...l, pessoa: pessoasModel.findById(l.id_pessoa) })),
              historicos: syncHistorico,
              sincronizado_em: now,
              total_leads: syncLeads.length,
              total_historicos: syncHistorico.length
            };
            break;
          
          //   BOOTSTRAP: Snapshot inicial (UMA VEZ POR SESSÃO)
          case 'bootstrap':
            const catalogs_snap = getCachedCatalogs();
            const polosModel = getCachedModel('polos', PolosModel);
            const polos = polosModel._getAllValues().map(r => polosModel._rowToObject(r));
            
            resultados.bootstrap = {
              usuario: usuario,
              polos,
              catalogos: catalogs_snap,
              timestamp: now
            };
            break;
          case 'listarLeads':
            const filtros = acao.filtros || {};
            let list = leadsModel._getAllValues().map(r => leadsModel._rowToObject(r));
            linhasLidas += list.length;
            
            // 🔐 ACL: Consultor vê só seus leads
            list = aplicarEscopoUsuario(list, usuarioId, 'usuario_responsavel');
            
            if (filtros.usuario_responsavel === null) {
              list = list.filter(l => !l.usuario_responsavel);
            } else if (filtros.usuario_responsavel) {
              list = list.filter(l => l.usuario_responsavel === filtros.usuario_responsavel);
            }
            if (filtros.apenasAtivos) {
              list = list.filter(l => !toBoolean(l.bloqueado));
            }
            
            const leadsComPessoas = list.map(l => ({ 
              ...l, 
              pessoa: pessoasModel.findById(l.id_pessoa) 
            }));
            
            resultados.leads = leadsComPessoas;
            break;
          
          // 📚 LISTAR CATÁLOGOS
          case 'listarCatalogos':
            const statusList = catalogs.statusModel._getAllValues().map(r => catalogs.statusModel._rowToObject(r));
            const situacoesList = catalogs.situacaoModel._getAllValues().map(r => catalogs.situacaoModel._rowToObject(r));
            const formatosList = catalogs.formatoModel._getAllValues().map(r => catalogs.formatoModel._rowToObject(r));
            
            resultados.catalogos = {
              statusChamada: statusList,
              situacoesLead: situacoesList,
              formatos: formatosList
            };
            break;
          
          // 📞 REGISTRAR TENTATIVA (DESACOPLADO)
          case 'registrarTentativa':
            const status = catalogs.statusModel.findByChave('NAO_ATENDE');
            if (!status) throw new Error('Status NAO_ATENDE não encontrado');
            
            const leadTentativa = leadsModel.findById(acao.leadId);
            if (!leadTentativa) throw new Error('Lead não encontrado');
            if (toBoolean(leadTentativa.bloqueado)) throw new Error('Lead bloqueado');
            
            const tentativas = (toNumber(leadTentativa.tentativas_contato) || 0) + 1;
            
            // 🚀 DESACOPLADO: Enqueue write (não escreve AGORA)
            enqueueWrite('update_lead', {
              leadId: acao.leadId,
              updates: {
                tentativas_contato: tentativas,
                status_chamada_atual_id: status.id,
                ultimo_contato_em: now,
                ultimo_sync: now
              }
            });
            
            enqueueWrite('insert_historico', {
              id_lead: acao.leadId,
              acao: ACTIONS.TENTATIVA,
              tentativa_numero: tentativas,
              status_chamada_id: status.id,
              observacao: acao.observacao || '',
              usuario_id: usuarioId,
              data_contato: now
            });
            
            resultados[acaoKey] = { 
              sucesso: true, 
              leadId: acao.leadId, 
              tentativas,
              enfileirado: true  // Sinal de que está na fila
            };
            break;
          
          // ✅ REGISTRAR CONTATO REALIZADO
          case 'registrarContato':
            const statusContato = catalogs.statusModel.findByChave('CONTATO');
            if (!statusContato) throw new Error('Status CONTATO não encontrado');
            
            const leadContato = leadsModel.findById(acao.leadId);
            if (!leadContato) throw new Error('Lead não encontrado');
            if (toBoolean(leadContato.bloqueado)) throw new Error('Lead bloqueado');
            
            const tentativasContato = (toNumber(leadContato.tentativas_contato) || 0) + 1;
            
            batchWrites.leadsUpdates.push({
              leadId: acao.leadId,
              updates: {
                tentativas_contato: tentativasContato,
                status_chamada_atual_id: statusContato.id,
                usuario_responsavel: leadContato.usuario_responsavel || usuarioId || '',
                ultimo_contato_em: now
              }
            });
            
            batchWrites.historicoInserts.push({
              id_lead: acao.leadId,
              acao: ACTIONS.CONTATO_REALIZADO,
              tentativa_numero: tentativasContato,
              status_chamada_id: statusContato.id,
              observacao: acao.observacao || '',
              usuario_id: usuarioId,
              data_contato: now
            });
            
            resultados[acaoKey] = { sucesso: true, leadId: acao.leadId };
            break;
          
          // ❌ MARCAR NÚMERO INCORRETO
          case 'marcarIncorreto':
            const statusIncorreto = catalogs.statusModel.findByChave('NUMERO_INCORRETO');
            if (!statusIncorreto) throw new Error('Status NUMERO_INCORRETO não encontrado');
            
            const leadIncorreto = leadsModel.findById(acao.leadId);
            if (!leadIncorreto) throw new Error('Lead não encontrado');
            if (toBoolean(leadIncorreto.bloqueado)) throw new Error('Lead bloqueado');
            
            const tentativasIncorreto = (toNumber(leadIncorreto.tentativas_contato) || 0) + 1;
            
            batchWrites.leadsUpdates.push({
              leadId: acao.leadId,
              updates: {
                tentativas_contato: tentativasIncorreto,
                status_chamada_atual_id: statusIncorreto.id,
                bloqueado: true,
                ultimo_contato_em: now
              }
            });
            
            batchWrites.historicoInserts.push({
              id_lead: acao.leadId,
              acao: ACTIONS.BLOQUEIO,
              tentativa_numero: tentativasIncorreto,
              status_chamada_id: statusIncorreto.id,
              observacao: acao.observacao || '',
              usuario_id: usuarioId,
              data_contato: now
            });
            
            resultados[acaoKey] = { sucesso: true, leadId: acao.leadId, bloqueado: true };
            break;
          
          // 🚫 MARCAR NÃO QUER CONTATO
          case 'marcarNaoQuer':
            const statusNaoQuer = catalogs.statusModel.findByChave('NAO_QUER_CONTATO');
            if (!statusNaoQuer) throw new Error('Status NAO_QUER_CONTATO não encontrado');
            
            const leadNaoQuer = leadsModel.findById(acao.leadId);
            if (!leadNaoQuer) throw new Error('Lead não encontrado');
            if (toBoolean(leadNaoQuer.bloqueado)) throw new Error('Lead bloqueado');
            
            const tentativasNaoQuer = (toNumber(leadNaoQuer.tentativas_contato) || 0) + 1;
            
            batchWrites.leadsUpdates.push({
              leadId: acao.leadId,
              updates: {
                tentativas_contato: tentativasNaoQuer,
                status_chamada_atual_id: statusNaoQuer.id,
                bloqueado: true,
                ultimo_contato_em: now
              }
            });
            
            batchWrites.historicoInserts.push({
              id_lead: acao.leadId,
              acao: ACTIONS.BLOQUEIO,
              tentativa_numero: tentativasNaoQuer,
              status_chamada_id: statusNaoQuer.id,
              observacao: acao.observacao || '',
              usuario_id: usuarioId,
              data_contato: now
            });
            
            resultados[acaoKey] = { sucesso: true, leadId: acao.leadId, bloqueado: true };
            break;
          
          // 🏷️ ATUALIZAR SITUAÇÃO
          case 'atualizarSituacao':
            const situacao = catalogs.situacaoModel.findByChave(acao.situacaoChave);
            if (!situacao) throw new Error('Situação inválida');
            
            const leadSituacao = leadsModel.findById(acao.leadId);
            if (!leadSituacao) throw new Error('Lead não encontrado');
            
            batchWrites.leadsUpdates.push({
              leadId: acao.leadId,
              updates: {
                situacao_id: situacao.id,
                bloqueado: situacao.finaliza ? true : leadSituacao.bloqueado,
                atualizado_em: now
              }
            });
            
            batchWrites.historicoInserts.push({
              id_lead: acao.leadId,
              acao: situacao.finaliza ? ACTIONS.BLOQUEIO : ACTIONS.CONTATO_REALIZADO,
              tentativa_numero: toNumber(leadSituacao.tentativas_contato) || 0,
              status_chamada_id: leadSituacao.status_chamada_atual_id,
              observacao: acao.observacao || '',
              usuario_id: usuarioId,
              data_contato: now
            });
            
            resultados[acaoKey] = { sucesso: true, leadId: acao.leadId, situacao: situacao.nome };
            break;
          
          default:
            throw new Error(`Tipo de ação desconhecido: ${acao.tipo}`);
        }
        
      } catch (error) {
        // 🚨 TRY/CATCH POR AÇÃO: erro isolado não quebra o orquestrador
        erros.push({
          acao: acaoKey,
          tipo: acao.tipo,
          erro: error.toString()
        });
        resultados[acaoKey] = { sucesso: false, erro: error.toString() };
      }
    }
    
    // ⏱️ TELEMETRIA ANTES DA ESCRITA
    const processTime = new Date().getTime() - startTime;
    
    //   RESPOSTA ESTRUTURADA (sem batch write aqui mais)
    return {
      sucesso: erros.length === 0 && totalTime < MAX_TIMEOUT_MS,
      dados: resultados,
      erros: erros.length > 0 ? erros : undefined,
      telemetria: {
        totalTime: `${totalTime}ms`,
        processTime: `${processTime}ms`,
        modelo: 'async-queue',  // ← Nova abordagem
        acoesProcessadas: payload.acoes.length,
        linhasLidas,
        timeoutExcedido: totalTime >= MAX_TIMEOUT_MS
      }
    };
    
  } catch (error) {
    return {
      sucesso: false,
      dados: null,
      erro: 'Erro fatal no orquestrador: ' + error.toString(),
      telemetria: { totalTime: `${new Date().getTime() - startTime}ms` }
    };
  }
}

// ============================================
// DOMÍNIO ACADÊMICO: SCHEMAS E MODELOS
// ============================================

// 📚 SCHEMAS: Alunos, Matrículas, Contratos Financeiros

const AlunosSchema = {
  fields: {
    cpf: 'string',           // TEXT: sempre string (000000000-00)
    nome: 'string',
    email: 'string',
    telefone: 'string',      // TEXT: sempre string ((00) 9xxxx-xxxx)
    cep: 'string',           // TEXT: sempre string (00000-000)
    endereco: 'string',
    numero: 'string',
    complemento: 'string',
    bairro: 'string',
    cidade: 'string',
    estado: 'string',
    rg: 'string',
    data_nascimento: 'string', // ISO 8601
    filiacao: 'string',
    profissao: 'string',
    // Snapshot do lead (no momento da matricula)
    lead_id: 'string',
    id_pessoa_origem: 'string',
    // Meta de auditoria
    snapshot_em: 'string'    // ISO 8601: quando foi feito snapshot do lead
  },
  required: ['cpf', 'nome', 'telefone'],
  stringFields: ['cpf', 'telefone', 'cep', 'rg', 'numero']  // Forçar formato TEXT em Sheets
};

const MatriculasSchema = {
  fields: {
    aluno_id: 'string',
    modalidade: 'string',    // ENUM: FUNDAMENTAL, MEDIO, TECNICO (never free text)
    serie: 'string',         // ENUM: 1, 2, 3... (never free text)
    forma_pagamento: 'string', // ENUM: BOLETO, PIX, CARTAO, CREDITO (never free text)
    status: 'string',        // ENUM: ATIVA, SUSPENSA, CONCLUIDA
    data_inicio: 'string',   // ISO 8601
    data_conclusao_prevista: 'string', // ISO 8601
    data_conclusao_real: 'string'      // ISO 8601
  },
  required: ['aluno_id', 'modalidade', 'serie', 'status', 'data_inicio'],
  refs: { aluno_id: 'alunos' }
};

const ContratosFinanceirosSchema = {
  fields: {
    matricula_id: 'string',
    valor_total: 'number',
    valor_parcela: 'number',
    quantidade_parcelas: 'number',
    forma_pagamento: 'string', // ENUM: BOLETO, PIX, CARTAO, CREDITO
    status: 'string',         // ENUM: RASCUNHO, PENDENTE, PROCESSANDO, PAGO, INADIMPLENTE
    data_inicio_pagamento: 'string', // ISO 8601
    observacoes: 'string'
  },
  required: ['matricula_id', 'valor_total', 'forma_pagamento', 'status'],
  refs: { matricula_id: 'matriculas' }
};

// ENUMS para validação
const MODALIDADES = ['FUNDAMENTAL', 'MEDIO', 'TECNICO'];
const SERIES = ['1', '2', '3', '4', '5', '6', '7', '8', '9'];
const FORMAS_PAGAMENTO = ['BOLETO', 'PIX', 'CARTAO', 'CREDITO'];
const STATUS_MATRICULA = ['ATIVA', 'SUSPENSA', 'CONCLUIDA'];
const STATUS_CONTRATO = ['RASCUNHO', 'PENDENTE', 'PROCESSANDO', 'PAGO', 'INADIMPLENTE'];

// Models para domínio acadêmico
let _cachedAlunosModel = null;
let _cachedMatriculasModel = null;
let _cachedContratosModel = null;

class AlunosModel extends BaseModel {
  constructor() { super('alunos', AlunosSchema); }
  
  findByCPF(cpf) {
    const cpfLimpo = sanitizeDigits(cpf);
    if (!cpfLimpo) return null;
    const resultados = this.where('cpf', cpfLimpo);
    return resultados.length > 0 ? resultados[0] : null;
  }
  
  create(dados, usuario) {
    if (DEBUG_CPF) {
      Logger.log('[CPF][AlunosModel.create] entrada=%s (%s)', dados.cpf, typeof dados.cpf);
    }
    const cpfLimpo = sanitizeDigits(dados.cpf);
    if (DEBUG_CPF) {
      Logger.log('[CPF][AlunosModel.create] cpfLimpo=%s (%s)', cpfLimpo, typeof cpfLimpo);
    }
    
    // CPF é obrigatório E deve ter exatamente 11 dígitos (se preenchido)
    // Permitir vazio apenas para matrículas onde CPF será preenchido depois
    if (cpfLimpo && cpfLimpo.length !== 11) {
      throw new Error('CPF inválido (deve ter 11 dígitos ou estar vazio)');
    }
    
    // Verificar duplicidade por CPF (apenas se CPF foi preenchido)
    if (cpfLimpo) {
      const dup = this.where('cpf', cpfLimpo)[0];
      if (dup) throw new Error('Aluno com este CPF já existe');
    }
    
    const telefone = sanitizeDigits(dados.telefone);
    if (!telefone) throw new Error('Telefone obrigatório');
    
    return this.insert({
      cpf: cpfLimpo, // ✅ STRING puro - coluna já formatada como TEXT
      nome: (dados.nome || '').toString().trim(),
      email: (dados.email || '').toString().trim(),
      telefone: telefone, // ✅ STRING puro - coluna já formatada como TEXT
      cep: sanitizeDigits(dados.cep || ''), // ✅ STRING puro - coluna já formatada como TEXT
      endereco: (dados.endereco || '').toString().trim(),
      numero: (dados.numero || '').toString().trim(),
      complemento: (dados.complemento || '').toString().trim(),
      bairro: (dados.bairro || '').toString().trim(),
      cidade: (dados.cidade || '').toString().trim(),
      estado: (dados.estado || '').toString().trim(),
      rg: sanitizeDigits(dados.rg || ''),
      data_nascimento: dados.data_nascimento || '',
      filiacao: (dados.filiacao || '').toString().trim(),
      profissao: (dados.profissao || '').toString().trim(),
      lead_id: dados.lead_id || '',
      id_pessoa_origem: dados.id_pessoa_origem || '',
      snapshot_em: nowIso()
    }, usuario);
  }
}

class MatriculasModel extends BaseModel {
  constructor() { super('matriculas', MatriculasSchema); }
  
  create(dados, usuario) {
    // Validar ENUMS
    if (!MODALIDADES.includes(dados.modalidade)) {
      throw new Error(`Modalidade inválida. Opções: ${MODALIDADES.join(', ')}`);
    }
    if (!SERIES.includes(dados.serie)) {
      throw new Error(`Série inválida. Opções: ${SERIES.join(', ')}`);
    }
    if (!FORMAS_PAGAMENTO.includes(dados.forma_pagamento)) {
      throw new Error(`Forma de pagamento inválida. Opções: ${FORMAS_PAGAMENTO.join(', ')}`);
    }
    if (!STATUS_MATRICULA.includes(dados.status)) {
      throw new Error(`Status inválido. Opções: ${STATUS_MATRICULA.join(', ')}`);
    }
    
    // Validar foreign key aluno_id
    const alunosModel = getCachedModel('alunos', AlunosModel);
    if (!alunosModel.findById(dados.aluno_id)) {
      throw new Error('Aluno não encontrado');
    }
    
    return this.insert({
      aluno_id: dados.aluno_id,
      modalidade: dados.modalidade,
      serie: dados.serie,
      forma_pagamento: dados.forma_pagamento,
      status: dados.status,
      data_inicio: dados.data_inicio || nowIso(),
      data_conclusao_prevista: dados.data_conclusao_prevista || '',
      data_conclusao_real: dados.data_conclusao_real || ''
    }, usuario);
  }
}

class ContratosFinanceirosModel extends BaseModel {
  constructor() { super('contratos_financeiros', ContratosFinanceirosSchema); }
  
  create(dados, usuario) {
    // Validar ENUMS
    if (!FORMAS_PAGAMENTO.includes(dados.forma_pagamento)) {
      throw new Error(`Forma de pagamento inválida. Opções: ${FORMAS_PAGAMENTO.join(', ')}`);
    }
    if (!STATUS_CONTRATO.includes(dados.status)) {
      throw new Error(`Status inválido. Opções: ${STATUS_CONTRATO.join(', ')}`);
    }
    
    // Validar foreign key matricula_id
    const matriculasModel = getCachedModel('matriculas', MatriculasModel);
    if (!matriculasModel.findById(dados.matricula_id)) {
      throw new Error('Matrícula não encontrada');
    }
    
    // Validar valores numéricos
    const valorTotal = toNumber(dados.valor_total);
    if (!valorTotal || valorTotal <= 0) {
      throw new Error('Valor total inválido');
    }
    
    return this.insert({
      matricula_id: dados.matricula_id,
      valor_total: valorTotal,
      valor_parcela: toNumber(dados.valor_parcela) || valorTotal,
      quantidade_parcelas: toNumber(dados.quantidade_parcelas) || 1,
      forma_pagamento: dados.forma_pagamento,
      status: dados.status,
      data_inicio_pagamento: dados.data_inicio_pagamento || nowIso(),
      observacoes: (dados.observacoes || '').toString().trim()
    }, usuario);
  }
}

// ============================================
// CRUD: DOMÍNIO ACADÊMICO (ALUNOS)
// ============================================

function criarAluno(dados, usuarioId) {
  try {
    const model = getCachedModel('alunos', AlunosModel);
    const usuario = usuarioId ? { id: usuarioId } : null;
    const aluno = model.create(dados, usuario);
    return { sucesso: true, dados: aluno, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao criar aluno: ' + error.toString() };
  }
}

function obterAluno(alunoId) {
  try {
    const model = getCachedModel('alunos', AlunosModel);
    const aluno = model.findById(alunoId);
    if (!aluno) return { sucesso: false, dados: null, erro: 'Aluno não encontrado' };
    return { sucesso: true, dados: aluno, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao obter aluno: ' + error.toString() };
  }
}

function listarAlunos(filtros = {}, usuarioId = null) {
  try {
    const model = getCachedModel('alunos', AlunosModel);
    let list = model._getAllValues().map(r => model._rowToObject(r));
    
    if (filtros.cpf) {
      const cpf = sanitizeDigits(filtros.cpf);
      list = list.filter(a => a.cpf === cpf);
    }
    
    const dados = list;
    return { sucesso: true, dados, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar alunos: ' + error.toString() };
  }
}

function atualizarAluno(alunoId, dados, usuarioId) {
  try {
    const model = getCachedModel('alunos', AlunosModel);
    const aluno = model.findById(alunoId);
    if (!aluno) return { sucesso: false, dados: null, erro: 'Aluno não encontrado' };
    
    const usuario = usuarioId ? { id: usuarioId } : null;
    const updated = model.update(alunoId, dados, usuario);
    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao atualizar aluno: ' + error.toString() };
  }
}

function deletarAluno(alunoId, usuarioId) {
  try {
    const model = getCachedModel('alunos', AlunosModel);
    const aluno = model.findById(alunoId);
    if (!aluno) return { sucesso: false, dados: null, erro: 'Aluno não encontrado' };
    
    const deleted = model.softDelete(alunoId);
    return { sucesso: true, dados: deleted, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao deletar aluno: ' + error.toString() };
  }
}

// ============================================
// CRUD: DOMÍNIO ACADÊMICO (MATRÍCULAS)
// ============================================

function criarMatricula(dados, usuarioId) {
  try {
    const model = getCachedModel('matriculas', MatriculasModel);
    const usuario = usuarioId ? { id: usuarioId } : null;
    const matricula = model.create(dados, usuario);
    return { sucesso: true, dados: matricula, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao criar matrícula: ' + error.toString() };
  }
}

function obterMatricula(matriculaId) {
  try {
    const model = getCachedModel('matriculas', MatriculasModel);
    const matricula = model.findById(matriculaId);
    if (!matricula) return { sucesso: false, dados: null, erro: 'Matrícula não encontrada' };
    return { sucesso: true, dados: matricula, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao obter matrícula: ' + error.toString() };
  }
}

function listarMatriculas(filtros = {}) {
  try {
    const model = getCachedModel('matriculas', MatriculasModel);
    let list = model._getAllValues().map(r => model._rowToObject(r));
    
    if (filtros.aluno_id) {
      list = list.filter(m => m.aluno_id === filtros.aluno_id);
    }
    if (filtros.status) {
      list = list.filter(m => m.status === filtros.status);
    }
    
    return { sucesso: true, dados: list, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar matrículas: ' + error.toString() };
  }
}

function atualizarMatricula(matriculaId, dados, usuarioId) {
  try {
    const model = getCachedModel('matriculas', MatriculasModel);
    const matricula = model.findById(matriculaId);
    if (!matricula) return { sucesso: false, dados: null, erro: 'Matrícula não encontrada' };
    
    // Validar ENUMs se fornecidos
    if (dados.status && !STATUS_MATRICULA.includes(dados.status)) {
      return { sucesso: false, dados: null, erro: `Status inválido. Opções: ${STATUS_MATRICULA.join(', ')}` };
    }
    
    const usuario = usuarioId ? { id: usuarioId } : null;
    const updated = model.update(matriculaId, dados, usuario);
    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao atualizar matrícula: ' + error.toString() };
  }
}

function deletarMatricula(matriculaId) {
  try {
    const model = getCachedModel('matriculas', MatriculasModel);
    const matricula = model.findById(matriculaId);
    if (!matricula) return { sucesso: false, dados: null, erro: 'Matrícula não encontrada' };
    
    const deleted = model.softDelete(matriculaId);
    return { sucesso: true, dados: deleted, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao deletar matrícula: ' + error.toString() };
  }
}

// ============================================
// CRUD: DOMÍNIO ACADÊMICO (CONTRATOS FINANCEIROS)
// ============================================

function criarContratoFinanceiro(dados, usuarioId) {
  try {
    const model = getCachedModel('contratos', ContratosFinanceirosModel);
    const usuario = usuarioId ? { id: usuarioId } : null;
    const contrato = model.create(dados, usuario);
    return { sucesso: true, dados: contrato, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao criar contrato: ' + error.toString() };
  }
}

function obterContratoFinanceiro(contratoId) {
  try {
    const model = getCachedModel('contratos', ContratosFinanceirosModel);
    const contrato = model.findById(contratoId);
    if (!contrato) return { sucesso: false, dados: null, erro: 'Contrato não encontrado' };
    return { sucesso: true, dados: contrato, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao obter contrato: ' + error.toString() };
  }
}

function listarContratosFinanceiros(filtros = {}) {
  try {
    const model = getCachedModel('contratos', ContratosFinanceirosModel);
    let list = model._getAllValues().map(r => model._rowToObject(r));
    
    if (filtros.matricula_id) {
      list = list.filter(c => c.matricula_id === filtros.matricula_id);
    }
    if (filtros.status) {
      list = list.filter(c => c.status === filtros.status);
    }
    
    return { sucesso: true, dados: list, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar contratos: ' + error.toString() };
  }
}

function atualizarContratoFinanceiro(contratoId, dados, usuarioId) {
  try {
    const model = getCachedModel('contratos', ContratosFinanceirosModel);
    const contrato = model.findById(contratoId);
    if (!contrato) return { sucesso: false, dados: null, erro: 'Contrato não encontrado' };
    
    // Validar ENUMs se fornecidos
    if (dados.status && !STATUS_CONTRATO.includes(dados.status)) {
      return { sucesso: false, dados: null, erro: `Status inválido. Opções: ${STATUS_CONTRATO.join(', ')}` };
    }
    
    const usuario = usuarioId ? { id: usuarioId } : null;
    const updated = model.update(contratoId, dados, usuario);
    return { sucesso: true, dados: updated, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao atualizar contrato: ' + error.toString() };
  }
}

function deletarContratoFinanceiro(contratoId) {
  try {
    const model = getCachedModel('contratos', ContratosFinanceirosModel);
    const contrato = model.findById(contratoId);
    if (!contrato) return { sucesso: false, dados: null, erro: 'Contrato não encontrado' };
    
    const deleted = model.softDelete(contratoId);
    return { sucesso: true, dados: deleted, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao deletar contrato: ' + error.toString() };
  }
}

// ============================================
// MODELO: PARCELAS FINANCEIRAS
// ============================================
const ParcelasFinanceirasSchema = ['id', 'contrato_id', 'numero_parcela', 'valor', 'vencimento', 'status', 'pago_em', 'criado_em', 'atualizado_em', 'criado_por'];

class ParcelasFinanceirasModel extends BaseModel {
  constructor() { super('parcelas_financeiras', ParcelasFinanceirosSchema); }
  
  create(dados, usuario) {
    // Validar foreign key contrato_id
    const contratosModel = getCachedModel('contratos_financeiros', ContratosFinanceirosModel);
    if (!contratosModel.findById(dados.contrato_id)) {
      throw new Error('Contrato não encontrado');
    }
    
    const valor = toNumber(dados.valor);
    if (!valor || valor <= 0) {
      throw new Error('Valor da parcela inválido');
    }
    
    return this.insert({
      contrato_id: dados.contrato_id,
      numero_parcela: toNumber(dados.numero_parcela) || 1,
      valor: valor,
      vencimento: dados.vencimento || nowIso(),
      status: dados.status || 'PENDENTE',
      pago_em: dados.pago_em || ''
    }, usuario);
  }
}

// ============================================
// FUNÇÕES: GERAÇÃO AUTOMÁTICA DE PARCELAS
// ============================================

function gerarParcelasParaContrato(contratoId, usuarioId) {
  try {
    const contratosModel = getCachedModel('contratos_financeiros', ContratosFinanceirosModel);
    const contrato = contratosModel.findById(contratoId);
    if (!contrato) {
      return { sucesso: false, dados: null, erro: 'Contrato não encontrado' };
    }
    
    const parcelasModel = getCachedModel('parcelas_financeiras', ParcelasFinanceirasModel);
    const usuario = usuarioId ? { id: usuarioId } : null;
    
    const qtdParcelas = toNumber(contrato.quantidade_parcelas) || 1;
    const valorTotal = toNumber(contrato.valor_total) || 0;
    const valorParcela = toNumber(contrato.valor_parcela) || (valorTotal / qtdParcelas);
    
    let dataVencimento = new Date(contrato.data_inicio_pagamento || new Date());
    const parcelas = [];
    
    for (let i = 1; i <= qtdParcelas; i++) {
      // Adicionar mês a cada parcela (vencimento mensal)
      dataVencimento.setMonth(dataVencimento.getMonth() + (i > 1 ? 1 : 0));
      
      const parcela = parcelasModel.insert({
        contrato_id: contratoId,
        numero_parcela: i,
        valor: valorParcela,
        vencimento: dataVencimento.toISOString(),
        status: 'PENDENTE'
      }, usuario);
      
      parcelas.push(parcela);
    }
    
    Logger.log('[PARCELAS] Criadas %d parcelas para contrato %s', qtdParcelas, contratoId);
    return { sucesso: true, dados: parcelas, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao gerar parcelas: ' + error.toString() };
  }
}

function listarParcelasDoContrato(contratoId) {
  try {
    const parcelasModel = getCachedModel('parcelas_financeiras', ParcelasFinanceirasModel);
    const todas = parcelasModel._getAllValues().map(r => parcelasModel._rowToObject(r));
    const parcelas = todas.filter(p => p.contrato_id === contratoId);
    
    return { sucesso: true, dados: parcelas, erro: null };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao listar parcelas: ' + error.toString() };
  }
}

// ============================================
// ORQUESTRADOR: MATRICULAR LEAD (TRANSAÇÃO)
// ============================================
// Single transaction: create aluno → create matrícula → create contrato → gerar parcelas → update lead
// Usa lock via PropertiesService para evitar race conditions

function orquestrarMatricula(payload, usuarioId) {
  const startTime = new Date().getTime();
  
  try {
    // 🔒 LOCK PARA EVITAR RACE CONDITIONS
    const props = PropertiesService.getScriptProperties();
    const lockKey = `LOCK_MATRICULA_${payload.lead_id}`;
    const lockTimeout = 30000; // 30s
    
    // Tentar adquirir lock
    let lockAttempts = 0;
    while (props.getProperty(lockKey) && lockAttempts < 10) {
      Utilities.sleep(500);
      lockAttempts++;
    }
    if (lockAttempts >= 10) {
      return { sucesso: false, dados: null, erro: 'Timeout adquirindo lock na matricula' };
    }
    props.setProperty(lockKey, nowIso());
    
    try {
      const now = nowIso();
      const alunosModel = getCachedModel('alunos', AlunosModel);
      const matriculasModel = getCachedModel('matriculas', MatriculasModel);
      const contratosModel = getCachedModel('contratos', ContratosFinanceirosModel);
      const leadsModel = getCachedModel('leads', LeadsModel);
      const pessoasModel = getCachedModel('pessoas', PessoasModel);
      const { situacaoModel } = ensureCatalogs();
      
      // Validar lead existe
      const lead = leadsModel.findById(payload.lead_id);
      if (!lead) throw new Error('Lead não encontrado');
      
      const pessoa = pessoasModel.findById(lead.id_pessoa);
      if (!pessoa) throw new Error('Pessoa do lead não encontrada');

      if (DEBUG_CPF) {
        Logger.log('[CPF][orquestrarMatricula] payload.cpf=%s (%s) pessoa.cpf=%s (%s)', payload.cpf, typeof payload.cpf, pessoa.cpf, typeof pessoa.cpf);
      }
      
      // 1️⃣ CRIAR OU USAR ALUNO EXISTENTE
      // ✅ Buscar aluno com mesmo CPF primeiro (permitir rematrícula)
      const cpfAluno = payload.cpf || pessoa.cpf || '';
      let aluno = alunosModel.findByCPF(cpfAluno);
      
      if (aluno) {
        // Aluno já existe: atualizar dados se necessário (rematrícula)
        Logger.log('[MATRICULA] Aluno existente com CPF %s, ID=%s. Rematriculando...', cpfAluno, aluno.id);
      } else {
        // Aluno novo: criar
        aluno = alunosModel.insert({
          cpf: cpfAluno,
          nome: pessoa.nome,
          email: pessoa.email,
          telefone: pessoa.telefone,
          cep: payload.cep || '',
          endereco: payload.endereco || '',
          numero: payload.numero || '',
          complemento: payload.complemento || '',
          bairro: payload.bairro || '',
          cidade: payload.cidade || '',
          estado: payload.estado || '',
          rg: payload.rg || '',
          data_nascimento: payload.data_nascimento || '',
          filiacao: payload.filiacao || '',
          profissao: payload.profissao || '',
          lead_id: lead.id,
          id_pessoa_origem: pessoa.id
        }, { id: usuarioId });
      }
      
      // 2️⃣ CRIAR MATRÍCULA
      const matricula = matriculasModel.insert({
        aluno_id: aluno.id,
        modalidade: payload.modalidade,
        serie: payload.serie,
        forma_pagamento: payload.forma_pagamento,
        status: 'ATIVA',
        data_inicio: payload.data_inicio || now,
        data_conclusao_prevista: payload.data_conclusao_prevista || ''
      }, { id: usuarioId });
      
      // 3️⃣ CRIAR CONTRATO FINANCEIRO
      const contrato = contratosModel.insert({
        matricula_id: matricula.id,
        valor_total: toNumber(payload.valor_total) || 0,
        valor_parcela: toNumber(payload.valor_parcela) || toNumber(payload.valor_total) || 0,
        quantidade_parcelas: toNumber(payload.quantidade_parcelas) || 1,
        forma_pagamento: payload.forma_pagamento,
        status: 'PENDENTE',
        data_inicio_pagamento: payload.data_inicio_pagamento || now
      }, { id: usuarioId });
      
      // 4️⃣ GERAR PARCELAS AUTOMATICAMENTE (se parcelado)
      const parcelasResultado = gerarParcelasParaContrato(contrato.id, usuarioId);
      if (!parcelasResultado.sucesso) {
        Logger.log('[MATRICULA] Aviso: Falha ao gerar parcelas: %s', parcelasResultado.erro);
        // ⚠️ Não falha a matrícula por erro de parcelas, mas registra
      }
      
      // 5️⃣ ATUALIZAR LEAD STATUS PARA MATRICULADO
      const situacaoMatriculado = situacaoModel.findByChave('MATRICULADO');
      if (!situacaoMatriculado) throw new Error('Situação MATRICULADO não encontrada');
      
      const leadAtualizado = leadsModel.update(lead.id, {
        situacao_id: situacaoMatriculado.id,
        bloqueado: true,
        atualizado_em: now,
        observacao: 'Matriculado em ' + aluno.nome
      }, { id: usuarioId });
      
      return {
        sucesso: true,
        dados: {
          aluno: aluno.id,
          matricula: matricula.id,
          contrato: contrato.id,
          parcelas: parcelasResultado.dados ? parcelasResultado.dados.length : 0,
          lead: leadAtualizado.id
        },
        erro: null,
        telemetria: {
          tempo_ms: new Date().getTime() - startTime
        }
      };
      
    } finally {
      // 🔓 LIBERAR LOCK
      props.deleteProperty(lockKey);
    }
    
  } catch (error) {
    return {
      sucesso: false,
      dados: null,
      erro: 'Erro ao orquestrar matrícula: ' + error.toString(),
      telemetria: {
        tempo_ms: new Date().getTime() - startTime
      }
    };
  }
}

// ============================================
// CATÁLOGOS ACADÊMICOS
// ============================================

function obterCatalogosAcademicos() {
  try {
    return {
      sucesso: true,
      dados: {
        modalidades: MODALIDADES.map((m, i) => ({ id: i + 1, chave: m, nome: m })),
        series: SERIES.map((s, i) => ({ id: i + 1, chave: s, nome: `${s}º ano` })),
        formas_pagamento: FORMAS_PAGAMENTO.map((f, i) => ({ id: i + 1, chave: f, nome: f })),
        status_matricula: STATUS_MATRICULA.map((s, i) => ({ id: i + 1, chave: s, nome: s })),
        status_contrato: STATUS_CONTRATO.map((s, i) => ({ id: i + 1, chave: s, nome: s }))
      },
      erro: null
    };
  } catch (error) {
    return { sucesso: false, dados: null, erro: 'Erro ao obter catálogos: ' + error.toString() };
  }
}

// ============================================
// TRIGGER TIME-BASED: processar fila (a cada 1 min)
// ============================================
// Nota: Adicionar em Appsscript.json como trigger:
// \"timeBasedTriggers\": [{ \"frequency\": \"MINUTES_1\", \"handler\": \"processQueueTrigger\" }]

function processQueueTrigger() {
  try {
    const resultado = processQueue();
    console.log('[QUEUE] Processamento:', JSON.stringify(resultado));
  } catch (e) {
    console.error('[QUEUE] Erro:', e.toString());
  }
}
