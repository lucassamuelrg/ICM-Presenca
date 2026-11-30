/**
 * ICM Santa Efigênia — API de Controle de Presença
 * Backend do app PWA. Fonte da verdade: Google Sheets.
 *
 * v7:
 *  + Visitantes não identificados por evento e por classe (aba VisitantesNI)
 *  + Ação salvarVisitantesNaoIdentificados (porClasse + quantidade)
 *  + presencas / relatorioDia retornam visitantesNaoIdentificados(PorClasse)
 *
 * v6:
 *  1. dataHoraISO: timestamp de presenças/experiências em ISO 8601 (era Date.toString)
 *  2. relatorioMes: valida faixa real de mês (rejeita 2026-13) e normaliza AAAA-MM
 *  3. testeDiagnostico: verificação de abas pelas constantes (evita falso alarme)
 *  Mantidas as correções da v5.
 */

const SS = SpreadsheetApp.getActiveSpreadsheet();

const ABA_MEMBROS = 'Membros';
const ABA_VISITANTES = 'Visitantes';
const ABA_EVENTOS = 'Eventos';
const ABA_PRESENCAS = 'Presencas';
const ABA_EXPERIENCIAS = 'Experiencias';
const ABA_VISITANTES_NI = 'VisitantesNI';

const TOKEN = 'ICM-SANTA-EFIGENIA-2026';

const CLASSES = ['VR', 'SRA', 'JV', 'ADL', 'INT', 'CRI', '0-3'];

// ============ ROTEAMENTO ============

function doGet(e) {
  return rotear(e, 'GET');
}

function doPost(e) {
  return rotear(e, 'POST');
}

function rotear(e, metodo) {
  try {
    const p = (e && e.parameter) || {};
    let body = {};

    if (metodo === 'POST' && e.postData && e.postData.contents) {
      try {
        body = JSON.parse(e.postData.contents);
      } catch (errParse) {
        body = {};
      }
    }

    const dados = Object.assign({}, p, body);

    if (dados.token !== TOKEN) {
      return resposta({ ok: false, erro: 'Token inválido' });
    }

    const acao = dados.acao;

    switch (acao) {
      case 'ping':                              return resposta({ ok: true, agora: new Date().toISOString() });
      case 'base':                              return resposta(obterBase());
      case 'eventos':                           return resposta(listarEventos(dados));
      case 'criarEvento':                       return resposta(criarEvento(dados));
      case 'presencas':                         return resposta(listarPresencas(dados));
      case 'checkin':                           return resposta(registrarPresenca(dados));
      case 'salvarPresencasLote':               return resposta(salvarPresencasLote(dados));
      case 'salvarVisitantesNaoIdentificados':  return resposta(salvarVisitantesNaoIdentificados(dados));
      case 'salvarVisitantes':                  return resposta(salvarVisitantes(dados));
      case 'editarVisitante':                   return resposta(editarVisitante(dados));
      case 'experiencia':                       return resposta(salvarExperiencia(dados));
      case 'relatorioDia':                      return resposta(relatorioDia(dados));
      case 'relatorioMes':                      return resposta(relatorioMes(dados));
      case 'vniMes':                            return resposta(vniMes(dados));
      case 'listarPessoas':                     return resposta(listarPessoas(dados));
      case 'salvarPessoa':                      return resposta(salvarPessoa(dados));
      case 'inativarPessoa':                    return resposta(inativarPessoa(dados));
      case 'reativarPessoa':                    return resposta(reativarPessoa(dados));
      default:                                  return resposta({ ok: false, erro: 'Ação desconhecida: ' + acao });
    }
  } catch (err) {
    return resposta({ ok: false, erro: String(err && err.message ? err.message : err) });
  }
}

function resposta(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============ UTILITÁRIOS ============

function lerAba(nome) {
  const aba = SS.getSheetByName(nome);
  if (!aba) return [];

  const valores = aba.getDataRange().getValues();
  if (valores.length < 2) return [];

  const cab = valores[0];
  const linhas = [];

  for (let i = 1; i < valores.length; i++) {
    const obj = { _linha: i + 1 };
    let vazia = true;

    for (let j = 0; j < cab.length; j++) {
      obj[cab[j]] = valores[i][j];
      if (valores[i][j] !== '' && valores[i][j] !== null) vazia = false;
    }

    if (!vazia) linhas.push(obj);
  }

  return linhas;
}

function normalizar(txt) {
  return String(txt === null || txt === undefined ? '' : txt)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim();
}

function chaveColuna(txt) {
  return normalizar(txt).replace(/\s+/g, '');
}

function dataISO(valor) {
  if (!valor) return '';
  if (valor instanceof Date) {
    return Utilities.formatDate(valor, 'UTC', 'yyyy-MM-dd');
  }
  return String(valor).substring(0, 10);
}

function agora() {
  return Utilities.formatDate(new Date(), 'America/Sao_Paulo', "yyyy-MM-dd'T'HH:mm:ss");
}

/**
 * Converte a célula Timestamp em ISO 8601 (America/Sao_Paulo).
 * Aceita Date (caso normal), serial numérico do Sheets (célula sem formato de
 * data) e texto já pronto. Sem isso, String(Date) devolve
 * "Wed Nov 18 2026 03:47:57 GMT-0300 (...)" e quebra ordenação/comparação.
 */
function dataHoraISO(valor) {
  if (valor === '' || valor === null || valor === undefined) return '';

  if (valor instanceof Date) {
    return Utilities.formatDate(valor, 'America/Sao_Paulo', "yyyy-MM-dd'T'HH:mm:ss");
  }

  if (typeof valor === 'number' && isFinite(valor)) {
    const ms = Math.round((valor - 25569) * 86400 * 1000);
    return Utilities.formatDate(new Date(ms), 'UTC', "yyyy-MM-dd'T'HH:mm:ss");
  }

  return String(valor);
}

function ordenarPorNome(lista) {
  return lista.sort(function (a, b) {
    const x = normalizar(a.nome);
    const y = normalizar(b.nome);
    if (x < y) return -1;
    if (x > y) return 1;
    return 0;
  });
}

/**
 * Garante que as colunas existam no cabeçalho e devolve o mapa nome -> índice (1-based).
 * Casa nomes ignorando acento, caixa e espaços: "Registrado por" == "RegistradoPor".
 */
function resolverColunas(aba, nomes) {
  const largura = Math.max(aba.getLastColumn(), 1);
  const cab = aba.getRange(1, 1, 1, largura).getValues()[0];

  const mapa = {};
  for (let i = 0; i < cab.length; i++) {
    const k = chaveColuna(cab[i]);
    if (k && mapa[k] === undefined) mapa[k] = i + 1;
  }

  let proxima = largura + 1;
  const out = {};

  nomes.forEach(function (nome) {
    const k = chaveColuna(nome);
    if (mapa[k] === undefined) {
      aba.getRange(1, proxima).setValue(nome);
      mapa[k] = proxima;
      proxima++;
    }
    out[nome] = mapa[k];
  });

  return out;
}

/** Lê, altera e regrava UMA linha preservando colunas fora do mapa. */
function gravarLinha(aba, linha, colunas, valores) {
  const largura = Math.max(aba.getLastColumn(), 1);
  const atual = aba.getRange(linha, 1, 1, largura).getValues()[0];

  Object.keys(valores).forEach(function (nome) {
    if (colunas[nome] !== undefined) {
      atual[colunas[nome] - 1] = valores[nome];
    }
  });

  aba.getRange(linha, 1, 1, largura).setValues([atual]);
}

/** Rótulo amigável para EXIBIÇÃO na API. */
function rotuloGrupo(grupo) {
  const n = normalizar(grupo).replace(/\s+/g, ' ').trim();
  if (!n || n === 'sem grupo' || n === 'semgrupo') return 'Sem grupo';
  if (n === 'a' || n === 'grupo a') return 'Grupo A';
  if (n === 'b' || n === 'grupo b') return 'Grupo B';
  if (n === 'c' || n === 'grupo c') return 'Grupo C';
  return String(grupo).trim();
}

/** Valor canônico para GRAVAÇÃO na planilha. Mantém o padrão A/B/C. */
function grupoParaGravar(grupo) {
  const r = rotuloGrupo(grupo);
  if (r === 'Grupo A') return 'A';
  if (r === 'Grupo B') return 'B';
  if (r === 'Grupo C') return 'C';
  if (r === 'Sem grupo') return '';
  return r;
}

// ============ ATIVO / INATIVO ============

/**
 * Membro: célula Ativo vazia = INATIVO (mantém o comportamento histórico,
 * espelha o filtro original String(m.Ativo) === 'Sim').
 * Visitante: célula Ativo vazia = ATIVO (coluna nova, cadastros antigos sem preenchimento).
 */
function pessoaAtiva(registro, ehMembro) {
  const bruto = registro.Ativo;
  const vazio = (bruto === '' || bruto === null || bruto === undefined);

  if (vazio) return !ehMembro;

  const n = normalizar(bruto);
  if (n === 'nao' || n === 'n' || n === 'false' || n === '0' || n === 'inativo') {
    return false;
  }

  return true;
}

// ============ BASE (MEMBROS + VISITANTES) ============

function obterBase() {
  const membros = lerAba(ABA_MEMBROS)
    .filter(function (m) { return pessoaAtiva(m, true); })
    .map(function (m) {
      return {
        id: String(m.ID),
        nome: String(m.Nome),
        grupo: rotuloGrupo(m.Grupo),
        classe: String(m.Classe),
        ativo: true
      };
    });

  const visitantes = lerAba(ABA_VISITANTES)
    .filter(function (v) { return pessoaAtiva(v, false); })
    .map(function (v) {
      return {
        id: String(v.ID),
        nome: String(v.Nome),
        classe: String(v.Classe),
        grupo: rotuloGrupo(v.Grupo),
        telefone: String(v.Telefone || ''),
        quemConvidou: String(v.QuemConvidou || ''),
        observacao: String(v.Observacao || ''),
        ativo: true
      };
    });

  return { ok: true, membros: membros, visitantes: visitantes };
}

// ============ EVENTOS ============

function montarEventoID(data, tipo, subtipo) {
  const d = dataISO(data);
  const t = String(tipo || '').toUpperCase().replace(/\s+/g, '_');

  if (t === 'CULTO_ESPECIAL') {
    const s = normalizar(subtipo).replace(/\s+/g, '_');
    return d + '|' + t + '|' + s;
  }

  return d + '|' + t;
}

function listarEventos(dados) {
  const todos = lerAba(ABA_EVENTOS);
  const filtroData = dados.data ? dataISO(dados.data) : null;

  const lista = todos
    .filter(function (ev) { return !filtroData || dataISO(ev.Data) === filtroData; })
    .map(function (ev) {
      return {
        eventoId: String(ev.EventoID),
        data: dataISO(ev.Data),
        tipo: String(ev.Tipo),
        subtipo: String(ev.Subtipo || ''),
        nomeExibicao: String(ev.NomeExibicao || ''),
        encerrado: String(ev.Encerrado) === 'Sim'
      };
    })
    .sort(function (a, b) {
      if (a.data < b.data) return -1;
      if (a.data > b.data) return 1;
      return 0;
    });

  return { ok: true, eventos: lista };
}

function criarEvento(dados) {
  const data = dataISO(dados.data);
  const tipo = String(dados.tipo || '').trim();
  const subtipo = String(dados.subtipo || '').trim();

  if (!data) return { ok: false, erro: 'Data é obrigatória' };
  if (!tipo) return { ok: false, erro: 'Tipo de evento é obrigatório' };
  if (tipo === 'Culto Especial' && !subtipo) {
    return { ok: false, erro: 'Informe qual é o culto especial' };
  }

  const eventoId = montarEventoID(data, tipo, tipo === 'Culto Especial' ? subtipo : '');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const existentes = lerAba(ABA_EVENTOS);
    const achado = existentes.filter(function (ev) {
      return String(ev.EventoID) === eventoId;
    })[0];

    if (achado) {
      return {
        ok: true,
        criado: false,
        evento: {
          eventoId: eventoId,
          data: data,
          tipo: tipo,
          subtipo: String(achado.Subtipo || ''),
          nomeExibicao: String(achado.NomeExibicao || ''),
          encerrado: String(achado.Encerrado) === 'Sim'
        }
      };
    }

    const nomeExibicao = tipo === 'Culto Especial'
      ? 'Culto Especial — ' + subtipo
      : tipo;

    SS.getSheetByName(ABA_EVENTOS).appendRow([
      eventoId,
      data,
      tipo,
      tipo === 'Culto Especial' ? subtipo : '',
      nomeExibicao,
      'Não',
      1
    ]);

    return {
      ok: true,
      criado: true,
      evento: {
        eventoId: eventoId,
        data: data,
        tipo: tipo,
        subtipo: tipo === 'Culto Especial' ? subtipo : '',
        nomeExibicao: nomeExibicao,
        encerrado: false
      }
    };
  } finally {
    lock.releaseLock();
  }
}

// ============ VISITANTES NÃO IDENTIFICADOS (por evento / por classe) ============

function obterAbaVisitantesNI() {
  let aba = SS.getSheetByName(ABA_VISITANTES_NI);
  if (!aba) {
    aba = SS.insertSheet(ABA_VISITANTES_NI);
    aba.appendRow(['EventoID', 'PorClasseJSON', 'Quantidade', 'RegistradoPor', 'Timestamp']);
  }
  return aba;
}

function normalizarPorClasseVNI(porClasse) {
  let src = porClasse;
  if (typeof src === 'string') {
    try {
      src = JSON.parse(src);
    } catch (e) {
      src = {};
    }
  }
  if (!src || typeof src !== 'object') src = {};

  const out = {};
  let quantidade = 0;

  CLASSES.forEach(function (c) {
    const n = Math.max(0, parseInt(src[c], 10) || 0);
    if (n > 0) {
      out[c] = n;
      quantidade += n;
    }
  });

  return { porClasse: out, quantidade: quantidade };
}

function vniFromRow(row) {
  const vazio = { porClasse: {}, quantidade: 0 };
  if (!row) return vazio;

  let json = row.PorClasseJSON;

  if (json && typeof json === 'object') {
    return normalizarPorClasseVNI(json);
  }

  if (json) {
    try {
      return normalizarPorClasseVNI(JSON.parse(String(json)));
    } catch (e) {
      // segue para total legado
    }
  }

  const legado = Math.max(0, parseInt(row.Quantidade, 10) || 0);
  if (legado > 0) {
    return { porClasse: {}, quantidade: legado };
  }
  return vazio;
}

/** Uma leitura da aba VisitantesNI → mapa eventoId → { porClasse, quantidade }. */
function mapaVNIPorEvento() {
  const map = {};
  const aba = SS.getSheetByName(ABA_VISITANTES_NI);
  if (!aba) return map;

  lerAba(ABA_VISITANTES_NI).forEach(function (r) {
    const id = String(r.EventoID || '');
    if (!id) return;
    map[id] = vniFromRow(r);
  });
  return map;
}

function lerVisitantesNIPorEvento(eventoId, mapOpt) {
  const vazio = { porClasse: {}, quantidade: 0 };
  if (!eventoId) return vazio;
  const map = mapOpt || mapaVNIPorEvento();
  return map[String(eventoId)] || vazio;
}

function anexarVNIParaApi(vni) {
  return {
    visitantesNaoIdentificados: vni.quantidade,
    visitantesNaoIdentificadosPorClasse: vni.porClasse
  };
}

function salvarVisitantesNaoIdentificados(dados) {
  const eventoId = String(dados.eventoId || '');
  const registradoPor = String(dados.registradoPor || '');

  if (!eventoId) return { ok: false, erro: 'eventoId é obrigatório' };

  let norm = normalizarPorClasseVNI(dados.porClasse);

  if (!norm.quantidade && dados.quantidade != null) {
    const q = Math.max(0, parseInt(dados.quantidade, 10) || 0);
    if (q > 0 && !Object.keys(norm.porClasse).length) {
      norm = { porClasse: {}, quantidade: q };
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = obterAbaVisitantesNI();
    const col = resolverColunas(aba, [
      'EventoID', 'PorClasseJSON', 'Quantidade', 'RegistradoPor', 'Timestamp'
    ]);

    const valores = aba.getDataRange().getValues();
    const ts = agora();
    const jsonStr = JSON.stringify(norm.porClasse);

    let linhaIdx = -1;
    for (let i = 1; i < valores.length; i++) {
      if (String(valores[i][col.EventoID - 1]) === eventoId) {
        linhaIdx = i + 1;
        break;
      }
    }

    if (linhaIdx > 0) {
      gravarLinha(aba, linhaIdx, col, {
        PorClasseJSON: jsonStr,
        Quantidade: norm.quantidade,
        RegistradoPor: registradoPor,
        Timestamp: ts
      });
    } else {
      const largura = Object.keys(col).map(function (n) { return col[n]; })
        .reduce(function (a, b) { return Math.max(a, b); }, 1);
      const nova = [];
      for (let k = 0; k < largura; k++) nova.push('');
      nova[col.EventoID - 1] = eventoId;
      nova[col.PorClasseJSON - 1] = jsonStr;
      nova[col.Quantidade - 1] = norm.quantidade;
      nova[col.RegistradoPor - 1] = registradoPor;
      nova[col.Timestamp - 1] = ts;
      aba.getRange(Math.max(aba.getLastRow() + 1, 2), 1, 1, largura).setValues([nova]);
    }

    return Object.assign({
      ok: true,
      eventoId: eventoId,
      timestamp: ts
    }, anexarVNIParaApi(norm));
  } finally {
    lock.releaseLock();
  }
}

function aplicarVNIPorClasseRelatorio(porClasse, vni) {
  Object.keys(vni.porClasse).forEach(function (c) {
    if (!porClasse[c]) porClasse[c] = { membros: 0, visitantes: 0 };
    porClasse[c].visitantes += vni.porClasse[c];
  });
}

function somarVisitantesNIMes(eventosMes) {
  const map = mapaVNIPorEvento();
  let total = 0;
  (eventosMes || []).forEach(function (ev) {
    const hit = map[String(ev.EventoID)];
    total += hit ? hit.quantidade : 0;
  });
  return total;
}

function validarMesRelatorio(mes) {
  const bruto = String(mes || '').trim();
  const partes = /^(\d{4})-(\d{1,2})$/.exec(bruto);

  if (!partes) {
    return { ok: false, erro: 'Informe o mês no formato AAAA-MM' };
  }

  const ano = Number(partes[1]);
  const numeroMes = Number(partes[2]);

  if (numeroMes < 1 || numeroMes > 12) {
    return { ok: false, erro: 'Mês inválido: use de 01 a 12' };
  }

  if (ano < 2000 || ano > 2100) {
    return { ok: false, erro: 'Ano fora do intervalo aceito' };
  }

  return {
    ok: true,
    mesNormalizado: partes[1] + '-' + String(numeroMes).padStart(2, '0')
  };
}

/** Só o total VNI do mês (rápido, 1 leitura da aba VisitantesNI). */
function vniMes(dados) {
  const val = validarMesRelatorio(dados.mes);
  if (!val.ok) return val;

  const eventos = lerAba(ABA_EVENTOS).filter(function (ev) {
    return dataISO(ev.Data).substring(0, 7) === val.mesNormalizado;
  });

  return {
    ok: true,
    mes: val.mesNormalizado,
    visitantesNaoIdentificados: somarVisitantesNIMes(eventos)
  };
}

// ============ PRESENÇAS ============

function listarPresencas(dados) {
  const eventoId = String(dados.eventoId || '');
  if (!eventoId) return { ok: false, erro: 'eventoId é obrigatório' };

  const presencas = lerAba(ABA_PRESENCAS)
    .filter(function (p) { return String(p.EventoID) === eventoId; })
    .map(function (p) {
      return {
        pessoaId: String(p.PessoaID),
        tipoPessoa: String(p.TipoPessoa),
        status: String(p.Status),
        timestamp: dataHoraISO(p.Timestamp),
        registradoPor: String(p.RegistradoPor || '')
      };
    });

  const experiencias = lerAba(ABA_EXPERIENCIAS)
    .filter(function (x) { return String(x.EventoID) === eventoId; })
    .map(function (x) {
      return {
        pessoaId: String(x.PessoaID),
        experiencia: String(x.Experiencia || ''),
        timestamp: dataHoraISO(x.Timestamp),
        registradoPor: String(x.RegistradoPor || '')
      };
    });

  const mapVni = mapaVNIPorEvento();
  const vni = lerVisitantesNIPorEvento(eventoId, mapVni);

  return Object.assign(
    { ok: true, presencas: presencas, experiencias: experiencias },
    anexarVNIParaApi(vni)
  );
}

function registrarPresenca(dados) {
  const eventoId = String(dados.eventoId || '');
  const pessoaId = String(dados.pessoaId || '');
  const tipoPessoa = String(dados.tipoPessoa || 'Membro');
  const status = String(dados.status || 'Presente');
  const registradoPor = String(dados.registradoPor || '');

  if (!eventoId) return { ok: false, erro: 'eventoId é obrigatório' };
  if (!pessoaId) return { ok: false, erro: 'pessoaId é obrigatório' };
  if (status !== 'Presente' && status !== 'Ausente') {
    return { ok: false, erro: 'Status inválido' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = SS.getSheetByName(ABA_PRESENCAS);
    const col = resolverColunas(aba, [
      'EventoID', 'PessoaID', 'TipoPessoa', 'Status', 'Timestamp', 'RegistradoPor'
    ]);

    const valores = aba.getDataRange().getValues();
    const ts = agora();

    for (let i = 1; i < valores.length; i++) {
      if (String(valores[i][0]) === eventoId && String(valores[i][1]) === pessoaId) {
        gravarLinha(aba, i + 1, col, {
          Status: status,
          Timestamp: ts,
          RegistradoPor: registradoPor
        });
        return { ok: true, atualizado: true, status: status, timestamp: ts };
      }
    }

    const largura = Math.max(
      Object.keys(col).map(function (n) { return col[n]; }).reduce(function (a, b) {
        return Math.max(a, b);
      }, 1)
    );

    const nova = [];
    for (let k = 0; k < largura; k++) nova.push('');
    nova[col.EventoID - 1] = eventoId;
    nova[col.PessoaID - 1] = pessoaId;
    nova[col.TipoPessoa - 1] = tipoPessoa;
    nova[col.Status - 1] = status;
    nova[col.Timestamp - 1] = ts;
    nova[col.RegistradoPor - 1] = registradoPor;

    aba.getRange(Math.max(aba.getLastRow() + 1, 2), 1, 1, largura).setValues([nova]);

    return { ok: true, atualizado: false, status: status, timestamp: ts };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Salvamento em lote: UMA requisição, UM lock, UMA leitura, UMA escrita.
 * alteracoes = [{ pessoaId, tipoPessoa, status }, ...]
 */
function salvarPresencasLote(dados) {
  const eventoId = String(dados.eventoId || '');
  const registradoPor = String(dados.registradoPor || '');

  let alteracoes = dados.alteracoes || [];
  if (typeof alteracoes === 'string') {
    try {
      alteracoes = JSON.parse(alteracoes);
    } catch (errParse) {
      alteracoes = [];
    }
  }

  if (!eventoId) return { ok: false, erro: 'eventoId é obrigatório' };
  if (!alteracoes.length) return { ok: true, salvos: 0, novas: 0 };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = SS.getSheetByName(ABA_PRESENCAS);
    if (!aba) return { ok: false, erro: 'Aba não encontrada: ' + ABA_PRESENCAS };

    const col = resolverColunas(aba, [
      'EventoID', 'PessoaID', 'TipoPessoa', 'Status', 'Timestamp', 'RegistradoPor'
    ]);

    const largura = Object.keys(col).map(function (n) { return col[n]; })
      .reduce(function (a, b) { return Math.max(a, b); }, 1);

    const valores = aba.getDataRange().getValues();
    const ts = agora();

    const indice = {};
    for (let i = 1; i < valores.length; i++) {
      indice[String(valores[i][0]) + '|' + String(valores[i][1])] = i;
    }

    const rows = valores.map(function (r) {
      const c = r.slice(0, largura);
      while (c.length < largura) c.push('');
      return c;
    });

    if (!rows.length) {
      const cab = [];
      for (let k = 0; k < largura; k++) cab.push('');
      cab[col.EventoID - 1] = 'EventoID';
      cab[col.PessoaID - 1] = 'PessoaID';
      cab[col.TipoPessoa - 1] = 'TipoPessoa';
      cab[col.Status - 1] = 'Status';
      cab[col.Timestamp - 1] = 'Timestamp';
      cab[col.RegistradoPor - 1] = 'RegistradoPor';
      rows.push(cab);
    }

    let salvos = 0;
    let novas = 0;

    for (let j = 0; j < alteracoes.length; j++) {
      const a = alteracoes[j];
      const pessoaId = String(a.pessoaId || '');
      const status = String(a.status || '');

      if (!pessoaId) continue;
      if (status !== 'Presente' && status !== 'Ausente') continue;

      const pos = indice[eventoId + '|' + pessoaId];

      if (pos !== undefined && rows[pos]) {
        rows[pos][col.Status - 1] = status;
        rows[pos][col.Timestamp - 1] = ts;
        rows[pos][col.RegistradoPor - 1] = registradoPor;
      } else {
        const nova = [];
        for (let k = 0; k < largura; k++) nova.push('');
        nova[col.EventoID - 1] = eventoId;
        nova[col.PessoaID - 1] = pessoaId;
        nova[col.TipoPessoa - 1] = String(a.tipoPessoa || 'Membro');
        nova[col.Status - 1] = status;
        nova[col.Timestamp - 1] = ts;
        nova[col.RegistradoPor - 1] = registradoPor;
        rows.push(nova);
        indice[eventoId + '|' + pessoaId] = rows.length - 1;
        novas++;
      }

      salvos++;
    }

    if (!salvos) return { ok: true, salvos: 0, novas: 0 };

    aba.getRange(1, 1, rows.length, largura).setValues(rows);

    return { ok: true, salvos: salvos, novas: novas, timestamp: ts };
  } finally {
    lock.releaseLock();
  }
}

// ============ PESSOAS ============

function proximoIdPessoa(prefixo, registros) {
  let maior = 0;
  registros.forEach(function (r) {
    const m = String(r.ID || '').match(new RegExp('^' + prefixo + '(\\d+)$'));
    if (m) maior = Math.max(maior, parseInt(m[1], 10));
  });
  return prefixo + String(maior + 1).padStart(3, '0');
}

function maiorNumeroId(prefixo, registros) {
  let maior = 0;
  registros.forEach(function (r) {
    const m = String(r.ID || '').match(new RegExp('^' + prefixo + '(\\d+)$'));
    if (m) maior = Math.max(maior, parseInt(m[1], 10));
  });
  return maior;
}

function ehVinculoVisitante(vinculo) {
  return normalizar(vinculo).indexOf('visit') !== -1;
}

function listarPessoas(dados) {
  const visitante = ehVinculoVisitante(dados.vinculo || 'membro');
  const abaNome = visitante ? ABA_VISITANTES : ABA_MEMBROS;
  const registros = lerAba(abaNome);

  const pessoas = registros.map(function (r) {
    return {
      id: String(r.ID || ''),
      nome: String(r.Nome || ''),
      classe: String(r.Classe || ''),
      grupo: rotuloGrupo(r.Grupo),
      telefone: String(r.Telefone || ''),
      quemConvidou: String(r.QuemConvidou || ''),
      observacao: String(r.Observacao || ''),
      eventoId: String(r.EventoID || ''),
      data: dataISO(r.Data || ''),
      ativo: pessoaAtiva(r, !visitante)
    };
  });

  const gruposUsados = {};
  pessoas.forEach(function (p) { gruposUsados[p.grupo] = true; });

  return {
    ok: true,
    vinculo: visitante ? 'visitante' : 'membro',
    pessoas: ordenarPorNome(pessoas),
    classes: CLASSES,
    grupos: Object.keys(gruposUsados).sort()
  };
}

function salvarPessoa(dados) {
  const visitante = ehVinculoVisitante(dados.vinculo || 'membro');
  const abaNome = visitante ? ABA_VISITANTES : ABA_MEMBROS;

  const id = String(dados.id || '').trim();
  const nome = String(dados.nome || '').trim();
  const classe = String(dados.classe || '').trim();
  const telefone = String(dados.telefone || '').trim();
  const quemConvidou = String(dados.quemConvidou || '').trim();
  const observacao = String(dados.observacao || '').trim();

  if (!nome) return { ok: false, erro: 'Nome é obrigatório' };
  if (!classe) return { ok: false, erro: 'Classe é obrigatória' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = SS.getSheetByName(abaNome);
    if (!aba) return { ok: false, erro: 'Aba não encontrada: ' + abaNome };

    const nomesColunas = ['ID', 'Nome', 'Classe', 'Grupo', 'Ativo'];
    if (visitante) {
      nomesColunas.push('Telefone', 'QuemConvidou', 'Observacao');
    }
    const col = resolverColunas(aba, nomesColunas);

    const registros = lerAba(abaNome);
    const alvo = id
      ? registros.filter(function (r) { return String(r.ID) === id; })[0]
      : null;

    if (id && !alvo) {
      return { ok: false, erro: 'Pessoa não encontrada: ' + id };
    }

    const grupoBruto = String(
      dados.grupo === null || dados.grupo === undefined ? '' : dados.grupo
    ).trim();

    const grupo = grupoBruto
      ? grupoParaGravar(grupoBruto)
      : (alvo
          ? grupoParaGravar(alvo.Grupo || '')
          : (visitante ? '' : 'A'));

    if (!id) {
      const duplicado = registros.filter(function (r) {
        return normalizar(r.Nome) === normalizar(nome);
      })[0];

      if (duplicado) {
        return {
          ok: false,
          erro: 'Já existe ' + (visitante ? 'um visitante' : 'um membro') +
                ' com esse nome: ' + String(duplicado.Nome) +
                ' (' + String(duplicado.ID) + ')',
          idDuplicado: String(duplicado.ID)
        };
      }

      const novoId = proximoIdPessoa(visitante ? 'V' : 'M', registros);
      const linha = Math.max(aba.getLastRow() + 1, 2);
      const largura = Math.max(
        aba.getLastColumn(),
        Object.keys(col).map(function (n) { return col[n]; })
          .reduce(function (a, b) { return Math.max(a, b); }, 1)
      );

      const arr = [];
      for (let k = 0; k < largura; k++) arr.push('');

      arr[col.ID - 1] = novoId;
      arr[col.Nome - 1] = nome;
      arr[col.Classe - 1] = classe;
      arr[col.Grupo - 1] = grupo;
      arr[col.Ativo - 1] = 'Sim';

      if (visitante) {
        arr[col.Telefone - 1] = telefone;
        arr[col.QuemConvidou - 1] = quemConvidou;
        arr[col.Observacao - 1] = observacao;
      }

      aba.getRange(linha, 1, 1, largura).setValues([arr]);
      return { ok: true, criado: true, id: novoId };
    }

    const duplicadoEdicao = registros.filter(function (r) {
      return String(r.ID) !== id && normalizar(r.Nome) === normalizar(nome);
    })[0];

    if (duplicadoEdicao) {
      return {
        ok: false,
        erro: 'Já existe outra pessoa com esse nome: ' + String(duplicadoEdicao.Nome) +
              ' (' + String(duplicadoEdicao.ID) + ')',
        idDuplicado: String(duplicadoEdicao.ID)
      };
    }

    const valores = {
      Nome: nome,
      Classe: classe,
      Grupo: grupo
    };

    if (visitante) {
      valores.Telefone = telefone;
      valores.QuemConvidou = quemConvidou;
      valores.Observacao = observacao;
    }

    gravarLinha(aba, alvo._linha, col, valores);

    return { ok: true, criado: false, id: id };
  } finally {
    lock.releaseLock();
  }
}

function alterarAtivo(dados, ativo) {
  const visitante = ehVinculoVisitante(dados.vinculo || 'membro');
  const abaNome = visitante ? ABA_VISITANTES : ABA_MEMBROS;
  const id = String(dados.id || '').trim();

  if (!id) return { ok: false, erro: 'id é obrigatório' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = SS.getSheetByName(abaNome);
    if (!aba) return { ok: false, erro: 'Aba não encontrada: ' + abaNome };

    const col = resolverColunas(aba, ['ID', 'Ativo']);
    const registros = lerAba(abaNome);
    const alvo = registros.filter(function (r) { return String(r.ID) === id; })[0];

    if (!alvo) return { ok: false, erro: 'Pessoa não encontrada: ' + id };

    gravarLinha(aba, alvo._linha, col, { Ativo: ativo ? 'Sim' : 'Não' });

    return {
      ok: true,
      id: id,
      nome: String(alvo.Nome || ''),
      ativo: ativo
    };
  } finally {
    lock.releaseLock();
  }
}

function inativarPessoa(dados) {
  return alterarAtivo(dados, false);
}

function reativarPessoa(dados) {
  return alterarAtivo(dados, true);
}

// ============ VISITANTES (fluxo do evento) ============

function salvarVisitantes(dados) {
  const eventoId = String(dados.eventoId || '');
  const registradoPor = String(dados.registradoPor || '');

  let lista = dados.visitantes || [];
  if (typeof lista === 'string') {
    try {
      lista = JSON.parse(lista);
    } catch (errParse) {
      lista = [];
    }
  }

  if (!eventoId) return { ok: false, erro: 'eventoId é obrigatório' };
  if (!lista.length) return { ok: false, erro: 'Nenhum visitante informado' };

  for (let i = 0; i < lista.length; i++) {
    if (!String(lista[i].nome || '').trim()) {
      return { ok: false, erro: 'Linha ' + (i + 1) + ': nome é obrigatório' };
    }
    if (!String(lista[i].classe || '').trim()) {
      return { ok: false, erro: 'Linha ' + (i + 1) + ': classe é obrigatória' };
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = SS.getSheetByName(ABA_VISITANTES);
    const abaPres = SS.getSheetByName(ABA_PRESENCAS);
    const abaExp = SS.getSheetByName(ABA_EXPERIENCIAS);

    const colVis = resolverColunas(aba, [
      'ID', 'Nome', 'Classe', 'Grupo', 'Telefone', 'QuemConvidou',
      'EventoID', 'Data', 'Observacao', 'RegistradoPor', 'Timestamp', 'Ativo'
    ]);

    const colPres = resolverColunas(abaPres, [
      'EventoID', 'PessoaID', 'TipoPessoa', 'Status', 'Timestamp', 'RegistradoPor'
    ]);

    const larguraVis = Object.keys(colVis).map(function (n) { return colVis[n]; })
      .reduce(function (a, b) { return Math.max(a, b); }, 1);

    const larguraPres = Object.keys(colPres).map(function (n) { return colPres[n]; })
      .reduce(function (a, b) { return Math.max(a, b); }, 1);

    const ts = agora();

    const registrosIniciais = lerAba(ABA_VISITANTES);
    let numeroId = maiorNumeroId('V', registrosIniciais);

    const criados = [];

    lista.forEach(function (v) {
      numeroId++;
      const id = 'V' + String(numeroId).padStart(3, '0');

      const arr = [];
      for (let k = 0; k < larguraVis; k++) arr.push('');

      arr[colVis.ID - 1] = id;
      arr[colVis.Nome - 1] = String(v.nome).trim();
      arr[colVis.Classe - 1] = String(v.classe).trim();
      arr[colVis.Grupo - 1] = grupoParaGravar(v.grupo || 'Sem grupo');
      arr[colVis.Telefone - 1] = String(v.telefone || '').trim();
      arr[colVis.QuemConvidou - 1] = String(v.quemConvidou || '').trim();
      arr[colVis.EventoID - 1] = eventoId;
      arr[colVis.Data - 1] = dataISO(eventoId.split('|')[0]);
      arr[colVis.Observacao - 1] = String(v.observacao || '').trim();
      arr[colVis.RegistradoPor - 1] = registradoPor;
      arr[colVis.Timestamp - 1] = ts;
      arr[colVis.Ativo - 1] = 'Sim';

      aba.getRange(Math.max(aba.getLastRow() + 1, 2), 1, 1, larguraVis).setValues([arr]);

      const arrPres = [];
      for (let k = 0; k < larguraPres; k++) arrPres.push('');
      arrPres[colPres.EventoID - 1] = eventoId;
      arrPres[colPres.PessoaID - 1] = id;
      arrPres[colPres.TipoPessoa - 1] = 'Visitante';
      arrPres[colPres.Status - 1] = 'Presente';
      arrPres[colPres.Timestamp - 1] = ts;
      arrPres[colPres.RegistradoPor - 1] = registradoPor;

      abaPres.getRange(Math.max(abaPres.getLastRow() + 1, 2), 1, 1, larguraPres)
        .setValues([arrPres]);

      if (String(v.experiencia || '').trim()) {
        abaExp.appendRow([
          eventoId,
          id,
          String(v.experiencia).trim(),
          ts,
          registradoPor
        ]);
      }

      criados.push({ id: id, nome: String(v.nome).trim() });
    });

    return { ok: true, criados: criados };
  } finally {
    lock.releaseLock();
  }
}

function editarVisitante(dados) {
  if (dados.visitante && typeof dados.visitante === 'object') {
    dados = Object.assign({}, dados, dados.visitante);
  }
  const id = String(dados.id || '').trim();
  const registradoPor = String(dados.registradoPor || '');

  if (!id) return { ok: false, erro: 'id é obrigatório' };
  if (!String(dados.nome || '').trim()) return { ok: false, erro: 'Nome é obrigatório' };
  if (!String(dados.classe || '').trim()) return { ok: false, erro: 'Classe é obrigatória' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = SS.getSheetByName(ABA_VISITANTES);

    const col = resolverColunas(aba, [
      'ID', 'Nome', 'Classe', 'Grupo', 'Telefone',
      'QuemConvidou', 'Observacao', 'RegistradoPor'
    ]);

    const registros = lerAba(ABA_VISITANTES);
    const alvo = registros.filter(function (r) { return String(r.ID) === id; })[0];

    if (!alvo) return { ok: false, erro: 'Visitante não encontrado: ' + id };

    gravarLinha(aba, alvo._linha, col, {
      Nome: String(dados.nome).trim(),
      Classe: String(dados.classe).trim(),
      Grupo: grupoParaGravar(dados.grupo || alvo.Grupo || 'Sem grupo'),
      Telefone: String(dados.telefone || '').trim(),
      QuemConvidou: String(dados.quemConvidou || '').trim(),
      Observacao: String(dados.observacao || '').trim(),
      RegistradoPor: registradoPor
    });

    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

// ============ EXPERIÊNCIAS ============

function salvarExperiencia(dados) {
  const eventoId = String(dados.eventoId || '');
  const pessoaId = String(dados.pessoaId || '');
  const texto = String(dados.experiencia || '');
  const registradoPor = String(dados.registradoPor || '');

  if (!eventoId) return { ok: false, erro: 'eventoId é obrigatório' };
  if (!pessoaId) return { ok: false, erro: 'pessoaId é obrigatório' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = SS.getSheetByName(ABA_EXPERIENCIAS);
    const valores = aba.getDataRange().getValues();
    const ts = agora();

    for (let i = 1; i < valores.length; i++) {
      if (String(valores[i][0]) === eventoId && String(valores[i][1]) === pessoaId) {
        if (!texto.trim()) {
          aba.deleteRow(i + 1);
          return { ok: true, removida: true };
        }
        aba.getRange(i + 1, 3, 1, 3).setValues([[texto, ts, registradoPor]]);
        return { ok: true, atualizada: true, timestamp: ts };
      }
    }

    if (!texto.trim()) return { ok: true, removida: false };

    aba.appendRow([eventoId, pessoaId, texto, ts, registradoPor]);
    return { ok: true, criada: true, timestamp: ts };
  } finally {
    lock.releaseLock();
  }
}

// ============ RELATÓRIOS ============

function relatorioDia(dados) {
  const eventoId = String(dados.eventoId || '');
  if (!eventoId) return { ok: false, erro: 'eventoId é obrigatório' };

  const base = obterBase();
  const pres = listarPresencas({ eventoId: eventoId });

  const ev = lerAba(ABA_EVENTOS).filter(function (x) {
    return String(x.EventoID) === eventoId;
  })[0] || {};

  const mapa = {};
  pres.presencas.forEach(function (p) {
    if (p.status === 'Presente') mapa[p.pessoaId] = p;
  });

  const pessoas = [];

  base.membros.forEach(function (m) {
    pessoas.push({
      id: m.id,
      nome: m.nome,
      grupo: m.grupo,
      classe: m.classe,
      tipo: 'Membro',
      presente: !!mapa[m.id],
      registradoPor: mapa[m.id] ? mapa[m.id].registradoPor : '',
      timestamp: mapa[m.id] ? mapa[m.id].timestamp : ''
    });
  });

  base.visitantes.forEach(function (v) {
    pessoas.push({
      id: v.id,
      nome: v.nome,
      grupo: v.grupo,
      classe: v.classe,
      tipo: 'Visitante',
      presente: !!mapa[v.id],
      registradoPor: mapa[v.id] ? mapa[v.id].registradoPor : '',
      timestamp: mapa[v.id] ? mapa[v.id].timestamp : ''
    });
  });

  const porClasse = {};
  const porGrupo = {};

  pessoas.forEach(function (p) {
    if (!p.presente) return;

    if (!porClasse[p.classe]) porClasse[p.classe] = { membros: 0, visitantes: 0 };
    if (p.tipo === 'Membro') porClasse[p.classe].membros++;
    else porClasse[p.classe].visitantes++;

    if (!porGrupo[p.grupo]) porGrupo[p.grupo] = { membros: 0, visitantes: 0 };
    if (p.tipo === 'Membro') porGrupo[p.grupo].membros++;
    else porGrupo[p.grupo].visitantes++;
  });

  const vni = lerVisitantesNIPorEvento(eventoId);
  aplicarVNIPorClasseRelatorio(porClasse, vni);

  const totalPresentesNomeados = pessoas.filter(function (p) { return p.presente; }).length;

  const operadores = {};
  pres.presencas.forEach(function (p) {
    if (p.status === 'Presente' && p.registradoPor) operadores[p.registradoPor] = true;
  });

  const porId = {};
  pessoas.forEach(function (p) { porId[p.id] = p; });

  const experiencias = lerAba(ABA_EXPERIENCIAS)
    .filter(function (x) { return String(x.EventoID) === eventoId; })
    .map(function (x) {
      const id = String(x.PessoaID);
      const texto = String(x.Experiencia || '').trim();
      const p = porId[id];
      if (!texto || !p) return null;
      return {
        pessoaId: id,
        nome: p.nome,
        classe: p.classe,
        grupo: p.grupo,
        tipo: p.tipo,
        presente: p.presente,
        experiencia: texto,
        registradoPor: String(x.RegistradoPor || ''),
        timestamp: dataHoraISO(x.Timestamp)
      };
    })
    .filter(function (x) { return !!x; })
    .sort(function (a, b) {
      return normalizar(a.nome).localeCompare(normalizar(b.nome), 'pt-BR');
    });

  return Object.assign({
    ok: true,
    eventoId: eventoId,
    evento: {
      eventoId: eventoId,
      data: dataISO(ev.Data || ''),
      tipo: String(ev.Tipo || ''),
      subtipo: String(ev.Subtipo || ''),
      nomeExibicao: String(ev.NomeExibicao || ''),
      encerrado: String(ev.Encerrado) === 'Sim'
    },
    operadores: Object.keys(operadores),
    totalPresentes: totalPresentesNomeados + vni.quantidade,
    totalPessoas: pessoas.length,
    porClasse: porClasse,
    porGrupo: porGrupo,
    pessoas: pessoas,
    experiencias: experiencias
  }, anexarVNIParaApi(vni));
}

function relatorioMes(dados) {
  const val = validarMesRelatorio(dados.mes);
  if (!val.ok) return val;

  const mesNormalizado = val.mesNormalizado;

  const eventos = lerAba(ABA_EVENTOS).filter(function (ev) {
    return dataISO(ev.Data).substring(0, 7) === mesNormalizado;
  });

  const idsEventos = {};
  eventos.forEach(function (ev) { idsEventos[String(ev.EventoID)] = true; });

  const presencas = lerAba(ABA_PRESENCAS).filter(function (p) {
    return idsEventos[String(p.EventoID)] && String(p.Status) === 'Presente';
  });

  const base = obterBase();
  const contagem = {};

  presencas.forEach(function (p) {
    const id = String(p.PessoaID);
    contagem[id] = (contagem[id] || 0) + 1;
  });

  const totalEventos = eventos.length;
  const pessoas = [];

  base.membros.forEach(function (m) {
    pessoas.push({
      id: m.id,
      nome: m.nome,
      grupo: m.grupo,
      classe: m.classe,
      tipo: 'Membro',
      presencas: contagem[m.id] || 0,
      percentual: totalEventos
        ? Math.round(((contagem[m.id] || 0) / totalEventos) * 1000) / 10
        : 0
    });
  });

  base.visitantes.forEach(function (v) {
    pessoas.push({
      id: v.id,
      nome: v.nome,
      grupo: v.grupo,
      classe: v.classe,
      tipo: 'Visitante',
      presencas: contagem[v.id] || 0,
      percentual: totalEventos
        ? Math.round(((contagem[v.id] || 0) / totalEventos) * 1000) / 10
        : 0
    });
  });

  ordenarPorNome(pessoas);

  const porGrupo = {};
  pessoas.forEach(function (p) {
    if (!porGrupo[p.grupo]) porGrupo[p.grupo] = { pessoas: 0, presencas: 0 };
    porGrupo[p.grupo].pessoas++;
    porGrupo[p.grupo].presencas += p.presencas;
  });

  const visitantesNaoIdentificados = somarVisitantesNIMes(eventos);

  return {
    ok: true,
    mes: mesNormalizado,
    totalEventos: totalEventos,
    totalPresencas: presencas.length,
    visitantesNaoIdentificados: visitantesNaoIdentificados,
    eventos: eventos.map(function (ev) {
      return {
        eventoId: String(ev.EventoID),
        data: dataISO(ev.Data),
        nomeExibicao: String(ev.NomeExibicao || '')
      };
    }),
    pessoas: pessoas,
    porGrupo: porGrupo
  };
}

// ============ DIAGNÓSTICO ============

function testeDiagnostico() {
  const obrigatorias = [
    'doGet', 'doPost', 'rotear', 'resposta',
    'lerAba', 'normalizar', 'chaveColuna', 'dataISO', 'agora', 'dataHoraISO', 'ordenarPorNome',
    'resolverColunas', 'gravarLinha', 'rotuloGrupo', 'grupoParaGravar',
    'pessoaAtiva', 'obterBase',
    'montarEventoID', 'listarEventos', 'criarEvento',
    'listarPresencas', 'registrarPresenca', 'salvarPresencasLote',
    'obterAbaVisitantesNI', 'normalizarPorClasseVNI', 'lerVisitantesNIPorEvento',
    'salvarVisitantesNaoIdentificados', 'aplicarVNIPorClasseRelatorio',
    'proximoIdPessoa', 'maiorNumeroId', 'ehVinculoVisitante',
    'listarPessoas', 'salvarPessoa', 'alterarAtivo',
    'inativarPessoa', 'reativarPessoa',
    'salvarVisitantes', 'editarVisitante', 'salvarExperiencia',
    'relatorioDia', 'relatorioMes', 'vniMes', 'validarMesRelatorio', 'mapaVNIPorEvento'
  ];

  const existentes = {
    doGet: typeof doGet,
    doPost: typeof doPost,
    rotear: typeof rotear,
    resposta: typeof resposta,
    lerAba: typeof lerAba,
    normalizar: typeof normalizar,
    chaveColuna: typeof chaveColuna,
    dataISO: typeof dataISO,
    agora: typeof agora,
    dataHoraISO: typeof dataHoraISO,
    ordenarPorNome: typeof ordenarPorNome,
    resolverColunas: typeof resolverColunas,
    gravarLinha: typeof gravarLinha,
    rotuloGrupo: typeof rotuloGrupo,
    grupoParaGravar: typeof grupoParaGravar,
    pessoaAtiva: typeof pessoaAtiva,
    obterBase: typeof obterBase,
    montarEventoID: typeof montarEventoID,
    listarEventos: typeof listarEventos,
    criarEvento: typeof criarEvento,
    listarPresencas: typeof listarPresencas,
    registrarPresenca: typeof registrarPresenca,
    salvarPresencasLote: typeof salvarPresencasLote,
    obterAbaVisitantesNI: typeof obterAbaVisitantesNI,
    normalizarPorClasseVNI: typeof normalizarPorClasseVNI,
    lerVisitantesNIPorEvento: typeof lerVisitantesNIPorEvento,
    salvarVisitantesNaoIdentificados: typeof salvarVisitantesNaoIdentificados,
    aplicarVNIPorClasseRelatorio: typeof aplicarVNIPorClasseRelatorio,
    proximoIdPessoa: typeof proximoIdPessoa,
    maiorNumeroId: typeof maiorNumeroId,
    ehVinculoVisitante: typeof ehVinculoVisitante,
    listarPessoas: typeof listarPessoas,
    salvarPessoa: typeof salvarPessoa,
    alterarAtivo: typeof alterarAtivo,
    inativarPessoa: typeof inativarPessoa,
    reativarPessoa: typeof reativarPessoa,
    salvarVisitantes: typeof salvarVisitantes,
    editarVisitante: typeof editarVisitante,
    salvarExperiencia: typeof salvarExperiencia,
    relatorioDia: typeof relatorioDia,
    relatorioMes: typeof relatorioMes
  };

  const faltando = obrigatorias.filter(function (nome) {
    return existentes[nome] !== 'function';
  });

  Logger.log(faltando.length
    ? 'FALTANDO: ' + faltando.join(', ')
    : 'OK — todas as ' + obrigatorias.length + ' funções presentes');

  if (!SS) {
    Logger.log('AVISO: SS não resolvido.');
  } else {
    const abas = SS.getSheets().map(function (a) { return a.getName(); });
    Logger.log('Abas encontradas: ' + abas.join(', '));
    [ABA_MEMBROS, ABA_VISITANTES, ABA_EVENTOS, ABA_PRESENCAS, ABA_EXPERIENCIAS, ABA_VISITANTES_NI]
      .forEach(function (n) {
        if (abas.indexOf(n) === -1) Logger.log('ABAIXO: aba ausente -> ' + n);
      });
  }
}