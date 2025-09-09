
// =================================================================================================
// MODULE_VISOES — Config-Driven, com delta+batch e logs sob flag
// UI centralizada: mostra/oculta colunas. Sem telemetria. Sem sidebar. Sem indicador!
// Compatível com o wrapper global aplicarVisaoDoHtml() presente no projeto.
// =================================================================================================

var Module_VISOES = (function () {
  // ----------------------------
  // Config/flags
  // ----------------------------
  var DEBUG = !!(typeof CONFIG !== 'undefined' && CONFIG && CONFIG.VISOES && CONFIG.VISOES.debug);

  function dlog() { if (DEBUG) try { console.log.apply(console, arguments); } catch (e) {} }
  function wlog() { try { console.warn.apply(console, arguments); } catch (e) {} }
  function elog() { try { console.error.apply(console, arguments); } catch (e) {} }

  // ----------------------------
  // Cache leve (sem telemetria)
  // ----------------------------
  var _cache = {
    visaoAtiva: new Map(),        // nomeAba -> nomeVisao (string)
    ultimaAlternancia: new Map()  // nomeAba -> Date
  };

  // ----------------------------
  // Acesso à configuração
  // ----------------------------
  function obterCfgAba(nomeAba) {
    if (!CONFIG || !CONFIG.SHEETS || !CONFIG.SHEETS[nomeAba]) {
      throw new Error('CONFIG.SHEETS[' + nomeAba + '] não encontrado');
    }
    return CONFIG.SHEETS[nomeAba];
  }
  function obterHandlerVisoes(nomeAba) {
    var cfg = obterCfgAba(nomeAba);
    if (!cfg.handlers || !Array.isArray(cfg.handlers)) {
      throw new Error('handlers ausentes em ' + nomeAba);
    }
    var encontrados = cfg.handlers.filter(function (h) { return h && (h.modulo === 'Module_VISOES' || h.nome === 'visoes'); });
    if (encontrados.length === 0) throw new Error('Handler de visões não encontrado em ' + nomeAba);
    if (encontrados.length > 1) throw new Error('Mais de um handler de visões em ' + nomeAba + ' (corrigir CONFIG)');
    return encontrados[0];
  }
  function obterMapaVisoes(nomeAba) {
    var h = obterHandlerVisoes(nomeAba);
    if (!h.options || !h.options.visoes) throw new Error('options.visoes ausente em ' + nomeAba);
    return h.options.visoes;
  }

  // ----------------------------
  // Utilitários de coluna
  // ----------------------------
  function letraParaNumero(v) { return Module_UTILS.letraParaIndice(v); }
  function normalizarListaColunas(list) {
    if (!list || list === 'TODAS') return 'TODAS';
    var out = [];
    for (var i = 0; i < list.length; i++) {
      var it = list[i];
      if (typeof it === 'number') {
        if (it > 0) out.push(it);
      } else if (typeof it === 'string') {
        out.push(letraParaNumero(it));
      }
    }
    // unique + sort asc
    var uniq = {};
    var arr = [];
    for (var j = 0; j < out.length; j++) { var n = out[j]; if (!uniq[n]) { uniq[n] = true; arr.push(n); } }
    arr.sort(function (a, b) { return a - b; });
    return arr;
  }
  function isHidden(sheet, col) {
    try { return !!sheet.isColumnHiddenByUser(col); } catch (e) { return false; }
  }
  function buildRangesToToggle(max, desiredSet, sheet) {
    // desiredSet: object col->true (manter visível)
    // devolve { show:[{start,count}], hide:[{start,count}] } por delta
    var show = [], hide = [];
    var curType = null; // 'show' | 'hide' | null
    var runStart = 0;

    function flush(at, type) {
      if (!type || runStart === 0) return;
      var count = at - runStart;
      if (count <= 0) return;
      if (type === 'show') show.push({ start: runStart, count: count });
      else hide.push({ start: runStart, count: count });
    }

    for (var c = 1; c <= max; c++) {
      var shouldBeVisible = desiredSet ? !!desiredSet[c] : true; // se null → todas visíveis
      var currentlyHidden = isHidden(sheet, c);

      var needed; // 'show' | 'hide' | null
      if (shouldBeVisible && currentlyHidden) needed = 'show';
      else if (!shouldBeVisible && !currentlyHidden) needed = 'hide';
      else needed = null;

      if (needed !== curType) {
        // encerra bloco anterior
        flush(c, curType);
        // inicia novo bloco se necessário
        curType = needed;
        runStart = needed ? c : 0;
      }
    }
    // final
    flush(max + 1, curType);
    return { show: show, hide: hide };
  }



  // ----------------------------
  // Núcleo — aplicarVisao (delta+batch)
  // ----------------------------
  function aplicarVisao(nomeAba, nomeVisao) {
    try {
      if (!nomeAba || !nomeVisao) throw new Error('Parâmetros inválidos');
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName(nomeAba);
      if (!sheet) throw new Error('Aba não encontrada: ' + nomeAba);

      var mapa = obterMapaVisoes(nomeAba);
      var key = String(nomeVisao).trim().toUpperCase();
      var cfgVisao = mapa[key];
      if (!cfgVisao) throw new Error('Visão "' + key + '" não definida em ' + nomeAba);

      var max = sheet.getMaxColumns();
      var lista = cfgVisao.colunasVisiveis;
      var desired = normalizarListaColunas(lista); // 'TODAS' ou array ordenado
      var desiredSet = null;
      if (desired !== 'TODAS') {
        desiredSet = {};
        for (var i = 0; i < desired.length; i++) desiredSet[desired[i]] = true;
      }

      // Delta + batch (sem showColumns global)
      var ranges = buildRangesToToggle(max, desiredSet, sheet);
      dlog('Δ ranges', JSON.stringify(ranges));

      // Executa alterações em blocos
      if (ranges.show.length) {
        for (var s = 0; s < ranges.show.length; s++) {
          var sh = ranges.show[s];
          try { sheet.showColumns(sh.start, sh.count); } catch (e1) { wlog('showColumns falhou: ' + e1.message); }
        }
      }
      if (ranges.hide.length) {
        for (var h = 0; h < ranges.hide.length; h++) {
          var hd = ranges.hide[h];
          try { sheet.hideColumns(hd.start, hd.count); } catch (e2) { wlog('hideColumns falhou: ' + e2.message); }
        }
      }

      
            // Indicador REMOVIDO por decisão F1.2/F1.3 (sem banner)

      // Atualiza cache
      _cache.visaoAtiva.set(nomeAba, key);
      _cache.ultimaAlternancia.set(nomeAba, new Date());

      dlog('✅ [VISOES] Aplicada visão "%s" em %s.', key, nomeAba);
      return true;
    } catch (e) {
      elog('❌ [VISOES] ' + e.message);
      // sem cross-calls de UI; apenas log
      return false;
    }
  }

  // ----------------------------
  // Handler (Config-Driven) — não retorna ações de dados
  // ----------------------------
  function handler(ctx) {
    try {
      var nomeAba = (ctx && ctx.sheetName) ? ctx.sheetName : '';
      var preferida = _cache.visaoAtiva.get(nomeAba) || 'COMPLETO';
      if (nomeAba) aplicarVisao(nomeAba, preferida);
      return { actions: [] };
    } catch (e) {
      wlog('handler VISOES falhou: ' + e.message);
      return { actions: [] };
    }
  }

  // ----------------------------
  // Globais (UI-only; não “driblam” dados)
  // ----------------------------
  function criarFuncaoGlobalAplicar(nomeAba, nomeVisao) {
    return function () {
      try {
        // UI-only: não altera dados; respeita contrato do projeto
        return aplicarVisao(nomeAba, nomeVisao);
      } catch (e) {
        elog('Global aplicarVisao falhou: ' + e.message);
        return false;
      }
    };
  }
  function registrarGlobais() {
    try {
      var g = (typeof globalThis !== 'undefined') ? globalThis : this;
      g.aplicarVisaoOperacional = criarFuncaoGlobalAplicar('OPERACOES', 'OPERACIONAL');
      g.aplicarVisaoCompleto    = criarFuncaoGlobalAplicar('OPERACOES', 'COMPLETO');
          // ABA ATIVA (usa o wrapper aplicarVisaoDoHtml)
         g.aplicarVisaoOperacional_Ativa = function(){ return aplicarVisaoDoHtml('OPERACIONAL'); };
          g.aplicarVisaoCompleto_Ativa    = function(){ return aplicarVisaoDoHtml('COMPLETO'); };
         // Atalhos fixos para PRODUTOS_VINCULADOS (opcional)
         g.aplicarVisaoOperacional_PV = criarFuncaoGlobalAplicar('PRODUTOS_VINCULADOS','OPERACIONAL');
         g.aplicarVisaoCompleto_PV    = criarFuncaoGlobalAplicar('PRODUTOS_VINCULADOS','COMPLETO');
      dlog('🌐 Globais registradas (UI-only)');
      return true;
    } catch (e) {
      wlog('Falha ao registrar globais: ' + e.message);
      return false;
    }
  }

  // ----------------------------
  // Compatibilidade com HTML (wrapper externo chama isto)
  // ----------------------------
  function aplicarVisaoDoHtml(visaoSelecionada) {
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getActiveSheet();
      var nomeAba = sheet ? sheet.getName() : '';
      var visao = visaoSelecionada ? String(visaoSelecionada).trim().toUpperCase() : '';
      if (!nomeAba || !visao) throw new Error('Parâmetros inválidos para aplicarVisaoDoHtml');
      return aplicarVisao(nomeAba, visao);
    } catch (e) {
      elog('❌ aplicarVisaoDoHtml: ' + e.message);
      return false;
    }
  }

  // ----------------------------
  // API pública
  // ----------------------------
  return {
    handler: handler,
    aplicarVisao: aplicarVisao,
    aplicarVisaoDoHtml: aplicarVisaoDoHtml, // mantém compatibilidade com wrapper global
    // atalhos globais (UI-only)
    recriarFuncoesGlobais: registrarGlobais
  };
})();

// Auto-init leve (opcional)
(function () {
  try {
    if (typeof globalThis !== 'undefined' && !globalThis.Module_VISOES) {
      globalThis.Module_VISOES = Module_VISOES;
    }
    Module_VISOES.recriarFuncoesGlobais();
  } catch (e) {
    // ambiente de testes
  }
})();
