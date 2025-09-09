/**
 * @file Module_REGRAS_NEGOCIO.js
 * @version 3.2-ArquiteturaIdeal-FuncionalidadeEstendida
 * @description Motor de regras de negócio com compilação "preguiçosa" e habilidades de negócio extensíveis.
 * - Adicionada a ação 'criar_pv_de_operacao_n' para automação de PRODUTOS_VINCULADOS.
 */
const Module_REGRAS_NEGOCIO = (function() {

  let _regrasCompiladas = null;
  let _regrasForamCompiladas = false;

  /**
   * Mapeamento declarativo das ações das regras para as actions do dispatcher.
   * Contém as "habilidades" do motor de regras.
   */
  const _actionFactory = {
    /**
     * Gera actions para aplicar um estado de erro e uma nota na célula.
     */
    bloquear: (regra, ctx, rowValues) => [
      { tipo: 'applyState', linha: ctx.row, coluna: ctx.col, estado: 'erro' },
      { tipo: 'setNote', linha: ctx.row, coluna: ctx.col, valor: regra.parametros.mensagem }
    ],
    /**
     * Gera uma action para adicionar uma nota de alerta na célula.
     */
    alertar: (regra, ctx, rowValues) => [
      { tipo: 'setNote', linha: ctx.row, coluna: ctx.col, valor: regra.parametros.mensagem }
    ],
    /**
     * NOVA HABILIDADE: Cria linhas em PRODUTOS_VINCULADOS a partir da edição da coluna N em OPERACOES.
     */
criar_linhas_relacionadas: (regra, ctx, rowValues) => {
    const params = regra.parametros;
    if (!params || !params.alvoAba || !params.mapeamentoValores) {
        console.warn(`[REGRAS] Ação 'criar_linhas_relacionadas' pulada: parâmetros inválidos na regra '${regra.id}'.`);
        return [];
    }

    const configOrigem = CONFIG.SHEETS[ctx.sheetName].colunas;
    const actions = [];

    // 1. Obter os valores múltiplos da coluna de origem (ex: "PROD-001;PROD-002")
    const nomeColunaMultipla = params.colunaOrigemValorMultiplo;
    const indiceColunaMultipla = configOrigem[nomeColunaMultipla] - 1;
    const valoresDesejados = String(rowValues[indiceColunaMultipla] || '')
  .split(/\s*[;,|]\s*/).map(s => s.trim()).filter(Boolean)
        .map(p => p.trim())
        .filter(Boolean);

    if (valoresDesejados.length === 0) return [];

    // 2. Lógica de verificação de duplicatas (permanece a mesma)
    const pvSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(params.alvoAba);
    const pvData = pvSheet.getDataRange().getValues();
    const configAlvo = CONFIG.SHEETS[params.alvoAba].colunas;
    const guardColunaAlvoIdx = configAlvo[params.guard.colunas[1]] - 1; // PRODUTO_ID_FK
    const guardOperacaoAlvoIdx = configAlvo[params.guard.colunas[0]] - 1; // OPERACAO_ID_FK
    const idOperacaoOrigem = rowValues[configOrigem[params.guard.valores[0]] - 1];
    
    const produtosExistentes = new Set();
    pvData.forEach(linha => {
        if (String(linha[guardOperacaoAlvoIdx]).trim() === String(idOperacaoOrigem).trim()) {
            produtosExistentes.add(String(linha[guardColunaAlvoIdx]).trim());
        }
    });

    // 3. Gerar ações dinamicamente com base no mapeamento
    valoresDesejados.forEach(valorIterado => {
        if (!produtosExistentes.has(valorIterado)) {
            const valoresParaNovaLinha = {};
            // Mapeia os valores da origem para o destino
            for (const [colDestino, colOrigem] of Object.entries(params.mapeamentoValores)) {
                if (colOrigem === "%%valor_iterado%%") {
                    valoresParaNovaLinha[colDestino] = valorIterado;
                } else {
                    const indiceOrigem = configOrigem[colOrigem] - 1;
                    valoresParaNovaLinha[colDestino] = rowValues[indiceOrigem];
                }
            }

            const valoresGuard = params.guard.valores.map(v => 
                v === "%%valor_iterado%%" ? valorIterado : rowValues[configOrigem[v] - 1]
            );

            actions.push({
                tipo: 'appendRow',
                alvoAba: params.alvoAba,
                valores: valoresParaNovaLinha,
                guard: {
                    colunas: params.guard.colunas,
                    valores: valoresGuard
                }
            });
        }
    });

    console.log(`[REGRAS] Ação '${regra.id}' gerou ${actions.length} actions.`);
    return actions;
}
  };

  /**
   * Avalia uma string de condição de forma segura contra um contexto de dados.
   */
  const _avaliarCondicao = (condicaoString, contexto) => {
    if (!condicaoString) return true;
    try {
      const condicoes = condicaoString.split('&&').map(c => c.trim());
      for (const cond of condicoes) {
        const match = cond.match(/^(\w+)\s*([><=!]+)\s*(.*)$/);
        if (!match) throw new Error(`Sintaxe inválida: ${cond}`);
        
        const [, campo, operador, valorEsperadoStr] = match;
        const valorAtual = contexto[campo];
        const valorEsperado = valorEsperadoStr.replace(/['"]/g, '');

        let resultado = false;
        switch (operador) {
          case '>': resultado = parseFloat(valorAtual) > parseFloat(valorEsperado); break;
          case '<': resultado = parseFloat(valorAtual) < parseFloat(valorEsperado); break;
          case '>=': resultado = parseFloat(valorAtual) >= parseFloat(valorEsperado); break;
          case '<=': resultado = parseFloat(valorAtual) <= parseFloat(valorEsperado); break;
          case '==': resultado = String(valorAtual || '') == valorEsperado; break;
          case '!=': resultado = String(valorAtual || '') != valorEsperado; break;
          default: throw new Error(`Operador não suportado: ${operador}`);
        }
        if (!resultado) return false;
      }
      return true;
    } catch (e) {
      console.error(`[REGRAS v3.2] Erro ao avaliar condição "${condicaoString}": ${e.message}`);
      return false;
    }
  };

  /**
   * Processa as regras do `regrasConfig.js` uma única vez e as organiza em um Map.
   */
  const _compilarRegras = () => {
    console.log('[REGRAS v3.2] Compilando regras a partir de regrasConfig.js...');
    _regrasCompiladas = new Map();

    if (typeof REGRAS_DE_NEGOCIO === 'undefined' || !Array.isArray(REGRAS_DE_NEGOCIO)) {
      console.warn('[REGRAS v3.2] Arquivo `regrasConfig.js` não encontrado ou inválido.');
      return;
    }
    
    const regrasAtivas = REGRAS_DE_NEGOCIO.filter(r => r.status === 'ATIVO');
    regrasAtivas.sort((a, b) => (a.prioridade || 99) - (b.prioridade || 99));

    for (const regra of regrasAtivas) {
      if (!_regrasCompiladas.has(regra.abaAlvo)) {
        _regrasCompiladas.set(regra.abaAlvo, []);
      }
      _regrasCompiladas.get(regra.abaAlvo).push(regra);
    }
    _regrasForamCompiladas = true;
    console.log(`[REGRAS v3.2] ${regrasAtivas.length} regras compiladas com sucesso.`);
  };

  /**
   * Handler principal, otimizado para performance.
   */
  const handler = (ctx, options, rowValues) => {
    if (!_regrasForamCompiladas) {
      _compilarRegras();
    }

    const regrasParaAba = _regrasCompiladas.get(ctx.sheetName);
    if (!regrasParaAba || regrasParaAba.length === 0) {
      return { success: true, actions: [] };
    }

    const configAba = CONFIG.SHEETS[ctx.sheetName];
    const colunasMap = configAba.colunas;
    let actions = [];
    
    const contexto = {};
    for (const [nome, idx] of Object.entries(colunasMap)) {
      contexto[nome] = rowValues[idx - 1];
    }
    
    for (const regra of regrasParaAba) {
      const colunaEditadaNome = Object.keys(colunasMap).find(key => colunasMap[key] === ctx.col);
      if (!regra.colunasAlvo || !regra.colunasAlvo.includes(colunaEditadaNome)) {
        continue;
      }
      
      if (_avaliarCondicao(regra.condicao, contexto)) {
        const actionGenerator = _actionFactory[regra.acao.toLowerCase()];
        if (actionGenerator) {
          const novasActions = actionGenerator(regra, ctx, rowValues);
          actions = actions.concat(novasActions);
          if (actions.length > 0) {
             break; 
          }
        }
      }
    }
    return { success: true, actions };
  };

  return {
    handler,
    info: () => ({ nome: 'Module_REGRAS_NEGOCIO', versao: '3.2-ArquiteturaIdeal-FuncionalidadeEstendida' })
  };
})();

