/**
 * @fileoverview regrasConfig.js - Configuração de Regras de Negócio
 * @version 2.3.0
 * @description Adicionada regra para criação automática de Produtos Vinculados.
 * @compatibility Module_REGRAS_NEGOCIO v3.2+, onEditv2.js v5.1+
 */

const REGRAS_DE_NEGOCIO = [
  {
    id: "OPER_N_PARA_PV_001",
    nomeRegra: "Criar Produtos Vinculados a partir da Coluna N",
    status: "ATIVO",
    abaAlvo: "OPERACOES",
    colunasAlvo: ["PRODUTOS_VISUAL"],
    condicao: "",
    // A ação agora é genérica. Toda a especificidade está nos parâmetros.
    acao: "criar_linhas_relacionadas", 
    parametros: {
      // Qual aba receberá as novas linhas?
      alvoAba: "PRODUTOS_VINCULADOS",

      // Qual coluna na aba de origem contém os valores múltiplos (separados por ';')?
      colunaOrigemValorMultiplo: "PRODUTOS_VISUAL",

      // Como mapear as colunas da linha de ORIGEM para a linha de DESTINO?
      // Formato: "NOME_COLUNA_DESTINO": "NOME_COLUNA_ORIGEM"
      mapeamentoValores: {
        "OPERACAO_ID_FK": "ID",
       // "NUM_OPERACAO": "NUM_OPERACAO",
        // %%valor_iterado%% é uma palavra-chave especial que representa cada item 
        // da coluna 'PRODUTOS_VISUAL' após o split por ';'.
        "PRODUTO_NOME_REF": "%%valor_iterado%%" 
      },

      // Quais colunas formam a chave única para evitar duplicatas?
      guard: {
        colunas: ["OPERACAO_ID_FK", "PRODUTO_ID_FK"],
        valores: ["ID", "%%valor_iterado%%"] // Mapeia para colunas da origem
      }
    },
    prioridade: 5,
    descricao: "Lê a coluna N, separa os produtos e cria linhas em PRODUTOS_VINCULADOS."
  },
  // ... outras regras
];

