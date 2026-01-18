function sincronizar_dados_brutos() {

  // =====================================================
  // CONFIGURAÇÃO DE IMAGEM
  // =====================================================
  const imgConfig = define_tamanho_da_imagem();

  const CONFIG = {
    origem: {
      id: "17a70C1fLp03gB-I1iooybEIjmRQHyyWt3ZwDw7l5CDg",
      aba: "🗃️ Lista_Dados_Brutos"
    },
    destino: {
      // id: "1AAguxP6SjyTsba-d6FAz3D916FpPZhNI5Wz-JOufAo8",
      id: "17QoFAMySJP3AS8k0yqPPbx0CjUQjJnyLBerXxcBFRM4",
      aba: "📋 lista_ients_pampulha"
    }
  };

  const LINHA_INICIAL = 4;

  // =====================================================
  // ABERTURA DAS PLANILHAS
  // =====================================================
  const ssOrigem  = SpreadsheetApp.openById(CONFIG.origem.id);
  const ssDestino = SpreadsheetApp.openById(CONFIG.destino.id);

  const abaOrigem  = ssOrigem.getSheetByName(CONFIG.origem.aba);
  const abaDestino = ssDestino.getSheetByName(CONFIG.destino.aba);

  if (!abaOrigem || !abaDestino) {
    throw new Error("Aba de origem ou destino não encontrada.");
  }

  // =====================================================
  // LEITURA DOS DADOS DA ORIGEM
  // =====================================================
  const ultimaLinhaOrigem = abaOrigem.getLastRow();
  if (ultimaLinhaOrigem < 3) {
    Logger.log("Nenhum dado para sincronizar.");
    return;
  }

  const dados = abaOrigem
    .getRange(3, 1, ultimaLinhaOrigem - 2, 4)
    .getRichTextValues();

  // =====================================================
  // PROCESSAMENTO
  // =====================================================
  const dadosProcessados = dados.map(linha => {
    const ambiente = linha[0].getText();
    const item     = linha[1].getText();
    const linkUrl  = linha[3]?.getLinkUrl();

    return [
      ambiente,
      item,
      imgConfig.gerarFormula(linkUrl)
    ];
  });

  const totalItens = dadosProcessados.length;

  // =====================================================
  // ESTRUTURA DA PLANILHA (PASSANDO A ABA CORRETA)
  // =====================================================
  criar_lista_itens_para_decisao(abaDestino, totalItens);

  // =====================================================
  // LIMPEZA CONTROLADA (APENAS COLUNAS A–C)
  // =====================================================
  const ultimaLinhaDestino = abaDestino.getLastRow();

  if (ultimaLinhaDestino >= LINHA_INICIAL) {
    abaDestino
      .getRange(
        LINHA_INICIAL,
        1,
        ultimaLinhaDestino - LINHA_INICIAL + 1,
        3
      )
      .clearContent();
  }

  // =====================================================
  // ESCRITA DOS DADOS
  // =====================================================
  if (totalItens > 0) {
    abaDestino
      .getRange(LINHA_INICIAL, 1, totalItens, 3)
      .setValues(dadosProcessados)
      .setVerticalAlignment("middle")
      .setHorizontalAlignment("left");

    aplicar_ajuste_visual_linhas(
      abaDestino,
      LINHA_INICIAL,
      totalItens,
      imgConfig
    );
  }

  SpreadsheetApp.flush();
}
