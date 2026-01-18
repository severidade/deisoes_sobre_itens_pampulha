function criar_lista_itens_para_decisao(aba, totalItens) {

  if (!aba) {
    throw new Error("Aba de destino não encontrada.");
  }

  const LINHA_INICIAL = 4;
  const ultimaLinhaTabela = LINHA_INICIAL + totalItens - 1;

  // =====================================================
  // LIMPEZA DO CABEÇALHO (conteúdo + validações)
  // =====================================================
  aba.getRange("A1:I3")
     .clearContent()
     .clearDataValidations();

  // =====================================================
  // TÍTULO
  // =====================================================
  aba.getRange("A1")
     .setValue("Lista de Itens para tomada de decisão")
     .setFontWeight("bold")
     .setFontSize(14);

  // =====================================================
  // GRUPOS (DESFAZ MERGES ANTES DE MERGIR)
  // =====================================================
  aba.getRange("A2:I2").breakApart();

  aba.getRange("A2:C2")
     .merge()
     .setValue("LEVANTAMENTO")
     .setHorizontalAlignment("center")
     .setFontWeight("bold");

  aba.getRange("D2:F2")
     .merge()
     .setValue("INTENÇÕES")
     .setHorizontalAlignment("center")
     .setFontWeight("bold");

  aba.getRange("G2:I2")
     .merge()
     .setValue("DELIBERAÇÃO")
     .setHorizontalAlignment("center")
     .setFontWeight("bold");

  // =====================================================
  // CABEÇALHO DA TABELA
  // =====================================================
  aba.getRange("A3:I3")
     .setValues([[
       "Ambiente", "Item", "Foto",
       "Marco", "Janaína", "Adriana",
       "Encaminhamento", "Responsável", "Prazo de execução"
     ]])
     .setFontWeight("bold")
     .setBorder(true, true, true, true, true, true);

  // =====================================================
  // VALIDAÇÕES
  // =====================================================
  if (totalItens > 0) {

    // 🔹 Intenções
    const regraIntencao = SpreadsheetApp.newDataValidation()
      .requireValueInList(
        [
          "Quero",
          "Vender",
          "Manter na casa",
          "Item de terceiro",
          "Doação",
          "Sem interesse"
        ],
        true
      )
      .setAllowInvalid(false)
      .build();

    aba.getRange(LINHA_INICIAL, 4, totalItens, 3)
       .setDataValidation(regraIntencao);

    // 🔹 Encaminhamento
    const regraEncaminhamento = SpreadsheetApp.newDataValidation()
      .requireValueInList(
        ["Manter", "Doar", "Vender", "Descartar", "Retirar"],
        true
      )
      .setAllowInvalid(false)
      .build();

    aba.getRange(LINHA_INICIAL, 7, totalItens, 1)
       .setDataValidation(regraEncaminhamento);

    // 🔹 Responsável
    const regraResponsavel = SpreadsheetApp.newDataValidation()
      .requireValueInList(
        ["Marco", "Janaína", "Adriana"],
        true
      )
      .setAllowInvalid(false)
      .build();

    aba.getRange(LINHA_INICIAL, 8, totalItens, 1)
       .setDataValidation(regraResponsavel);

    // 🔹 Prazo
    const regraData = SpreadsheetApp.newDataValidation()
      .requireDate()
      .setAllowInvalid(false)
      .build();

    aba.getRange(LINHA_INICIAL, 9, totalItens, 1)
       .setDataValidation(regraData)
       .setNumberFormat("dd/mm/yyyy");
  }

  // =====================================================
  // LIMPEZA DE SOBRAS ABAIXO DA TABELA (SÓ VALIDAÇÕES)
  // =====================================================
  const maxRows = aba.getMaxRows();

  if (ultimaLinhaTabela < maxRows) {
    aba.getRange(
      ultimaLinhaTabela + 1,
      4,
      maxRows - ultimaLinhaTabela,
      6
    ).clearDataValidations();
  }
}

