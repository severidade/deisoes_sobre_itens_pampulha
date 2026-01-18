function aplicar_ajuste_visual_linhas(aba, linhaInicial, totalLinhas, config) {

  const alturaLinha   = config.altura + 10;
  const larguraColuna = config.largura + 10;

  // 🛡️ PROTEÇÃO CONTRA TIMEOUT
  const LIMITE = Math.min(totalLinhas, 300);

  for (let i = 0; i < LIMITE; i++) {
    aba.setRowHeight(linhaInicial + i, alturaLinha);
  }

  aba.setColumnWidth(3, larguraColuna);
}
