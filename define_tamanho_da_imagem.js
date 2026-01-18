function define_tamanho_da_imagem() {

  const PIXELS = 80; // 👈 MUDA SÓ AQUI

  return {
    altura: PIXELS,
    largura: PIXELS,

    gerarFormula: function(urlFoto) {
      if (!urlFoto || typeof urlFoto !== "string") return "-";

      if (urlFoto.includes("id=")) {
        const id = urlFoto.split("id=")[1];

        const original = `https://drive.google.com/uc?export=view&id=${id}`;
        const thumb    = `https://drive.google.com/thumbnail?id=${id}&sz=w${PIXELS}-h${PIXELS}-c`;

        return `=HYPERLINK("${original}"; IMAGE("${thumb}"))`;
      }

      if (urlFoto.includes("http")) {
        return `=HYPERLINK("${urlFoto}"; IMAGE("${urlFoto}"; 2))`;
      }

      return "-";
    }
  };
}
