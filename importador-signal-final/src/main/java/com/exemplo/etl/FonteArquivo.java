package com.exemplo.etl;

import java.nio.file.Path;

public class FonteArquivo {

    protected Path caminho;

    public FonteArquivo(Path caminho) {
        this.caminho = caminho;
    }

    public Path obterArquivo() throws Exception {
        return caminho;
    }

    public String descricao() {
        return "'" + caminho + "'";
    }
}
