package com.exemplo.etl;

import software.amazon.awssdk.core.sync.ResponseTransformer;
import software.amazon.awssdk.regions.Region;
import software.amazon.awssdk.services.s3.S3Client;
import software.amazon.awssdk.services.s3.model.GetObjectRequest;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;

public class FonteS3 extends FonteArquivo {

    private final String bucket;
    private final String chave;
    private final String regiao;

    public FonteS3(String bucket, String chave, String regiao) {
        super(null);
        this.bucket = bucket;
        this.chave = chave;
        this.regiao = regiao;
    }

    @Override
    public Path obterArquivo() throws IOException {
        if (chave.isBlank()) {
            throw new IllegalStateException("s3.key não informado no config.properties.");
        }
        String nome = chave.substring(chave.lastIndexOf('/') + 1);
        Path pasta = Files.createTempDirectory("importador-");
        Path destino = pasta.resolve(nome);
        pasta.toFile().deleteOnExit();
        destino.toFile().deleteOnExit();

        ImportadorPlanilha.log("INFO", "Baixando s3://" + bucket + "/" + chave + " (região " + regiao + ").");
        try (S3Client s3 = S3Client.builder().region(Region.of(regiao)).build()) {
            s3.getObject(GetObjectRequest.builder().bucket(bucket).key(chave).build(),
                    ResponseTransformer.toFile(destino));
        }
        ImportadorPlanilha.log("INFO", "Download concluído.");
        this.caminho = destino;
        return destino;
    }

    @Override
    public String descricao() {
        return "s3://" + bucket + "/" + chave;
    }
}
