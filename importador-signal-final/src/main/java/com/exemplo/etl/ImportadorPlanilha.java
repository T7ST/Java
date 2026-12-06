package com.exemplo.etl;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.sql.Types;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Properties;
import software.amazon.awssdk.core.sync.ResponseTransformer;
import software.amazon.awssdk.regions.Region;
import software.amazon.awssdk.services.s3.S3Client;
import software.amazon.awssdk.services.s3.model.GetObjectRequest;

public class ImportadorPlanilha {

    private static final Properties PROPS = carregarProps();

    private static final String DB_URL = cfg("db.url",
            "jdbc:mysql://localhost:3306/signal_db?useSSL=false&allowPublicKeyRetrieval=true"
                    + "&serverTimezone=America/Sao_Paulo&characterEncoding=UTF-8&rewriteBatchedStatements=true");
    private static final String DB_USER = cfg("db.user", "root");
    private static final String DB_PASS = cfg("db.pass", "");
    private static final String SHEET_NAME = cfg("xlsx.sheet", "Netflix Engagement (plus)");

    private static final int BATCH_SIZE = 500;
    private static final int MAX_ERROS_NO_LOG = 100;
    private static final String ORIGEM_LOG = "ImportadorPlanilha";

    private static int limiteTitulo = Integer.MAX_VALUE;
    private static int limiteGeneros = Integer.MAX_VALUE;
    private static int limiteMensagem = Integer.MAX_VALUE;
    private static int truncadosTitulo;
    private static int truncadosGeneros;

    private static final String SQL_INSERT_DADO =
            "INSERT INTO dados_tratados (linhaOrigem, titulo, disponivelGlobalmente, dataLancamento, "
                    + "horasAssistidas, avaliacoes, nota, generos, palavraChave, descricao) "
                    + "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)";

    private static final String SQL_LOG =
            "INSERT INTO historico_log (nivel, mensagem, origem, dataRegistro) "
                    + "VALUES (?, ?, ?, ?)";

    private static final String H_TITLE = "title";
    private static final String H_GLOBAL = "available globally?";
    private static final String H_RELEASE = "release date";
    private static final String H_HOURS = "hours viewed";
    private static final String H_NUM_RATINGS = "number of ratings";
    private static final String H_RATING = "rating";
    private static final String H_GENRE = "genre";
    private static final String H_KEYWORDS = "key words";
    private static final String H_DESC = "description";

    private static final List<String> CABECALHOS_OBRIGATORIOS = List.of(
            H_TITLE, H_GLOBAL, H_RELEASE, H_HOURS, H_NUM_RATINGS, H_RATING, H_GENRE, H_KEYWORDS, H_DESC);

    static class Registro {
        int linha;
        String titulo;
        Boolean globalmente;
        LocalDate lancamento;
        Long horas;
        Integer numAvaliacoes;
        Integer nota;
        String generos;
        String palavrasChave;
        String descricao;
    }

    static class Resultado {
        int lidas;
        int sucesso;
        int erros;
        String erroFatal;

        void erro(int linha, String motivo) {
            erros++;
            if (erros <= MAX_ERROS_NO_LOG) {
                log("ERRO", "Linha " + linha + ": " + motivo);
            } else if (erros == MAX_ERROS_NO_LOG + 1) {
                log("AVISO", "Limite de " + MAX_ERROS_NO_LOG
                        + " erros detalhados atingido; os demais serão apenas contados.");
            }
        }
    }

    private static final DateTimeFormatter FMT_LOG = DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss");

    static class EntradaLog {
        final String nivel;
        final String mensagem;
        final LocalDateTime quando;

        EntradaLog(String nivel, String mensagem, LocalDateTime quando) {
            this.nivel = nivel;
            this.mensagem = mensagem;
            this.quando = quando;
        }
    }

    private static final List<EntradaLog> LOGS = new ArrayList<>();

    static void log(String nivel, String mensagem) {
        LocalDateTime agora = LocalDateTime.now();
        LOGS.add(new EntradaLog(nivel, mensagem, agora));
        String linha = String.format("[%s] [%-5s] %s", FMT_LOG.format(agora), nivel, mensagem);
        if ("ERRO".equals(nivel)) {
            System.err.println(linha);
        } else {
            System.out.println(linha);
        }
    }

    public static void main(String[] args) {
        Path arquivo = Path.of(args.length > 0 ? args[0] : cfg("xlsx.path", "dados/Book.xlsx"));
        Resultado res = new Resultado();
        String bucket = cfg("s3.bucket", "");

        String origem = bucket.isBlank() ? "'" + arquivo + "'" : "s3://" + bucket + "/" + cfg("s3.key", "");
        log("INFO", "Iniciando importação de " + origem + ".");

        try (Connection con = DriverManager.getConnection(DB_URL, DB_USER, DB_PASS)) {
            con.setAutoCommit(false);
            log("INFO", "Conexão com o banco estabelecida.");

            try {
                lerLimitesDasColunas(con);
                if (!bucket.isBlank()) {
                    arquivo = baixarDoS3(bucket, cfg("s3.key", ""), cfg("s3.region", "us-east-1"));
                }
                if (!Files.isReadable(arquivo)) {
                    throw new IllegalStateException("Arquivo não encontrado ou ilegível: " + arquivo.toAbsolutePath());
                }

                List<Registro> validos = new ArrayList<>();
                extrair(arquivo, validos, res);
                carregar(con, validos, res);
            } catch (Exception e) {
                res.erroFatal = e.getClass().getSimpleName() + ": " + e.getMessage();
                log("ERRO", "Falha fatal: " + res.erroFatal);
                try {
                    con.rollback();
                } catch (SQLException ignored) {
                }
            }

            try {
                finalizar(con, arquivo, res);
            } catch (SQLException e) {
                log("ERRO", "Não foi possível gravar o log no banco: " + e.getMessage());
            }
        } catch (SQLException e) {
            log("ERRO", "Falha de conexão com o banco: " + e.getMessage());
            System.exit(1);
        }

        if (res.erroFatal != null) {
            System.exit(2);
        }
    }

    private static void lerLimitesDasColunas(Connection con) {
        limiteTitulo = tamanhoColuna(con, "dados_tratados", "titulo");
        limiteGeneros = tamanhoColuna(con, "dados_tratados", "generos");
        limiteMensagem = tamanhoColuna(con, "historico_log", "mensagem");
    }

    private static int tamanhoColuna(Connection con, String tabela, String coluna) {
        try (ResultSet rs = con.getMetaData().getColumns(con.getCatalog(), null, tabela, coluna)) {
            if (rs.next()) {
                return rs.getInt("COLUMN_SIZE");
            }
        } catch (SQLException ignored) {
        }
        return Integer.MAX_VALUE;
    }

    private static String abreviar(String s, int max) {
        if (s == null || s.length() <= max) {
            return s;
        }
        return max > 3 ? s.substring(0, max - 3) + "..." : s.substring(0, max);
    }

    private static void finalizar(Connection con, Path arquivo, Resultado res) throws SQLException {
        String status = res.erroFatal != null ? "FALHA"
                : res.erros > 0 ? "PARCIAL" : "SUCESSO";

        String resumo = String.format(
                "Importação de '%s' finalizada com status %s: %d linha(s) lida(s), %d com sucesso, %d com erro.",
                arquivo.getFileName(), status, res.lidas, res.sucesso, res.erros);
        log(res.erroFatal != null ? "ERRO" : (res.erros > 0 ? "AVISO" : "INFO"), resumo);

        try (PreparedStatement ps = con.prepareStatement(SQL_LOG)) {
            for (EntradaLog l : LOGS) {
                addLog(ps, l.nivel, l.mensagem, l.quando);
            }
            ps.executeBatch();
        }
        con.commit();
    }

    private static void addLog(PreparedStatement ps, String nivel, String mensagem,
                               LocalDateTime quando) throws SQLException {
        ps.setString(1, abreviar(nivel, 10));
        ps.setString(2, abreviar(mensagem, limiteMensagem));
        ps.setString(3, ORIGEM_LOG);
        ps.setTimestamp(4, Timestamp.valueOf(quando));
        ps.addBatch();
    }

    static Path baixarDoS3(String bucket, String chave, String regiao) throws IOException {
        if (chave.isBlank()) {
            throw new IllegalStateException("s3.key não informado no config.properties.");
        }
        String nome = chave.substring(chave.lastIndexOf('/') + 1);
        Path pasta = Files.createTempDirectory("importador-");
        Path destino = pasta.resolve(nome);
        pasta.toFile().deleteOnExit();
        destino.toFile().deleteOnExit();

        log("INFO", "Baixando s3://" + bucket + "/" + chave + " (região " + regiao + ").");
        try (S3Client s3 = S3Client.builder().region(Region.of(regiao)).build()) {
            s3.getObject(GetObjectRequest.builder().bucket(bucket).key(chave).build(),
                    ResponseTransformer.toFile(destino));
        }
        log("INFO", "Download concluído.");
        return destino;
    }

    static void extrair(Path arquivo, List<Registro> destino, Resultado res) throws Exception {

        try (Workbook wb = WorkbookFactory.create(arquivo.toFile(), null, true)) {
            Sheet sheet = wb.getSheet(SHEET_NAME);
            if (sheet == null) {
                List<String> nomes = new ArrayList<>();
                for (int i = 0; i < wb.getNumberOfSheets(); i++) {
                    nomes.add(wb.getSheetName(i));
                }
                throw new IllegalStateException("Aba '" + SHEET_NAME + "' não encontrada. Abas existentes: " + nomes);
            }

            Row cabecalho = sheet.getRow(sheet.getFirstRowNum());
            if (cabecalho == null) {
                throw new IllegalStateException("A aba '" + SHEET_NAME + "' está vazia.");
            }

            Map<String, Integer> idx = new HashMap<>();
            for (Cell c : cabecalho) {
                String nome = texto(c);
                if (nome != null) {
                    idx.put(nome.trim().toLowerCase(Locale.ROOT), c.getColumnIndex());
                }
            }
            for (String h : CABECALHOS_OBRIGATORIOS) {
                if (!idx.containsKey(h)) {
                    throw new IllegalStateException("Coluna obrigatória ausente na planilha: '" + h + "'");
                }
            }

            log("INFO", "Lendo aba '" + SHEET_NAME + "' (colunas validadas, "
                    + (sheet.getLastRowNum() - sheet.getFirstRowNum()) + " linha(s) abaixo do cabeçalho).");

            for (int i = sheet.getFirstRowNum() + 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null || linhaVazia(row)) {
                    continue;
                }
                res.lidas++;
                try {
                    destino.add(mapear(row, i + 1, idx));
                } catch (RuntimeException e) {
                    res.erro(i + 1, e.getMessage());
                }
            }
            log("INFO", String.format("Leitura concluída: %d linha(s) lida(s), %d válida(s), %d rejeitada(s).",
                    res.lidas, destino.size(), res.erros));
            if (truncadosTitulo > 0) {
                log("AVISO", truncadosTitulo + " título(s) truncado(s) para " + limiteTitulo
                        + " caracteres (tamanho da coluna dados_tratados.titulo).");
            }
            if (truncadosGeneros > 0) {
                log("AVISO", truncadosGeneros + " gênero(s) truncado(s) para " + limiteGeneros
                        + " caracteres (tamanho da coluna dados_tratados.generos).");
            }
        }
    }

    private static Registro mapear(Row row, int numeroLinha, Map<String, Integer> idx) {
        Registro r = new Registro();
        r.linha = numeroLinha;

        r.titulo = textoLimpo(cel(row, idx, H_TITLE));
        if (r.titulo == null) {
            throw new IllegalArgumentException("Title vazio");
        }
        if (r.titulo.length() > limiteTitulo) {
            r.titulo = r.titulo.substring(0, limiteTitulo);
            truncadosTitulo++;
        }

        r.globalmente = booleano(cel(row, idx, H_GLOBAL));
        r.lancamento = data(cel(row, idx, H_RELEASE));

        r.horas = inteiroLongo(cel(row, idx, H_HOURS));
        if (r.horas == null) {
            throw new IllegalArgumentException("Hours Viewed ausente");
        }

        Long numAval = inteiroLongo(cel(row, idx, H_NUM_RATINGS));
        if (numAval != null) {
            r.numAvaliacoes = Math.toIntExact(numAval);
        }

        Long nota = inteiroLongo(cel(row, idx, H_RATING));
        if (nota != null) {
            if (nota < 0 || nota > 100) {
                throw new IllegalArgumentException("Rating fora do intervalo 0-100: " + nota);
            }
            r.nota = nota.intValue();
        }

        String generos = textoLimpo(cel(row, idx, H_GENRE));
        if (generos != null) {
            generos = generos.replaceAll("[\\[\\]']", "").trim();
            r.generos = generos.isEmpty() ? null : generos;
        }
        if (r.generos != null && r.generos.length() > limiteGeneros) {
            r.generos = r.generos.substring(0, limiteGeneros);
            truncadosGeneros++;
        }

        r.palavrasChave = textoLimpo(cel(row, idx, H_KEYWORDS));
        r.descricao = textoLimpo(cel(row, idx, H_DESC));
        return r;
    }

    static void carregar(Connection con, List<Registro> registros, Resultado res)
            throws SQLException {
        int totalLotes = (registros.size() + BATCH_SIZE - 1) / BATCH_SIZE;
        log("INFO", "Inserindo " + registros.size() + " registro(s) em dados_tratados ("
                + totalLotes + " lote(s) de até " + BATCH_SIZE + ").");

        try (PreparedStatement ps = con.prepareStatement(SQL_INSERT_DADO)) {
            for (int i = 0; i < registros.size(); i += BATCH_SIZE) {
                List<Registro> lote = registros.subList(i, Math.min(i + BATCH_SIZE, registros.size()));
                int numLote = i / BATCH_SIZE + 1;
                try {
                    for (Registro r : lote) {
                        preencher(ps, r);
                        ps.addBatch();
                    }
                    ps.executeBatch();
                    con.commit();
                    res.sucesso += lote.size();
                    log("INFO", String.format("Lote %d/%d gravado (%d/%d registros).",
                            numLote, totalLotes, res.sucesso, registros.size()));
                } catch (SQLException e) {

                    log("AVISO", "Lote " + numLote + "/" + totalLotes + " falhou (" + e.getMessage()
                            + "); reprocessando linha a linha.");
                    con.rollback();
                    ps.clearBatch();
                    for (Registro r : lote) {
                        try {
                            preencher(ps, r);
                            ps.executeUpdate();
                            con.commit();
                            res.sucesso++;
                        } catch (SQLException e2) {
                            con.rollback();
                            res.erro(r.linha, "SQL: " + e2.getMessage());
                        }
                    }
                }
            }
        }
    }

    private static void preencher(PreparedStatement ps, Registro r) throws SQLException {
        ps.setInt(1, r.linha);
        ps.setString(2, r.titulo);
        if (r.globalmente == null) ps.setNull(3, Types.BOOLEAN); else ps.setBoolean(3, r.globalmente);
        if (r.lancamento == null) ps.setNull(4, Types.DATE); else ps.setDate(4, Date.valueOf(r.lancamento));
        ps.setLong(5, r.horas);
        if (r.numAvaliacoes == null) ps.setNull(6, Types.INTEGER); else ps.setInt(6, r.numAvaliacoes);
        if (r.nota == null) ps.setNull(7, Types.INTEGER); else ps.setInt(7, r.nota);
        ps.setString(8, r.generos);
        ps.setString(9, r.palavrasChave);
        ps.setString(10, r.descricao);
    }

    private static Cell cel(Row row, Map<String, Integer> idx, String cabecalho) {
        return row.getCell(idx.get(cabecalho), Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
    }

    private static boolean linhaVazia(Row row) {
        for (Cell c : row) {
            if (textoLimpo(c) != null) {
                return false;
            }
        }
        return true;
    }

    private static CellType tipo(Cell c) {
        return c.getCellType() == CellType.FORMULA ? c.getCachedFormulaResultType() : c.getCellType();
    }

    static String texto(Cell c) {
        if (c == null) {
            return null;
        }
        switch (tipo(c)) {
            case STRING:
                return c.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(c)) {
                    return c.getLocalDateTimeCellValue().toString();
                }

                return BigDecimal.valueOf(c.getNumericCellValue()).stripTrailingZeros().toPlainString();
            case BOOLEAN:
                return String.valueOf(c.getBooleanCellValue());
            default:
                return null;
        }
    }

    static String textoLimpo(Cell c) {
        String s = texto(c);
        if (s == null) {
            return null;
        }
        s = s.replace('\u00A0', ' ').trim();
        s = s.replace("&apos;", "'").replace("&#39;", "'").replace("&quot;", "\"")
                .replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&");
        return s.isEmpty() ? null : s;
    }

    static String somenteDigitos(String s) {
        if (s == null) {
            return null;
        }
        String d = s.replaceAll("\\D", "");
        return d.isEmpty() ? null : d;
    }

    static Long inteiroLongo(Cell c) {
        String s = textoLimpo(c);
        if (s == null) {
            return null;
        }
        try {
            BigDecimal bd = new BigDecimal(s.replace(",", "."));
            return bd.setScale(0, RoundingMode.HALF_UP).longValueExact();
        } catch (NumberFormatException | ArithmeticException e) {
            throw new IllegalArgumentException("Valor numérico inválido: '" + s + "'");
        }
    }

    static Boolean booleano(Cell c) {
        String s = textoLimpo(c);
        if (s == null) {
            return null;
        }
        switch (s.toLowerCase(Locale.ROOT)) {
            case "yes": case "sim": case "true": case "1": case "y": case "s":
                return Boolean.TRUE;
            case "no": case "nao": case "não": case "false": case "0": case "n":
                return Boolean.FALSE;
            default:
                throw new IllegalArgumentException("Valor booleano inválido: '" + s + "'");
        }
    }

    private static final DateTimeFormatter[] FORMATOS_DATA = {
            DateTimeFormatter.ofPattern("dd/MM/yyyy"),
            DateTimeFormatter.ISO_LOCAL_DATE,
            DateTimeFormatter.ofPattern("MM/dd/yyyy")
    };

    static LocalDate data(Cell c) {
        if (c == null) {
            return null;
        }
        if (tipo(c) == CellType.NUMERIC) {
            double v = c.getNumericCellValue();
            if (DateUtil.isCellDateFormatted(c) || DateUtil.isValidExcelDate(v)) {
                return DateUtil.getJavaDate(v).toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
            }
            throw new IllegalArgumentException("Data inválida: " + v);
        }
        String s = textoLimpo(c);
        if (s == null) {
            return null;
        }
        if (s.length() > 10) {
            s = s.substring(0, 10);
        }
        for (DateTimeFormatter f : FORMATOS_DATA) {
            try {
                return LocalDate.parse(s, f);
            } catch (DateTimeParseException ignored) {
            }
        }
        throw new IllegalArgumentException("Data inválida: '" + s + "'");
    }

    private static Properties carregarProps() {
        Properties p = new Properties();
        Path f = Path.of("config.properties");
        if (Files.isReadable(f)) {
            try (InputStream in = Files.newInputStream(f)) {
                p.load(in);
            } catch (IOException e) {
                System.err.println("Aviso: não foi possível ler config.properties: " + e.getMessage());
            }
        }
        return p;
    }

    private static String cfg(String chave, String padrao) {
        String env = System.getenv(chave.toUpperCase(Locale.ROOT).replace('.', '_'));
        if (env != null && !env.isBlank()) {
            return env;
        }
        String v = PROPS.getProperty(chave);
        return (v == null || v.isBlank()) ? padrao : v.trim();
    }
}
