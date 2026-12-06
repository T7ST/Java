package notificacoes;

import org.json.JSONObject;
import java.io.IOException;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;


public class Notificacoes {
    private static final HttpClient client = HttpClient.newHttpClient();
    private static final String URL = "LINK DO SLACK WEBHOOK";

    public static void enviarMensagem(String texto) throws IOException, InterruptedException {
        if (URL == null || URL.isBlank()) {
            throw new IllegalStateException("Variável de ambiente SLACK_WEBHOOK_URL não configurada.");
        }

        JSONObject json = new JSONObject();
        json.put("text", texto);

        HttpRequest request = HttpRequest.newBuilder(URI.create(URL))
                .header("Content-Type", "application/json")
                .POST(HttpRequest.BodyPublishers.ofString(json.toString()))
                .build();

        HttpResponse<String> response = client.send(request, HttpResponse.BodyHandlers.ofString());

        System.out.println("Status HTTP: " + response.statusCode());
        System.out.println("Resposta: " + response.body());
    }
}
