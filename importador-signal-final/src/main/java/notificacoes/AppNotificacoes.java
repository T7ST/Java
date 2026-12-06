package notificacoes;

public class AppNotificacoes {
    public static void main(String[] args) {
        int codigo = 0;
        try {
            System.out.println("Iniciando verificação agendada...");

            boolean precisaAlertar = true;

            if (precisaAlertar) {
                Notificacoes.enviarMensagem("Uma nova planilha está disponível. Acesse sua Dashboard para ver os dados atualizados.");
                System.out.println("Alerta enviado com sucesso.");
            } else {
                System.out.println("Tudo normal. Nenhuma mensagem enviada.");
            }
        } catch (Exception e) {
            e.printStackTrace();
            codigo = 1;
        }
        System.exit(codigo);
    }
}
