# Preparação de eventos de audiência

Esta é uma etapa experimental, não um fluxo de notificação completo. O fluxo atual
e `NudecaNotificar` não foram alterados. `ATIVAR_REGISTRO_EVENTOS` permanece
`false` no formulário: nenhum evento novo é gravado enquanto estiver desativado.
Não ative em produção nem substitua o script atual nesta etapa.

Para testes em uma cópia da planilha, crie uma tabela do Excel chamada
`EventosAudiencia`, com as colunas nesta ordem:

`IdEvento`, `IdAudiencia`, `Tipo`, `Momento`, `Autor`, `Antes`, `Depois`, `CamposAlterados`.

Configure as colunas como texto, inclusive `IdAudiencia` para preservar zeros à
esquerda. Ative o registro apenas na cópia de teste. Cada evento registra um ID
próprio, os estados anterior e posterior e os campos alterados. Na criação,
`Antes` é `null`. O registro antigo em comentários permanece como está para não
interferir no fluxo existente.

`LerEventosAudiencia.ts` pode ser copiado para um novo Office Script. Ele retorna
JSON agrupado por audiência, na ordem das linhas, sem apagar ou modificar dados.
Não substitui `NudecaNotificar`: seu formato é diferente e ele não envia mensagens.

A tabela contém dados sensíveis das audiências. Controle quem acessa a planilha,
o fluxo e seus históricos; nunca coloque dados reais no repositório público.

Ainda faltam a conferência manual do que já foi comunicado por destinatário, o
registro dos envios e falhas, a decisão de mensagens por evento e a integração com
Power Automate. Sem isso, não é possível determinar de forma confiável quem
precisa ser notificado nem confirmar eventos processados. Não ordene ou remova
linhas da tabela de teste. Operações simultâneas e falhas entre a gravação da
audiência e a do evento ainda podem causar inconsistências; não há transação.
