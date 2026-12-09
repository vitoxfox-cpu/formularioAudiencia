# Eventos de audiência nos comentários de Logs

Os dois arquivos `.ts` são Office Scripts separados. Copie cada arquivo inteiro
para um novo script no Excel. Eles não alteram a tabela de audiências nem enviam
mensagens. **Pause o fluxo antigo** que chama `NudecaNotificar` antes de testar:
ele apaga comentários antes dos envios e poderá enviar mensagens duplicadas.

O formulário agora mantém um comentário por cadastro ou edição relevante. Cada
comentário novo contém os estados anterior e posterior e os campos alterados.
Os detalhes da edição também são registrados na linha de Logs; apagar o
comentário não apaga a linha. Para edições anteriores a esta versão, os
detalhes disponíveis no log dependem do que foi registrado na época.

## 1. Ler

Execute `LerEventosAudiencia.ts`. Seu retorno é uma **string JSON**:

```json
{"audiencias":[{"idAudiencia":"001","eventos":[{"idComentario":"exemplo","evento":"EDITAR_AUDIENCIA","versao":2,"antes":{},"depois":{},"camposAlterados":["entrevistador"],"legado":false}],"comentarios":[{"idComentario":"exemplo","conteudo":"..."}],"possuiEventosLegados":false}]}
```

O exemplo só ilustra a estrutura: `antes` e `depois` reais têm todos os campos
da audiência. Cada grupo está em ordem da alteração mais antiga para a mais
recente, considerando a ordem atual das linhas de Logs. A leitura não apaga nada.
Não reordene a aba Logs enquanto houver comentários pendentes.

Comentários antigos, sem estados completos, aparecem com `legado: true` e
`possuiEventosLegados: true`. Não presumir o estado anterior nem fazer envio
automático a partir deles: confira-os manualmente. Comentários inválidos geram
erro e ficam intactos para conferência. Este script **não substitui diretamente**
o JSON e os e-mails produzidos pelo `NudecaNotificar` antigo.

## 2. Remover após processamento

Execute `RemoverComentariosProcessados.ts` somente depois de todos os envios
necessários para aquela audiência terem sido concluídos e registrados. No
Power Automate, dentro do `Apply to each` sobre `audiencias`, passe:

- `idAudiencia`: o campo `idAudiencia` do grupo lido.
- `comentariosJson`: a lista `comentarios` do mesmo grupo convertida para string
  JSON, por exemplo `string(items('Apply_to_each')?['comentarios'])`. Ajuste o
  nome da ação àquele usado no seu fluxo.

O script confere o ID da audiência, o ID e o conteúdo de cada comentário antes
de removê-lo. Um comentário criado depois da leitura não faz parte da lista e
não é apagado. Uma repetição informa os IDs já ausentes. Se um comentário lido
for alterado, o script falha sem começar a remoção. A aba precisa permitir
exclusão de comentários; proteção ou permissões insuficientes geram erro.

## Limitações importantes

Os scripts não decidem os destinatários, não fazem envios e não registram o que
cada pessoa já recebeu. Isso ainda precisa ser definido e implementado no fluxo.
Não remova comentários após um envio parcial: reexecutar pode duplicar mensagens
já enviadas. O Power Automate deve guardar os resultados por destinatário e tratar
falhas antes da remoção. Ainda existe risco de duplicidade quando o envio dá
certo, mas a confirmação falha; não há transação entre Excel e e-mail/Teams.

Teste numa cópia da planilha, com dados fictícios, inclusive alterações durante
a execução e várias mudanças da mesma audiência. Os comentários e o histórico
do fluxo contêm dados sensíveis; restrinja o acesso. Falha entre a gravação da
audiência e a gravação do log pode deixar um evento sem registro, e alterações
simultâneas não estão protegidas por transação.
