interface ComentarioProcessado {
  idComentario: string;
  conteudo: string;
}

interface IdentificacaoEvento {
  id: string;
  evento: string;
}

function main(workbook: ExcelScript.Workbook, idAudiencia: string, comentariosJson: string): string {
  const logs = workbook.getWorksheet("Logs");
  if (!logs) throw new Error("A aba Logs não foi encontrada.");
  if (!idAudiencia || !idAudiencia.trim()) throw new Error("Informe o ID da audiência.");

  let solicitados: ComentarioProcessado[];
  try {
    solicitados = JSON.parse(comentariosJson) as ComentarioProcessado[];
  } catch (erro) {
    throw new Error("A lista de comentários não é um JSON válido.");
  }
  if (!Array.isArray(solicitados) || solicitados.length === 0) {
    throw new Error("Informe a lista de comentários processados.");
  }
  for (let i = 0; i < solicitados.length; i++) {
    const item = solicitados[i];
    if (!item || typeof item.idComentario !== "string" || !item.idComentario ||
        typeof item.conteudo !== "string" || !item.conteudo) {
      throw new Error("A lista contém um comentário inválido.");
    }
    for (let j = 0; j < i; j++) {
      if (solicitados[j].idComentario === item.idComentario) throw new Error("ID de comentário duplicado.");
    }
    let dados: IdentificacaoEvento;
    try {
      dados = JSON.parse(item.conteudo) as IdentificacaoEvento;
    } catch (erro) {
      throw new Error("Conteúdo inválido para o comentário " + item.idComentario + ".");
    }
    if (!dados || dados.id !== idAudiencia.trim() ||
        (dados.evento !== "CRIAR_AUDIENCIA" && dados.evento !== "EDITAR_AUDIENCIA")) {
      throw new Error("O comentário " + item.idComentario + " não pertence à audiência informada.");
    }
  }

  const existentes = logs.getComments();
  const remover: ExcelScript.Comment[] = [];
  const ausentes: string[] = [];
  for (let i = 0; i < solicitados.length; i++) {
    let encontrado: ExcelScript.Comment | undefined;
    for (let j = 0; j < existentes.length; j++) {
      if (existentes[j].getId() === solicitados[i].idComentario) {
        encontrado = existentes[j];
        break;
      }
    }
    if (!encontrado) {
      ausentes.push(solicitados[i].idComentario);
    } else {
      const local = encontrado.getLocation();
      if (local.getColumnIndex() !== 0 || local.getRowIndex() === 0 ||
          encontrado.getContent() !== solicitados[i].conteudo) {
        throw new Error("O comentário " + solicitados[i].idComentario + " foi alterado ou está em local inválido.");
      }
      remover.push(encontrado);
    }
  }
  for (let i = 0; i < remover.length; i++) remover[i].delete();
  return JSON.stringify({ idAudiencia: idAudiencia.trim(), removidos: remover.length, jaAusentes: ausentes });
}
