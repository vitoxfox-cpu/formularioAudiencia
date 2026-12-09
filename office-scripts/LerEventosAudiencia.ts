interface EstadoAudiencia {
  data: string;
  hora: string;
  polo: string;
  vara: string;
  contatoVara: string;
  competencia: string;
  processo: string;
  vitimas: string;
  idades: string;
  adaptacao: string;
  entrevistador: string;
  emailEntrevistador: string;
  status: string;
}

interface DadosComentario {
  id: string;
  evento: string;
  versao?: number;
  antes?: EstadoAudiencia | null;
  depois?: EstadoAudiencia;
  camposAlterados?: string[];
}

interface ComentarioLido {
  idComentario: string;
  conteudo: string;
}

interface EventoLido {
  idComentario: string;
  evento: string;
  versao: number;
  antes: EstadoAudiencia | null;
  depois: EstadoAudiencia | null;
  camposAlterados: string[];
  legado: boolean;
}

interface AudienciaLida {
  idAudiencia: string;
  eventos: EventoLido[];
  comentarios: ComentarioLido[];
  possuiEventosLegados: boolean;
}

function estadoValido(estado: EstadoAudiencia): boolean {
  return !!estado &&
    typeof estado.data === "string" && typeof estado.hora === "string" &&
    typeof estado.polo === "string" && typeof estado.vara === "string" &&
    typeof estado.contatoVara === "string" && typeof estado.competencia === "string" &&
    typeof estado.processo === "string" && typeof estado.vitimas === "string" &&
    typeof estado.idades === "string" && typeof estado.adaptacao === "string" &&
    typeof estado.entrevistador === "string" && typeof estado.emailEntrevistador === "string" &&
    typeof estado.status === "string";
}

function main(workbook: ExcelScript.Workbook): string {
  const logs = workbook.getWorksheet("Logs");
  if (!logs) throw new Error("A aba Logs não foi encontrada.");

  const comentarios = logs.getComments();
  const ordenados: ExcelScript.Comment[] = [];
  for (let i = 0; i < comentarios.length; i++) {
    const local = comentarios[i].getLocation();
    if (local.getColumnIndex() === 0 && local.getRowIndex() > 0) {
      ordenados.push(comentarios[i]);
    }
  }
  ordenados.sort(function (a: ExcelScript.Comment, b: ExcelScript.Comment): number {
    return b.getLocation().getRowIndex() - a.getLocation().getRowIndex();
  });

  const audiencias: AudienciaLida[] = [];
  for (let i = 0; i < ordenados.length; i++) {
    const comentario = ordenados[i];
    const conteudo = comentario.getContent();
    let dados: DadosComentario;
    try {
      dados = JSON.parse(conteudo) as DadosComentario;
    } catch (erro) {
      throw new Error("Comentário inválido na linha " + (comentario.getLocation().getRowIndex() + 1) + " de Logs.");
    }
    if (!dados || typeof dados.id !== "string" || !dados.id.trim() ||
        (dados.evento !== "CRIAR_AUDIENCIA" && dados.evento !== "EDITAR_AUDIENCIA")) {
      throw new Error("Comentário de audiência inválido na linha " + (comentario.getLocation().getRowIndex() + 1) + " de Logs.");
    }
    const legado = dados.versao !== 2;
    let antes: EstadoAudiencia | null = null;
    let depois: EstadoAudiencia | null = null;
    let campos: string[] = [];
    if (!legado) {
      if (!dados.depois || !estadoValido(dados.depois) || !Array.isArray(dados.camposAlterados) ||
          (dados.evento === "CRIAR_AUDIENCIA" && dados.antes !== null) ||
          (dados.evento === "EDITAR_AUDIENCIA" && (!dados.antes || !estadoValido(dados.antes)))) {
        throw new Error("Dados incompletos no comentário " + comentario.getId() + ".");
      }
      for (let j = 0; j < dados.camposAlterados.length; j++) {
        if (typeof dados.camposAlterados[j] !== "string") {
          throw new Error("Campos inválidos no comentário " + comentario.getId() + ".");
        }
      }
      antes = dados.antes || null;
      depois = dados.depois;
      campos = dados.camposAlterados;
    }

    let grupo: AudienciaLida | undefined;
    for (let j = 0; j < audiencias.length; j++) {
      if (audiencias[j].idAudiencia === dados.id.trim()) {
        grupo = audiencias[j];
        break;
      }
    }
    if (!grupo) {
      grupo = { idAudiencia: dados.id.trim(), eventos: [], comentarios: [], possuiEventosLegados: false };
      audiencias.push(grupo);
    }
    const idComentario = comentario.getId();
    grupo.eventos.push({
      idComentario: idComentario, evento: dados.evento, versao: legado ? 1 : 2,
      antes: antes, depois: depois, camposAlterados: campos, legado: legado
    });
    grupo.comentarios.push({ idComentario: idComentario, conteudo: conteudo });
    if (legado) grupo.possuiEventosLegados = true;
  }
  return JSON.stringify({ audiencias: audiencias });
}
