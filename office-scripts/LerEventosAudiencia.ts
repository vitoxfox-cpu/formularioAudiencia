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

interface EventoAudiencia {
  idEvento: string;
  idAudiencia: string;
  tipo: string;
  momento: string;
  autor: string;
  antes: EstadoAudiencia | null;
  depois: EstadoAudiencia;
  camposAlterados: string[];
}

interface GrupoAudiencia {
  idAudiencia: string;
  eventos: EventoAudiencia[];
}

interface ResultadoLeitura {
  audiencias: GrupoAudiencia[];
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
  const tabela = workbook.getTable("EventosAudiencia");
  if (!tabela) throw new Error("Tabela EventosAudiencia não encontrada.");

  const cabecalho = tabela.getHeaderRowRange().getTexts()[0];
  const esperado: string[] = [
    "IdEvento", "IdAudiencia", "Tipo", "Momento", "Autor", "Antes", "Depois", "CamposAlterados"
  ];
  if (cabecalho.length !== esperado.length) throw new Error("Cabeçalho da tabela EventosAudiencia inválido.");
  for (let i = 0; i < esperado.length; i++) {
    if (cabecalho[i] !== esperado[i]) throw new Error("Cabeçalho da tabela EventosAudiencia inválido.");
  }

  const resultado: ResultadoLeitura = { audiencias: [] };
  if (tabela.getRowCount() === 0) return JSON.stringify(resultado);

  const linhas = tabela.getRangeBetweenHeaderAndTotal().getTexts();
  const idsLidos: string[] = [];
  for (let i = 0; i < linhas.length; i++) {
    const linha = linhas[i];
    const idEvento = linha[0].trim();
    const idAudiencia = linha[1].trim();
    const tipo = linha[2].trim();
    if (!idEvento || !idAudiencia || (tipo !== "CRIAR" && tipo !== "EDITAR")) {
      throw new Error("Evento inválido na linha " + (i + 2) + " da tabela EventosAudiencia.");
    }
    if (idsLidos.indexOf(idEvento) !== -1) throw new Error("ID de evento duplicado: " + idEvento);
    idsLidos.push(idEvento);

    let antes: EstadoAudiencia | null;
    let depois: EstadoAudiencia;
    let campos: string[];
    try {
      antes = JSON.parse(linha[5]) as EstadoAudiencia | null;
      depois = JSON.parse(linha[6]) as EstadoAudiencia;
      campos = JSON.parse(linha[7]) as string[];
    } catch (erro) {
      throw new Error("JSON inválido no evento " + idEvento + ".");
    }
    if ((tipo === "CRIAR" && antes !== null) ||
        (tipo === "EDITAR" && (!antes || !estadoValido(antes))) ||
        !estadoValido(depois) || !Array.isArray(campos) ||
        !campos.every(function (campo: string): boolean { return typeof campo === "string"; })) {
      throw new Error("Dados inválidos no evento " + idEvento + ".");
    }

    let grupo: GrupoAudiencia | undefined;
    for (let j = 0; j < resultado.audiencias.length; j++) {
      if (resultado.audiencias[j].idAudiencia === idAudiencia) {
        grupo = resultado.audiencias[j];
        break;
      }
    }
    if (!grupo) {
      grupo = { idAudiencia: idAudiencia, eventos: [] };
      resultado.audiencias.push(grupo);
    }
    grupo.eventos.push({
      idEvento: idEvento, idAudiencia: idAudiencia, tipo: tipo, momento: linha[3],
      autor: linha[4], antes: antes, depois: depois, camposAlterados: campos
    });
  }
  return JSON.stringify(resultado);
}
