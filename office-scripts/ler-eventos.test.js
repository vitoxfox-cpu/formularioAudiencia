const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { stripTypeScriptTypes } = require("node:module");

const source = fs.readFileSync(__dirname + "/LerEventosAudiencia.ts", "utf8");
const script = stripTypeScriptTypes(source, { mode: "strip" });
const app = vm.createContext({});
vm.runInContext(script, app);

const colunas = ["IdEvento", "IdAudiencia", "Tipo", "Momento", "Autor", "Antes", "Depois", "CamposAlterados"];
const estado = {
  data: "29/01/2099", hora: "13:00/14:00", polo: "Polo", vara: "Vara", contatoVara: "",
  competencia: "", processo: "001", vitimas: "", idades: "", adaptacao: "NÃO",
  entrevistador: "Ana", emailEntrevistador: "a@example.test", status: "PENDENTE",
};
function linha(id, audiencia, tipo, antes, depois, campos) {
  return [id, audiencia, tipo, "2099-01-01T10:00:00Z", "Autor",
    JSON.stringify(antes), JSON.stringify(depois), JSON.stringify(campos)];
}
function workbook(linhas, cabecalho = colunas) {
  return { getTable() { return {
    getHeaderRowRange: () => ({ getTexts: () => [cabecalho] }),
    getRowCount: () => linhas.length,
    getRangeBetweenHeaderAndTotal: () => ({ getTexts: () => linhas }),
  }; } };
}

test("agrupa eventos sem apagá-los, preservando estados e IDs com zeros", () => {
  const bruno = { ...estado, entrevistador: "Bruno" };
  const carla = { ...estado, entrevistador: "Carla" };
  const linhas = [
    linha("e1", "001", "CRIAR", null, estado, ["entrevistador"]),
    linha("e2", "002", "CRIAR", null, estado, ["entrevistador"]),
    linha("e3", "001", "EDITAR", estado, bruno, ["entrevistador"]),
    linha("e4", "001", "EDITAR", bruno, carla, ["entrevistador"]),
  ];
  const resultado = JSON.parse(app.main(workbook(linhas)));
  assert.equal(resultado.audiencias.length, 2);
  assert.equal(resultado.audiencias[0].idAudiencia, "001");
  assert.deepEqual(resultado.audiencias[0].eventos.map((e) => e.idEvento), ["e1", "e3", "e4"]);
  assert.equal(resultado.audiencias[0].eventos[2].antes.entrevistador, "Bruno");
  assert.equal(resultado.audiencias[0].eventos[2].depois.entrevistador, "Carla");
  assert.equal(linhas.length, 4);
  assert.deepEqual(JSON.parse(app.main(workbook([]))), { audiencias: [] });
});

test("não ignora eventos malformados nem IDs duplicados", () => {
  const evento = linha("e1", "001", "CRIAR", null, estado, ["entrevistador"]);
  assert.throws(() => app.main(workbook([evento, evento])), /duplicado/);
  const malformado = [...evento];
  malformado[6] = "{";
  assert.throws(() => app.main(workbook([malformado])), /JSON inválido/);
  assert.throws(() => app.main(workbook([], ["Outro"])), /Cabeçalho/);
  assert.throws(() => app.main({ getTable() { return undefined; } }), /não encontrada/);
});
