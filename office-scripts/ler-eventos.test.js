const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { stripTypeScriptTypes } = require("node:module");

function carregar(nome) {
  const source = fs.readFileSync(__dirname + "/" + nome + ".ts", "utf8");
  const app = vm.createContext({});
  vm.runInContext(stripTypeScriptTypes(source, { mode: "strip" }), app);
  return app;
}
const ler = carregar("LerEventosAudiencia");
const remover = carregar("RemoverComentariosProcessados");
const estado = {
  data: "29/01/2099", hora: "13:00/14:00", polo: "Polo", vara: "Vara", contatoVara: "",
  competencia: "", processo: "001", vitimas: "", idades: "", adaptacao: "NÃO",
  entrevistador: "Ana", emailEntrevistador: "a@example.test", status: "PENDENTE",
};
function comentario(id, row, dados, col = 0) {
  let conteudo = JSON.stringify(dados);
  return {
    removed: false,
    getId() { return id; },
    getContent() { return conteudo; },
    setContent(texto) { conteudo = texto; },
    getLocation() { return { getRowIndex: () => row, getColumnIndex: () => col }; },
    delete() { this.removed = true; },
  };
}
function workbook(comentarios) {
  return { getWorksheet(nome) {
    assert.equal(nome, "Logs");
    return { getComments() { return comentarios.filter((c) => !c.removed); } };
  } };
}

test("lê agrupado e em ordem histórica sem excluir comentários", () => {
  const bruno = { ...estado, entrevistador: "Bruno" };
  const carla = { ...estado, entrevistador: "Carla" };
  const comentarios = [
    comentario("c4", 1, { id: "001", evento: "EDITAR_AUDIENCIA", versao: 2, antes: bruno, depois: carla, camposAlterados: ["entrevistador"] }),
    comentario("c3", 2, { id: "001", evento: "EDITAR_AUDIENCIA", versao: 2, antes: estado, depois: bruno, camposAlterados: ["entrevistador"] }),
    comentario("c2", 3, { id: "002", evento: "CRIAR_AUDIENCIA" }),
    comentario("c1", 4, { id: "001", evento: "CRIAR_AUDIENCIA", versao: 2, antes: null, depois: estado, camposAlterados: ["entrevistador"] }),
    comentario("outro", 1, { irrelevante: true }, 2),
  ];
  const resultado = JSON.parse(ler.main(workbook(comentarios)));
  assert.equal(resultado.audiencias.length, 2);
  const primeiro = resultado.audiencias[0];
  assert.equal(primeiro.idAudiencia, "001");
  assert.deepEqual(primeiro.eventos.map((e) => e.idComentario), ["c1", "c3", "c4"]);
  assert.equal(primeiro.eventos[0].antes, null);
  assert.equal(primeiro.eventos[2].antes.entrevistador, "Bruno");
  assert.equal(primeiro.eventos[2].depois.entrevistador, "Carla");
  assert.equal(resultado.audiencias[1].possuiEventosLegados, true);
  assert.equal(comentarios.some((c) => c.removed), false);
  assert.deepEqual(JSON.parse(ler.main(workbook([]))), { audiencias: [] });
});

test("exige correção de comentário inválido em vez de descartá-lo", () => {
  const c = comentario("a", 1, { id: "001", evento: "CRIAR_AUDIENCIA", versao: 2 });
  assert.throws(() => ler.main(workbook([c])), /incompletos/);
  c.setContent("inválido");
  assert.throws(() => ler.main(workbook([c])), /Comentário inválido/);
  assert.equal(c.removed, false);
});

test("remove só os comentários lidos e mantém alteração que chegou depois", () => {
  const criar = comentario("a", 2, { id: "001", evento: "CRIAR_AUDIENCIA" });
  const editar = comentario("b", 1, { id: "001", evento: "EDITAR_AUDIENCIA" });
  const outros = [criar, editar];
  const wb = workbook(outros);
  const snapshot = JSON.parse(ler.main(wb)).audiencias[0];
  const novo = comentario("c", 1, { id: "001", evento: "EDITAR_AUDIENCIA" });
  outros.push(novo);
  const resultado = JSON.parse(remover.main(wb, "001", JSON.stringify(snapshot.comentarios)));
  assert.equal(resultado.removidos, 2);
  assert.equal(novo.removed, false);
  const repeticao = JSON.parse(remover.main(wb, "001", JSON.stringify(snapshot.comentarios)));
  assert.equal(repeticao.removidos, 0);
  assert.deepEqual(repeticao.jaAusentes, ["a", "b"]);
});

test("falha antes de remover se houver conteúdo alterado ou audiência errada", () => {
  const a = comentario("a", 2, { id: "001", evento: "CRIAR_AUDIENCIA" });
  const b = comentario("b", 1, { id: "001", evento: "EDITAR_AUDIENCIA" });
  const wb = workbook([a, b]);
  const snapshot = JSON.parse(ler.main(wb)).audiencias[0].comentarios;
  b.setContent(JSON.stringify({ id: "001", evento: "EDITAR_AUDIENCIA", alterado: true }));
  assert.throws(() => remover.main(wb, "001", JSON.stringify(snapshot)), /foi alterado/);
  assert.equal(a.removed, false);
  assert.throws(() => remover.main(wb, "002", JSON.stringify(snapshot)), /não pertence/);
  assert.throws(() => remover.main(wb, "001", "[]"), /lista/);
});
