const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");

function carregarScript(documentMock) {
  const contexto = {
    window: { addEventListener() {} },
    Office: { onReady() {} },
    document: documentMock,
    console,
  };
  vm.createContext(contexto);
  vm.runInContext(fs.readFileSync(__dirname + "/script.js", "utf8"), contexto);
  return contexto;
}

test("status inicial considera dez dias corridos e o tipo de entrevistador", () => {
  const app = carregarScript();
  app.entrevistadoresData = [
    { nome: "Ana", tipo: "INTERNO" },
    { nome: "Bruno", tipo: "RESIDENTE" },
    { nome: "Carla", tipo: "CAD-EXTERNO" },
  ];

  assert.equal(app.calcularStatusInicial(["Ana"], 9), "PENDENTE");
  assert.equal(app.calcularStatusInicial(["Ana"], 10), "PENDENTE");
  assert.equal(app.calcularStatusInicial(["Ana"], 11), "CONFIRMADO");
  assert.equal(app.calcularStatusInicial(["Bruno"], 11), "CONFIRMADO");
  assert.equal(app.calcularStatusInicial(["Carla"], 11), "PENDENTE");
  assert.equal(app.calcularStatusInicial(["Ana", "Carla"], 11), "PENDENTE");
});

test("calendário distingue internos disponíveis de dias negociáveis", () => {
  const app = carregarScript();
  app.dadosCalendarioCarregados = true;
  app.entrevistadoresData = [{
    nome: "Marina", tipo: "INTERNO", disponibilidade: "DISPONÍVEL",
    polos: "A", dias: "Segunda", prioridade: "OBRIGATÓRIO",
    qtdCancelado: 0, qtdMarcado: 0, qtdRealizado: 0,
  }];
  assert.equal(app.tipoDiaCalendario("2099-01-05", "A"), "disponivel");
  assert.equal(app.tipoDiaCalendario("2099-01-06", "A"), "negociavel");
  assert.equal(app.tipoDiaCalendario("2099-01-05", "B"), "negociavel");
  app.entrevistadoresData[0].disponibilidade = "FÉRIAS";
  assert.equal(app.tipoDiaCalendario("2099-01-05", "A"), "negociavel");
  assert.equal(app.tipoDiaCalendario("2099-01-05", ""), "indisponivel");
});

test("fins de semana, datas passadas e datas da planilha são bloqueados", () => {
  const app = carregarScript();
  app.dadosCalendarioCarregados = true;
  app.diasNaoUteis = app.datasNaoUteisDoRange({
    values: [["6/1/2099"], [72688]],
    text: [["6/1/2099"], [""]],
  });
  assert.equal(app.diasNaoUteis[0], "06/01/2099");
  assert.equal(app.tipoDiaCalendario("2099-01-06", "A"), "indisponivel");
  assert.equal(app.tipoDiaCalendario("2099-01-03", "A"), "indisponivel");
  assert.equal(app.tipoDiaCalendario("2000-01-03", "A"), "indisponivel");
  assert.match(app.diasNaoUteis[1], /^\d{2}\/\d{2}\/\d{4}$/);
});

test("contagem considera apenas audiências agendadas no polo e na data", () => {
  const app = carregarScript();
  app.audienciasCache = [
    { data: "05/01/2099", polo: "A", hora: "15:00/16:00", status: "PENDENTE" },
    { data: "05/01/2099", polo: "A", hora: "13:00/14:00", status: "CONFIRMADO" },
    { data: "05/01/2099", polo: "A", hora: "14:00/15:00", status: "CANCELADO, motivo" },
    { data: "05/01/2099", polo: "A", hora: "14:00/15:00", status: "NÃO REALIZADO, motivo" },
    { data: "05/01/2099", polo: "B", hora: "14:00/15:00", status: "CONFIRMADO" },
    { data: "06/01/2099", polo: "A", hora: "14:00/15:00", status: "CONFIRMADO" },
  ];
  const audiencias = app.audienciasAgendadas("05/01/2099", "A");
  assert.equal(audiencias.length, 2);
  assert.equal(audiencias[0].hora, "13:00/14:00");
});

test("recomenda encaixe no dia e equilibra a carga entre candidatos", () => {
  const options = [];
  let selectedValue = "";
  const select = {
    get options() {
      return options;
    },
    get value() {
      return selectedValue;
    },
    set value(value) {
      selectedValue = options.some((option) => option.value === value) ? value : "";
    },
    set innerHTML(value) {
      if (value === "") {
        options.length = 0;
        selectedValue = "";
      }
    },
    appendChild(option) {
      options.push(option);
      if (options.length === 1) selectedValue = option.value;
    },
  };
  const elements = {
    entrevistadorSelect: select,
    dataInput: { value: "2099-01-05" },
    poloSelect: { value: "A" },
    timeInput: { value: "16:00" },
  };
  const app = carregarScript({
    getElementById(id) {
      return elements[id];
    },
    createElement() {
      return { style: {} };
    },
  });

  app.entrevistadoresData = [
    {
      nome: "Marina", tipo: "INTERNO", disponibilidade: "DISPONÍVEL",
      polos: "A", dias: "Segunda", qtdCancelado: 0, qtdMarcado: 0, qtdRealizado: 0,
    },
    {
      nome: "Ana", tipo: "INTERNO", disponibilidade: "DISPONÍVEL",
      polos: "A", dias: "Segunda", qtdCancelado: 0, qtdMarcado: 4, qtdRealizado: 0,
    },
    {
      nome: "Bruno", tipo: "RESIDENTE", disponibilidade: "DISPONÍVEL",
      polos: "A", dias: "Segunda", qtdCancelado: 20, qtdMarcado: 0, qtdRealizado: 0,
    },
    {
      nome: "Victor", tipo: "CAD-EXTERNO", disponibilidade: "DISPONÍVEL",
      polos: "A", dias: "Segunda", qtdCancelado: 3, qtdMarcado: 4, qtdRealizado: 8,
    },
    {
      nome: "Melissa", tipo: "CAD-EXTERNO", disponibilidade: "DISPONÍVEL",
      polos: "A", dias: "Segunda", qtdCancelado: 1, qtdMarcado: 5, qtdRealizado: 8,
    },
  ];

  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Marina");

  app.audienciasCache = [{
    id: "1",
    data: "05/01/2099",
    hora: "13:00/14:00",
    polo: "A",
    entrevistador: "Victor/Melissa",
    status: "CONFIRMADO",
  }];
  elements.timeInput.value = "";
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Victor");

  elements.timeInput.value = "16:00";
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Victor");

  app.audienciasCache.push({
    id: "3", data: "05/01/2099", hora: "10:00/11:00", polo: "A",
    entrevistador: "Victor", status: "CONFIRMADO",
  });
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Melissa");
  assert.ok(options.findIndex((o) => o.value === "Victor") <
    options.findIndex((o) => o.textContent.includes("MAIS INDICADOS")));
  select.value = "Victor";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Victor");

  app.audienciasCache[1].status = "CANCELADO, motivo";
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Victor");
  app.audienciasCache[1].status = "CONFIRMADO";

  elements.timeInput.value = "15:59";
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Marina");

  app.entrevistadoresData = [app.entrevistadoresData.find((e) => e.nome === "Victor")];
  app.audienciasCache = [app.audienciasCache[0]];
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "");
  select.value = "Victor";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Victor");

  app.entrevistadoresData = [
    { nome: "Marina", tipo: "INTERNO", disponibilidade: "DISPONÍVEL", polos: "A", dias: "Segunda", qtdCancelado: 0, qtdMarcado: 0, qtdRealizado: 0 },
    { nome: "Victor", tipo: "CAD-EXTERNO", disponibilidade: "DISPONÍVEL", polos: "A", dias: "Segunda", qtdCancelado: 3, qtdMarcado: 4, qtdRealizado: 8 },
    { nome: "Melissa", tipo: "CAD-EXTERNO", disponibilidade: "DISPONÍVEL", polos: "A", dias: "Segunda", qtdCancelado: 1, qtdMarcado: 5, qtdRealizado: 8 },
  ];
  app.audienciasCache.push({
    id: "3", data: "05/01/2099", hora: "10:00/11:00", polo: "A",
    entrevistador: "Victor", status: "CONFIRMADO",
  });
  elements.timeInput.value = "16:00";
  app.audienciasCache.push({
    id: "2", data: "05/01/2099", hora: "09:00/10:00", polo: "B",
    entrevistador: "Victor", status: "CONFIRMADO",
  });
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Melissa");

  app.entrevistadoresSelecionadosAudiencia = ["Melissa"];
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Marina");

  app.entrevistadoresSelecionadosAudiencia = [];
  app.audienciasCache = [];
  app.entrevistadoresData = [
    { nome: "Victor", qtdRealizado: 8, qtdCancelado: 3, qtdMarcado: 4 },
    { nome: "Marina", qtdRealizado: 2, qtdCancelado: 2, qtdMarcado: 3 },
    { nome: "Gustavo", qtdRealizado: 5, qtdCancelado: 1, qtdMarcado: 5 },
    { nome: "Melissa", qtdRealizado: 8, qtdCancelado: 1, qtdMarcado: 5 },
  ].map((e) => Object.assign(e, {
    tipo: "INTERNO", disponibilidade: "DISPONÍVEL", polos: "A", dias: "Segunda",
  }));
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Marina");

  app.entrevistadoresData[0].qtdRealizado = 2;
  app.entrevistadoresData[0].qtdMarcado = 3;
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Victor");

  app.entrevistadoresData = [app.entrevistadoresData[0]];
  app.audienciasCache = [
    { id: "1", data: "05/01/2099", hora: "09:00/10:00", polo: "A", entrevistador: "Victor", status: "CONFIRMADO" },
    { id: "2", data: "05/01/2099", hora: "13:00/14:00", polo: "A", entrevistador: "Victor", status: "PENDENTE" },
  ];
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "");
  assert.match(options[0].textContent, /Selecione manualmente/);

  app.modoEdicaoAudiencia = true;
  app.audienciaEmEdicao = { id: "2" };
  select.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(select.value, "Victor");
});

test("avisos de auditoria diferenciam falha de log e autor desconhecido", () => {
  const app = carregarScript();
  assert.equal(app.avisoAuditoria("Marina (m@example.com)", true), "");
  assert.match(app.avisoAuditoria("Marina (m@example.com)", false), /log completo/);
  assert.match(app.avisoAuditoria("Desconhecido ()", true), /identificar o autor/);
});

test("aba de log inexistente ou erro de sincronização produz falha explícita", async () => {
  const app = carregarScript();
  const context = {
    workbook: { worksheets: { getItemOrNullObject: () => ({ isNullObject: true }) } },
    sync: async () => {},
  };
  assert.equal(await app.registrarLog(context, "CRIAR", "Audiência", "1", "A", "B"), false);
  context.sync = async () => { throw new Error("Falha de conexão"); };
  assert.equal(await app.registrarLog(context, "CRIAR", "Audiência", "1", "A", "B"), false);
});

test("cadastro revela etapas válidas em sequência sem apagar dados; edição mantém campos visíveis", () => {
  const ids = [
    "btnSalvar", "dataInput", "timeInput", "poloSelect", "novaVaraCheck", "varaSelect",
    "varaNomeInput", "varaContatoInput", "novaCompetenciaCheck", "competenciaSelect",
    "competenciaNomeInput", "processoInput", "vitimaNomesInput", "vitimaIdadesInput",
    "adaptacaoDescricaoInput", "dataFieldGroup", "horarioFieldGroup", "entrevistadorFieldGroup",
    "varaFieldGroup", "competenciaFieldGroup", "processoFieldGroup", "vitimaFieldGroup",
    "adaptacaoFieldGroup",
  ];
  const elements = Object.fromEntries(ids.map((id) => {
    const classes = new Set();
    return [id, {
      value: "", checked: false, disabled: false,
      classList: {
        toggle(name, force) { if (force) classes.add(name); else classes.delete(name); },
        contains(name) { return classes.has(name); },
      },
    }];
  }));
  const radios = [{ value: "SIM", checked: false }, { value: "NÃO", checked: false }];
  const app = carregarScript({
    getElementById(id) { return elements[id]; },
    querySelectorAll() { return radios; },
  });
  const visivel = (id) => !elements[id].classList.contains("hidden");
  function atualizar() { app.atualizarEstadoBotao(); }
  atualizar();
  assert.equal(visivel("dataFieldGroup"), false);
  assert.equal(visivel("btnSalvar"), false);
  elements.poloSelect.value = "A";
  atualizar();
  assert.equal(visivel("dataFieldGroup"), true);
  assert.equal(visivel("horarioFieldGroup"), false);
  elements.dataInput.value = "2099-01-05";
  atualizar();
  assert.equal(visivel("horarioFieldGroup"), true);
  elements.timeInput.value = "25:00";
  atualizar();
  assert.equal(visivel("entrevistadorFieldGroup"), false);
  elements.timeInput.value = "14:00";
  atualizar();
  assert.equal(visivel("entrevistadorFieldGroup"), true);
  assert.equal(visivel("varaFieldGroup"), false);
  app.entrevistadoresSelecionadosAudiencia = ["Ana"];
  atualizar();
  assert.equal(visivel("varaFieldGroup"), true);
  elements.novaVaraCheck.checked = true;
  elements.varaNomeInput.value = "Vara";
  atualizar();
  assert.equal(visivel("competenciaFieldGroup"), false);
  elements.varaContatoInput.value = "contato";
  atualizar();
  assert.equal(visivel("competenciaFieldGroup"), true);
  elements.novaCompetenciaCheck.checked = true;
  elements.competenciaNomeInput.value = "Competência";
  atualizar();
  assert.equal(visivel("processoFieldGroup"), true);
  elements.processoInput.value = "123";
  atualizar();
  assert.equal(visivel("vitimaFieldGroup"), false);
  elements.processoInput.value = "12345678901234567890";
  atualizar();
  assert.equal(visivel("vitimaFieldGroup"), true);
  elements.vitimaNomesInput.value = "Ana";
  elements.vitimaIdadesInput.value = "8";
  atualizar();
  assert.equal(visivel("adaptacaoFieldGroup"), true);
  radios[0].checked = true;
  atualizar();
  assert.equal(visivel("btnSalvar"), false);
  elements.adaptacaoDescricaoInput.value = "Adaptação";
  atualizar();
  assert.equal(visivel("btnSalvar"), true);
  assert.equal(elements.btnSalvar.disabled, false);
  elements.timeInput.value = "";
  atualizar();
  assert.equal(visivel("varaFieldGroup"), false);
  assert.equal(elements.varaNomeInput.value, "Vara");
  elements.timeInput.value = "14:00";
  atualizar();
  assert.equal(visivel("btnSalvar"), true);
  app.modoEdicaoAudiencia = true;
  elements.poloSelect.value = "";
  atualizar();
  assert.equal(visivel("adaptacaoFieldGroup"), true);
  assert.equal(visivel("btnSalvar"), true);
  assert.equal(elements.btnSalvar.disabled, true);
});

test("edição habilita atualização apenas para mudanças válidas e avisa sobre outro processo igual", () => {
  const ids = [
    "btnSalvar", "dataInput", "timeInput", "poloSelect", "novaVaraCheck", "varaSelect",
    "varaNomeInput", "varaContatoInput", "varaContatoDisplay", "novaCompetenciaCheck",
    "competenciaSelect", "competenciaNomeInput", "processoInput", "vitimaNomesInput",
    "vitimaIdadesInput", "adaptacaoDescricaoInput", "statusSelect", "statusMotivoInput", "erroProcesso",
  ];
  const elements = Object.fromEntries(ids.map((id) => {
    const classes = new Set();
    return [id, {
      value: "", checked: false, disabled: false, textContent: "",
      classList: {
        add(name) { classes.add(name); },
        remove(name) { classes.delete(name); },
        toggle(name, force) { if (force) classes.add(name); else classes.delete(name); },
        contains(name) { return classes.has(name); },
      },
    }];
  }));
  const radios = [{ value: "SIM", checked: false }, { value: "NÃO", checked: true }];
  const app = carregarScript({
    getElementById(id) { return elements[id]; },
    querySelectorAll() { return radios; },
  });
  Object.entries({
    dataInput: "2099-01-05", timeInput: "14:00", poloSelect: "A", varaSelect: "Vara",
    varaContatoDisplay: "contato", competenciaSelect: "Criminal", processoInput: "12345678901234567890",
    vitimaNomesInput: "Ana", vitimaIdadesInput: "8", statusSelect: "CONFIRMADO",
  }).forEach(([id, value]) => { elements[id].value = value; });
  app.dadosCalendarioCarregados = true;
  app.modoEdicaoAudiencia = true;
  app.audienciaEmEdicao = { id: "001" };
  app.audienciasCache = [{ id: "001", processo: "12345678901234567890" }];
  app.entrevistadoresSelecionadosAudiencia = ["Ana"];
  app.valoresIniciaisEdicao = app.valoresAtuaisEdicao();
  app.atualizarEstadoBotao();
  assert.equal(elements.btnSalvar.disabled, true);
  assert.equal(elements.erroProcesso.classList.contains("hidden"), true);

  elements.vitimaIdadesInput.value = "9";
  app.atualizarEstadoBotao();
  assert.equal(elements.btnSalvar.disabled, false);
  elements.vitimaIdadesInput.value = "8";
  elements.statusSelect.value = "CANCELADO";
  app.atualizarEstadoBotao();
  assert.equal(elements.btnSalvar.disabled, true);
  elements.statusMotivoInput.value = "Motivo";
  app.atualizarEstadoBotao();
  assert.equal(elements.btnSalvar.disabled, false);
  elements.statusSelect.value = "CONFIRMADO";
  app.atualizarEstadoBotao();
  assert.equal(elements.btnSalvar.disabled, true);

  app.audienciasCache.push({ id: "002", processo: "1234567-89.0123.4.56.7890" });
  app.atualizarEstadoBotao();
  assert.match(elements.erroProcesso.textContent, /pode continuar/);
  elements.vitimaIdadesInput.value = "9";
  app.atualizarEstadoBotao();
  assert.equal(elements.btnSalvar.disabled, false);
  elements.processoInput.value = "123";
  app.atualizarEstadoBotao();
  assert.equal(elements.erroProcesso.classList.contains("hidden"), true);
  assert.equal(elements.btnSalvar.disabled, true);
});

test("log consolida comentários pendentes mantendo origem e destino", async () => {
  const app = carregarScript();
  const comentarios = [];
  function adicionar(dados, rowIndex) {
    const comentario = {
      content: JSON.stringify(dados), rowIndex, removido: false,
      getLocation() { return { rowIndex: this.rowIndex, columnIndex: 0, load() {} }; },
      delete() { this.removido = true; },
    };
    comentarios.push(comentario);
    return comentario;
  }
  const sheet = {
    isNullObject: false,
    load() {},
    protection: { protected: false },
    getRange(endereco) {
      if (endereco === "A:A") return { getUsedRangeOrNullObject() {
        return { load() {}, isNullObject: false, values: [["Data"], ["antigo"]] };
      } };
      if (endereco === "2:2") return { insert() { comentarios.forEach((c) => c.rowIndex++); } };
      if (endereco === "A2:F2") return { set values(_v) {} };
      throw new Error("Faixa inesperada: " + endereco);
    },
    comments: {
      load() {},
      get items() { return comentarios.filter((c) => !c.removido); },
      add(_local, conteudo) { adicionar(JSON.parse(conteudo), 1); },
    },
  };
  app.Excel = { InsertShiftDirection: { down: "down" } };
  const context = {
    workbook: { worksheets: { getItemOrNullObject() { return sheet; } } },
    sync: async () => {},
  };
  const anterior = app.estadoEventoAudiencia([
    "001", "", "", "29/01/2099", "13:00/14:00", "Polo", "Vara", "v@example.test",
    "Competência", "001", "Pessoa", "08", "NÃO", "Ana", "a@example.test", "PENDENTE",
  ]);
  const posterior = { ...anterior, entrevistador: "Bruno", emailEntrevistador: "b@example.test", hora: "15:00/16:00" };
  const final = { ...posterior, entrevistador: "Carla", emailEntrevistador: "c@example.test" };
  const antigo = adicionar({ id: "001", evento: "EDITAR_AUDIENCIA", versao: 2, registradoEm: Date.now(), antes: anterior, depois: posterior }, 2);
  const intermediario = adicionar({ id: "001", evento: "EDITAR_AUDIENCIA", versao: 2, registradoEm: Date.now(), antes: posterior, depois: final }, 1);
  const outro = adicionar({ id: "002", evento: "CRIAR_AUDIENCIA", versao: 2, registradoEm: Date.now(), antes: null, depois: anterior }, 3);
  const payload = { id: "001", evento: "EDITAR_AUDIENCIA", versao: 2, registradoEm: Date.now(), antes: posterior, depois: final };
  assert.equal(await app.registrarLog(context, "EDITAR", "Audiência", "001", "Autor", "", payload), true);
  assert.equal(antigo.removido, true);
  assert.equal(intermediario.removido, true);
  assert.equal(outro.removido, false);
  const resultado = JSON.parse(comentarios.at(-1).content);
  assert.equal(resultado.antes.entrevistador, "Ana");
  assert.equal(resultado.depois.entrevistador, "Carla");
  assert.equal(resultado.trocaEntrevistador.de, "Ana");
  assert.equal(resultado.trocaEntrevistador.para, "Carla");
  assert.equal(resultado.emailDe, "a@example.test");
  assert.deepEqual(resultado.camposAlterados, ["hora", "entrevistador", "emailEntrevistador"]);
  assert.equal(resultado.origemDesconhecida, false);
  assert.equal(resultado.notificacoes.filter((m) => m.canal === "TEAMS").length, 1);
  assert.equal(resultado.notificacoes.find((m) => m.canal === "TEAMS").para, "c@example.test");
  assert.equal(resultado.notificacoes.find((m) => m.para === "a@example.test").assunto.includes("SAIU DE PAUTA"), true);
  assert.equal(resultado.notificacoes.some((m) => m.para === "b@example.test"), false);

  const criacao = adicionar({ id: "003", evento: "CRIAR_AUDIENCIA", versao: 2, registradoEm: Date.now(), antes: null, depois: anterior }, 5);
  const editarCriacao = { id: "003", evento: "EDITAR_AUDIENCIA", versao: 2, registradoEm: Date.now(), antes: anterior, depois: final };
  assert.equal(await app.registrarLog(context, "EDITAR", "Audiência", "003", "Autor", "", editarCriacao), true);
  assert.equal(criacao.removido, true);
  assert.equal(JSON.parse(comentarios.at(-1).content).evento, "CRIAR_AUDIENCIA");
  assert.equal(JSON.parse(comentarios.at(-1).content).antes, null);

  const velho = adicionar({ id: "005", evento: "EDITAR_AUDIENCIA", versao: 2, registradoEm: Date.now() - 6 * 60 * 1000, antes: anterior, depois: posterior }, 6);
  assert.equal(await app.registrarLog(context, "EDITAR", "Audiência", "005", "Autor", "", {
    id: "005", evento: "EDITAR_AUDIENCIA", versao: 2, antes: posterior, depois: final,
  }), true);
  assert.equal(velho.removido, false);
  assert.equal(JSON.parse(comentarios.at(-1).content).antes.entrevistador, "Bruno");

  const legadoSemHora = adicionar({ id: "004", evento: "EDITAR_AUDIENCIA", versao: 2, antes: anterior, depois: posterior }, 7);
  assert.equal(await app.registrarLog(context, "EDITAR", "Audiência", "004", "Autor", "", {
    id: "004", evento: "EDITAR_AUDIENCIA", versao: 2, antes: posterior, depois: final,
  }), true);
  assert.equal(legadoSemHora.removido, false);
  assert.equal(JSON.parse(comentarios.at(-1).content).antes.entrevistador, "Bruno");

  const dadosIncompletos = { ...anterior, entrevistador: "Ana/Bruno", emailEntrevistador: "a@example.test" };
  assert.equal(await app.registrarLog(context, "CRIAR", "Audiência", "006", "Autor", "", {
    id: "006", evento: "CRIAR_AUDIENCIA", versao: 2, antes: null, depois: dadosIncompletos,
    camposAlterados: app.camposAlteradosEvento(null, dadosIncompletos),
  }), false);
  const erro = JSON.parse(comentarios.at(-1).content);
  assert.match(erro.erroNotificacoes, /não correspondem/);
  assert.equal(erro.notificacoes.length, 0);
});

test("notificações distinguem pendência, confirmação, cancelamento e realização", () => {
  const app = carregarScript();
  assert.equal(app.salaAssunto("NUDECA Praça da Bandeira"), "SALA PRAÇA DA BANDEIRA");
  const atual = {
    data: "29/01/2099", hora: "13:00/14:00", polo: "Polo", vara: "Vara",
    contatoVara: "vara@example.test", competencia: "Criminal", processo: "123",
    vitimas: "Pessoa A/Pessoa B", idades: "8/9", adaptacao: "NÃO",
    entrevistador: "Ana/Bruno", emailEntrevistador: "ana@example.test/bruno@example.test", status: "PENDENTE"
  };
  const evento = { evento: "CRIAR_AUDIENCIA", antes: null, depois: atual, camposAlterados: [] };
  const pendentes = app.prepararNotificacoesAudiencia(evento);
  assert.equal(pendentes.length, 3);
  assert.equal(pendentes[0].para, "vara@example.test");
  assert.equal(pendentes[0].cc.length, 0);
  assert.equal(pendentes.filter((m) => m.canal === "TEAMS").length, 2);
  assert.equal(pendentes.every((m) => m.anexos.length === 0), true);
  assert.equal(pendentes[0].assunto, "AGENDAMENTO DEPOIMENTO ESPECIAL - SALA POLO");
  assert.match(pendentes[0].corpoHtml, /Dados da audiência/);
  assert.match(pendentes[0].corpoHtml, /Atenciosamente/);

  const confirmado = { ...atual, status: "CONFIRMADO" };
  const mensagens = app.prepararNotificacoesAudiencia({ ...evento, depois: confirmado });
  assert.equal(mensagens[0].cc.length, 2);
  assert.equal(mensagens[0].anexos.length, 0);
  assert.equal(mensagens[1].anexos.length, 2);
  assert.match(mensagens[1].corpoHtml, /Bruno/);
  assert.match(mensagens[1].anexos[0].conteudoHtml, /Pessoa A/);
  assert.doesNotMatch(mensagens[1].anexos[0].conteudoHtml, /Pessoa B/);
  assert.match(mensagens[1].anexos[0].conteudoHtml, /ENTREVISTADOR \(A\): Ana/);
  assert.match(mensagens[2].anexos[0].conteudoHtml, /ENTREVISTADOR \(A\): Bruno/);
  assert.match(mensagens[1].anexos[0].conteudoHtml, /onload="window\.print\(\)"/);
  assert.match(mensagens[1].anexos[0].conteudoHtml, /logotipo%20tribunal\.png/);
  assert.match(mensagens[1].anexos[0].conteudoHtml, /CIDADE POLO, 29 de janeiro de 2099/);

  const idadeAlterada = { ...atual, idades: "8/10" };
  const atualizacaoPendente = app.prepararNotificacoesAudiencia({
    evento: "EDITAR_AUDIENCIA", antes: atual, depois: idadeAlterada, camposAlterados: ["idades"]
  });
  assert.equal(atualizacaoPendente.length, 3);
  assert.equal(atualizacaoPendente.every((m) => m.canal === "EMAIL" && m.anexos.length === 0), true);
  assert.match(atualizacaoPendente[0].corpoHtml, /8\/9 → 8\/10/);
  assert.match(atualizacaoPendente[0].corpoHtml, /<table role="presentation"/);
  assert.match(atualizacaoPendente[0].corpoHtml, /Pessoa A \(8 anos\); Pessoa B \(10 anos\)/);
  assert.match(atualizacaoPendente[0].corpoHtml, /Necessária adaptação/);
  assert.match(atualizacaoPendente[1].corpoHtml, /Necessária adaptação/);

  const troca = { ...atual, entrevistador: "Ana/Carla", emailEntrevistador: "ana@example.test/carla@example.test" };
  assert.equal(app.statusAposTrocaEntrevistador("PENDENTE", "PENDENTE", "Ana/Bruno", "Ana/Carla"), "CONFIRMADO");
  assert.equal(app.statusAposTrocaEntrevistador("CONFIRMADO", "CONFIRMADO", "Ana/Bruno", "Ana/Carla"), "CONFIRMADO");
  assert.equal(app.statusAposTrocaEntrevistador("PENDENTE", "CANCELADO", "Ana/Bruno", "Ana/Carla"), "CANCELADO");
  assert.equal(app.statusAposTrocaEntrevistador("PENDENTE", "PENDENTE", "Ana/Bruno", "Ana/Bruno"), "PENDENTE");
  const mensagensTroca = app.prepararNotificacoesAudiencia({
    evento: "EDITAR_AUDIENCIA", antes: atual, depois: troca,
    camposAlterados: ["entrevistador", "emailEntrevistador"]
  });
  assert.equal(mensagensTroca.filter((m) => m.canal === "TEAMS").length, 1);
  assert.equal(mensagensTroca.find((m) => m.canal === "TEAMS").para, "carla@example.test");
  assert.equal(mensagensTroca.filter((m) => m.para === "carla@example.test").length, 2);
  assert.equal(mensagensTroca.filter((m) => m.para === "ana@example.test").length, 1);
  assert.match(mensagensTroca.find((m) => m.para === "bruno@example.test").corpoHtml, /saiu de sua pauta/);
  assert.equal(mensagensTroca.every((m) => m.anexos.length === 0), true);
  assert.doesNotMatch(mensagensTroca.find((m) => m.para === "carla@example.test" && m.canal === "TEAMS").corpoHtml, /Bruno/);
  assert.doesNotMatch(mensagensTroca.find((m) => m.para === "carla@example.test" && m.canal === "EMAIL").corpoHtml, /Bruno/);

  const trocaConfirmada = { ...troca, status: "CONFIRMADO" };
  const notificacoesTrocaConfirmada = app.prepararNotificacoesAudiencia({
    evento: "EDITAR_AUDIENCIA", antes: atual, depois: trocaConfirmada,
    camposAlterados: ["entrevistador", "emailEntrevistador", "status"]
  });
  const mensagemNovaEntrevistadora = notificacoesTrocaConfirmada.find((m) => m.para === "carla@example.test");
  assert.equal(notificacoesTrocaConfirmada.some((m) => m.canal === "TEAMS"), false);
  assert.equal(mensagemNovaEntrevistadora.anexos.length, 2);
  assert.doesNotMatch(mensagemNovaEntrevistadora.corpoHtml, /Bruno/);
  assert.doesNotMatch(mensagemNovaEntrevistadora.anexos[0].conteudoHtml, /Bruno/);

  const atualizacaoConfirmada = app.prepararNotificacoesAudiencia({
    evento: "EDITAR_AUDIENCIA", antes: confirmado,
    depois: { ...confirmado, idades: "8/10" }, camposAlterados: ["idades"]
  });
  assert.equal(atualizacaoConfirmada.every((m) => m.canal === "EMAIL"), true);
  assert.equal(atualizacaoConfirmada[0].anexos.length, 0);
  assert.match(atualizacaoConfirmada[0].corpoHtml, /<table role="presentation"/);
  assert.match(atualizacaoConfirmada[0].corpoHtml, /8\/9 → 8\/10/);
  assert.equal(atualizacaoConfirmada[1].anexos.length, 2);
  assert.equal(atualizacaoConfirmada[2].anexos.length, 2);

  const mudou = { ...confirmado, vitimas: "Pessoa & <A>/Pessoa B" };
  const atualizacoes = app.prepararNotificacoesAudiencia({
    evento: "EDITAR_AUDIENCIA", antes: confirmado, depois: mudou, camposAlterados: ["vitimas"]
  });
  assert.match(atualizacoes[1].anexos[0].conteudoHtml, /Pessoa &amp; &lt;A&gt;/);
  assert.equal(atualizacoes[1].anexos.length, 2);

  const cancelado = { ...confirmado, status: "CANCELADO, motivo informado" };
  const cancelamentos = app.prepararNotificacoesAudiencia({
    evento: "EDITAR_AUDIENCIA", antes: confirmado, depois: cancelado, camposAlterados: ["status"]
  });
  assert.equal(cancelamentos.length, 3);
  assert.equal(cancelamentos.every((m) => m.canal === "EMAIL" && m.anexos.length === 0), true);
  assert.match(cancelamentos[0].corpoHtml, /motivo informado/);
  assert.equal(app.prepararNotificacoesAudiencia({
    evento: "EDITAR_AUDIENCIA", antes: confirmado, depois: { ...confirmado, status: "REALIZADO" }, camposAlterados: ["status"]
  }).length, 0);
});

test("notificações não associam emails a nomes quando os dados estão incompletos", () => {
  const app = carregarScript();
  const estado = {
    contatoVara: "vara@example.test", status: "CONFIRMADO", entrevistador: "Ana/Bruno",
    emailEntrevistador: "bruno@example.test", vitimas: "Pessoa", idades: "8"
  };
  assert.throws(() => app.prepararNotificacoesAudiencia({
    evento: "CRIAR_AUDIENCIA", antes: null, depois: estado, camposAlterados: []
  }), /não correspondem/);
});
