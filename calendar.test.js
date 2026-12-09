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

test("eventos opcionais registram estados anteriores e posteriores sem afetar o fluxo atual", async () => {
  const app = carregarScript();
  const cabecalho = ["IdEvento", "IdAudiencia", "Tipo", "Momento", "Autor", "Antes", "Depois", "CamposAlterados"];
  const linhas = [];
  const tabela = {
    getHeaderRowRange: () => ({ load() {}, values: [cabecalho] }),
    rows: { add(_index, valores) { linhas.push(...valores); } },
  };
  const context = {
    workbook: { tables: { getItem(nome) { assert.equal(nome, "EventosAudiencia"); return tabela; } } },
    sync: async () => {},
  };
  const anterior = app.estadoEventoAudiencia([
    "001", "", "", "29/01/2099", "13:00/14:00", "Polo", "Vara", "v@example.test",
    "Competência", "001", "Pessoa", "08", "NÃO", "Ana", "a@example.test", "PENDENTE",
  ]);
  const posterior = { ...anterior, entrevistador: "Bruno", emailEntrevistador: "b@example.test", hora: "15:00/16:00" };
  assert.equal(await app.registrarEventoAudiencia({}, "001", "Autor", anterior, posterior), true);
  assert.equal(linhas.length, 0);
  app.ATIVAR_REGISTRO_EVENTOS = true;
  app.window.crypto = { getRandomValues(array) { array.fill(123); } };
  assert.equal(await app.registrarEventoAudiencia(context, "001", "Autor", anterior, anterior), true);
  assert.equal(linhas.length, 0);
  assert.equal(await app.registrarEventoAudiencia(context, "001", "Autor", anterior, posterior), true);
  assert.equal(linhas[0][1], "001");
  assert.equal(linhas[0][2], "EDITAR");
  assert.equal(JSON.parse(linhas[0][5]).entrevistador, "Ana");
  assert.equal(JSON.parse(linhas[0][6]).entrevistador, "Bruno");
  assert.deepEqual(JSON.parse(linhas[0][7]), ["hora", "entrevistador", "emailEntrevistador"]);
  cabecalho[0] = "inválido";
  assert.equal(await app.registrarEventoAudiencia(context, "001", "Autor", null, posterior), false);
  assert.match(app.avisoEventoAudiencia(false), /a audiência foi salva/i);
});
