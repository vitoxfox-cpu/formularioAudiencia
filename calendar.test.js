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

test("sorteio dos zerados é estável e respeita encaixe, RCM e restrições da Vara", () => {
  const options = [];
  let value = "";
  const sel = {
    get options() { return options; },
    get value() { return value; },
    set value(v) { value = options.some((o) => o.value === v) ? v : ""; },
    set innerHTML(v) { if (!v) { options.length = 0; value = ""; } },
    appendChild(o) { options.push(o); if (options.length === 1) value = o.value; },
  };
  const elements = {
    entrevistadorSelect: sel, dataInput: { value: "2099-01-05" },
    poloSelect: { value: "A" }, timeInput: { value: "16:00" },
    novaVaraCheck: { checked: false }, varaSelect: { value: "Vara 1" },
  };
  const app = carregarScript({
    getElementById(id) { return elements[id]; },
    createElement() { return { style: {} }; },
  });
  app.entrevistadoresData = ["Ana", "Bruno", "Carla"].map((nome) => ({
    nome, tipo: "INTERNO", disponibilidade: "DISPONÍVEL", polos: "A", dias: "Segunda",
    qtdRealizado: 0, qtdCancelado: 0, qtdMarcado: 0,
  }));
  app.ordemSorteioEntrevistadores = { Ana: 0.9, Bruno: 0.1, Carla: 0.5 };
  app.atualizarSelectEntrevistador();
  assert.equal(sel.value, "Bruno");
  sel.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(sel.value, "Bruno");
  app.entrevistadoresRejeitados = ["Bruno"];
  app.restricoesVara = [{ nome: "Carla", vara: "Vara 1", ativa: true }];
  sel.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(sel.value, "Ana");
  elements.varaSelect.value = "Vara 2";
  sel.value = "";
  app.atualizarSelectEntrevistador();
  assert.equal(sel.value, "Carla");
});

test("restrições são verificadas novamente e permitem confirmação explícita", async () => {
  const app = carregarScript();
  app.entrevistadoresSelecionadosAudiencia = ["Ana"];
  app.lerRestricoesVara = async () => [{ nome: "ANA", vara: "Vara 1", ativa: true }];
  let mensagem = "";
  app.window.confirm = (texto) => { mensagem = texto; return false; };
  assert.equal(await app.validarRestricoesAntesDeSalvar({}, "Vara 1"), false);
  assert.match(mensagem, /Ana/);
  app.window.confirm = () => true;
  assert.equal(await app.validarRestricoesAntesDeSalvar({}, "Vara 1"), true);
  app.alteracoesRestricoes = [{ nome: "Ana", vara: "Vara 1", ativa: false }];
  app.window.confirm = () => { throw new Error("Não deveria solicitar confirmação"); };
  assert.equal(await app.validarRestricoesAntesDeSalvar({}, "Vara 1"), true);
  app.exibirMensagem = (texto) => { mensagem = texto; };
  assert.equal(await app.validarRestricoesAntesDeSalvar({}, "Vara 2"), false);
  assert.match(mensagem, /outra Vara/);
});

test("falhas ao gravar restrições e logs não parecem sucesso completo", async () => {
  const app = carregarScript();
  app.alteracoesRestricoes = [{ nome: "Ana", vara: "Vara 1", ativa: true, justificativa: "Confirmada" }];
  app.gravarRestricoesVara = async () => { throw new Error("Falha de conexão"); };
  assert.match(await app.salvarRestricoesPendentes({}, "Autor", "123"), /audiência já foi salva/);
  assert.equal(app.alteracoesRestricoes.length, 1);
  app.gravarRestricoesVara = async () => {};
  app.registrarLog = async () => false;
  assert.match(await app.salvarRestricoesPendentes({}, "Autor", "123"), /log delas falhou/);
  assert.equal(app.alteracoesRestricoes.length, 0);
});

test("restrições são registradas em tabela separada e podem ser removidas", async () => {
  const app = carregarScript();
  const rows = [];
  let existe = false;
  const sheet = {
    load() {},
    get isNullObject() { return !existe; },
    getRange(address) {
      if (address === "A1:G1") {
        return {
          load() {},
          get values() { return [rows[0] || []]; },
          set values(v) { rows[0] = v[0]; },
        };
      }
      assert.equal(address, "A:G");
      return { getUsedRangeOrNullObject() {
        return {
          load() {},
          get isNullObject() { return rows.length === 0; },
          get values() { return rows; },
          rowIndex: 0,
          get rowCount() { return rows.length; },
        };
      } };
    },
    getRangeByIndexes(start, column, count, width) {
      assert.equal(column, 0);
      assert.equal(width, 7);
      return { set values(values) {
        assert.equal(values.length, count);
        values.forEach((row, i) => { rows[start + i] = row; });
      } };
    },
  };
  const context = {
    workbook: { worksheets: {
      getItemOrNullObject() { return sheet; },
      add() { existe = true; return sheet; },
    } },
    async sync() {},
  };
  assert.equal((await app.lerRestricoesVara(context)).length, 0);
  app.alteracoesRestricoes = [{ nome: "Ana", vara: "Vara 1", ativa: true, justificativa: "Confirmada" }];
  await app.gravarRestricoesVara(context, "Usuário", "123");
  assert.equal(rows[1][6], "Confirmada");
  assert.equal(app.restricaoAtiva("ana", "vara 1", await app.lerRestricoesVara(context)), true);
  app.alteracoesRestricoes = [{ nome: "Ana", vara: "Vara 1", ativa: false, justificativa: "Revisão" }];
  await app.gravarRestricoesVara(context, "Usuário", "124");
  assert.equal(app.restricaoAtiva("ana", "vara 1", await app.lerRestricoesVara(context)), false);
  rows[2][2] = "ESTADO INVÁLIDO";
  await assert.rejects(() => app.lerRestricoesVara(context), /Estado inválido/);
});

test("sugerir outro rejeita somente o entrevistador escolhido e atualiza o formulário", () => {
  const elements = {
    novaVaraCheck: { checked: false }, varaSelect: { value: "Vara 1" },
    entrevistadorSelect: { value: "Ana" },
  };
  const app = carregarScript({ getElementById(id) { return elements[id]; } });
  app.entrevistadoresSelecionadosAudiencia = ["Ana", "Bruno"];
  app.renderizarChipsEntrevistadores = () => {};
  app.renderizarRejeitadosAudiencia = () => {};
  app.atualizarSelectEntrevistador = () => { elements.entrevistadorSelect.value = "Carla"; };
  app.onEntrevistadorSelectChange = () => {};
  app.sugerirOutroEntrevistador();
  assert.deepEqual(Array.from(app.entrevistadoresRejeitados), ["Ana"]);
  assert.deepEqual(Array.from(app.entrevistadoresSelecionadosAudiencia), ["Bruno"]);
  assert.equal(elements.entrevistadorSelect.value, "Carla");
});
