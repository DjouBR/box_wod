function doGet() {
  var template = HtmlService.createTemplateFromFile("index");
  return template.evaluate()
    .setTitle("App WOD for All")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getValorA2() {
  var ss = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1PO9H-kUr1DfhsGolFg1mbdAa3xAldfba-6RdBaZyy5I/edit");
var sheet = ss.getSheetByName("DADOS EMPRESA");
  var valorA2 = sheet.getRange("A2").getValue();
  return valorA2;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

//var planilha = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1cXv6deX5YyX4l0B6KsLUz03XipxDB-NSanUOFmr-TWk/edit");
var planilha = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1Q4vlTaS_wMkOU1b13oeIFHjf8OqJWbOc3qJvbfpTeGw/edit");
var sheet = planilha.getSheetByName("Cópia de Prog Agenda");
var sheetdados = planilha.getSheetByName("Dados");
//var presencasAula1 = planilha.getSheetByName("LISTA PRESENÇA TODOS HORÁRIOS AULA 1");
//var presencasAula2 = planilha.getSheetByName("LISTA PRESENÇA TODOS HORÁRIOS AULA 2");
var sheetModalidades = planilha.getSheetByName("MODALIDADES");
var sheetEstatistica = planilha.getSheetByName("ESTATISTICAS");
var sheetCheckins = planilha.getSheetByName("TODOS CHECKINS");

    
var planfinan = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1Lu60kzt9pVtHonOPKnZUvHHgkRRkSNgai8VH48NKOeM/edit");
var sheetPlanos = planfinan.getSheetByName("PLANOS");
var planAluno = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1s2dsO3QylSKNP09ERxSui9fzJJuRjLqt4sOlnbP0-xs/edit");
  var sheetAlunoFinanceiro = planAluno.getSheetByName("ALUNO FINANCEIRO");




function obterDadosPlanilha(praOndeVaiGrade, codAluno, tipoUsuario) {
  //var ss = SpreadsheetApp.getActiveSpreadsheet();
//    praOndeVaiGrade = "checkin";
//     tipoUsuario = "USUARIO";
//  codAluno = "0OWaZ3dsrNltd7KNMbjV";
  console.log(tipoUsuario);
  var sheetAulas = sheet; // Adapte para o nome correto da planilha de aulas
sheetAulas.getRange("A10").setValue(new Date());
  // Obter dados das aulas
  var aulas = obterDadosAulas(sheetAulas, praOndeVaiGrade);

  // Verificar e filtrar dados se praOndeVaiGrade for 'checkin' e o tipo de usuário for 'USUARIO'
  if (praOndeVaiGrade === 'checkin' && tipoUsuario === 'USUARIO') {
    // Obter o plano do aluno
    var planoAluno = obterPlanoAluno(sheetAlunoFinanceiro, codAluno);

    // Obter as modalidades incluídas no plano do aluno
    var modalidadesPermitidas = obterModalidadesPermitidas(sheetPlanos, planoAluno);

    // Filtrar dados das aulas com base no plano do aluno
    aulas = filtrarAulasPorPlano(aulas, modalidadesPermitidas);
  }
Logger.log(aulas);
  return aulas;
}

function obterPlanoAluno(plani, codAluno) {
  var data = plani.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] === codAluno) { // Supondo que a coluna COD ALUNO é a segunda (índice 1)
      return data[i][2]; // Supondo que a coluna QUAL PLANO é a terceira (índice 2)
    }
  }
  return null;
}

function obterModalidadesPermitidas(plani, plano) {
  var data = plani.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === plano) { // Supondo que a coluna TIPO PLANOS é a primeira (índice 0)
      return data[i][2].split(';'); // Supondo que a coluna MODALIDADES INCLUIDAS é a terceira (índice 2)
    }
  }
  return [];
}

function obterDadosAulas(plani, praOndeVaiGrade) {
  var ultimaLinha = 0;
  var colRange = "";

  if (praOndeVaiGrade === 'checkin') {
    colRange = "BV:BV";
  } else if (praOndeVaiGrade === 'presenca') {
    colRange = "CA:CA";
  }

  ultimaLinha = plani.getRange(colRange).getValues().flat().filter(String).length;

  if (ultimaLinha > 1) {
    var range = (praOndeVaiGrade === 'checkin') ? "BV2:BZ" : "CA2:CG";
    return plani.getRange(range + ultimaLinha).getValues();
  } else {
    Logger.log("Nenhuma aula programada!");
    return [];
  }
}

function filtrarAulasPorPlano(aulas, modalidadesPermitidas) {
  return aulas.filter(function(aula) {
    return modalidadesPermitidas.includes(aula[4]); // Supondo que a coluna MODALIDADE é a quinta (índice 4)
  });
}







// FUNÇÃO ANTIGA FUNCIONANDO
// function obterDadosPlanilha(praOndeVaiGrade) {
//   //var planilha = SpreadsheetApp.getActiveSpreadsheet();
//   //var sheet = planilha.getSheetByName("Página1");

//   if (praOndeVaiGrade === 'checkin') {
//     var ultimaLinha = sheet.getRange("BV:BV").getValues().flat().filter(String).length;

//     // Verificar se há dados na planilha
//     if (ultimaLinha > 1) {
//       var valores = sheet.getRange("BV2:BZ" + ultimaLinha).getValues();
//       Logger.log(valores);
//       return valores;
//     } else {
//       Logger.log("Nenhuma aula programada!");
//       return [];
//     }
//   } else if (praOndeVaiGrade === 'presenca') {
//     var ultimaLinha = sheet.getRange("CA:CA").getValues().flat().filter(String).length;

//     // Verificar se há dados na planilha
//     if (ultimaLinha > 1) {
//       var valores = sheet.getRange("CA2:CG" + ultimaLinha).getValues();
//       Logger.log(valores);
//       return valores;
//     } else {
//       Logger.log("Nenhuma aula programada!");
//       return [];
//     }
//   }
// }

function criarHTMLParaGradePresenca(dadosDia, fazendodia) {
  var html = "";
  var row_number = 0;
  // Mapear as cores para as condições específicas (pode ser ajustado conforme necessário)
  // html += '<div class="w3-container w3-verde-preto w3-round-xlarge w3-margin-bottom">';
  //   html += '<h3>' + fazendodia + '</h3>'; // Valor da coluna A
  //   html += '</div>';

  dadosDia.forEach(function (linha) {
    html += '<div class="w3-third ">';
    html += '<div id="horarioPresenca"' + row_number + '" class="w3-container w3-margin-bottom w3-round-xxlarge ' + linha[5] + ' w3-padding-16 w3-center w3-sans-serif" onclick="myFunction("divAlunosPresentes"' + row_number + ')">';
    html += '<div class="w3-row">';
    html += '<div class="w3-col s4"><i class="fa fa-calendar w3-large" style="margin-right: 8px"></i><span>' + linha[0] + '</span></div>';
    html += '<div class="w3-col s4"><i class="fa fa-clock-o w3-large" style="margin-right: 8px"></i><span>' + linha[1] + '</span></div>';
    html += '<div class="w3-col s4"><i class="fa-solid fa-user-group w3-large" style="margin-right: 8px"></i><span>' + linha[4] + '</span></div>';
    html += '</div>';
    html += '<div class="w3-row w3-margin-top">';
    html += '<div class="w3-col s6 w3-center"><i class="fa-regular fa-hashtag w3-large" style="margin-right: 8px"></i><span>' + linha[3] + '</span></div>';
    html += '<div class="w3-col s6 w3-center"><i class="fa-regular fa-address-card w3-large" style="margin-right: 8px"></i><span>' + linha[6] + '</span></div>';
    html += '</div>';
    html += '</div>';
    html += '<div id="divAlunosPresentes"' + row_number + '" class="w3-hide">';
    html += '</div>';
    row_number++;
  });

  return html;
}

// <div id="AlunosCOM" class="w3-hide">

//   <ul class="w3-ul w3-card-4 w3-round-xlarge w3-margin-bottom">
//     <li class="w3-bar ">
//       <div class="w3-col s9 m9 l9">
//       <img src="img_avatar2.png" class="w3-bar-item w3-circle w3-hide-small w3-stretch" style="width:70px">
//       <div class="w3-bar-item">
//         <span class="w3-medium">Cesar Henrique</span>
//       </div>
//     </div>
//       <div class="w3-col s1 m1 l1">
//         <i id="thumbsUp1" class="fa-regular fa-thumbs-up w3-xlarge w3-text-green" onclick="toggleThumbsUp(1)"></i>
//         </div>
//         <div class="w3-col s1 m1 l1">
//         <i id="thumbsDown1" class="fa-regular fa-thumbs-down w3-xlarge w3-text-red" onclick="toggleThumbsDown(1)"></i>
//       </div>
//       <div class="w3-col s1 m1 l1">
//         <i id="thumbsDown1" class="fa-regular fa-face-thinking w3-xlarge w3-text-yellow" onclick="toggleThumbsDown(1)"></i>
//       </div>

//     </li>
//     <li class="w3-bar ">
//       <div class="w3-col s8 m8 l8">
//       <img src="img_avatar2.png" class="w3-bar-item w3-circle w3-hide-small" style="width:70px">
//       <div class="w3-bar-item">
//         <span class="w3-medium">Mike crossifirt</span>
//       </div>
//     </div>
//       <div class="w3-col s2 m2 l2">
//         <i id="thumbsUp2" class="fa-regular fa-thumbs-up w3-xlarge w3-text-green" onclick="toggleThumbsUp(2)"></i>
//         </div>
//         <div class="w3-col s2 m2 l2">
//         <i id="thumbsDown2" class="fa-regular fa-thumbs-down w3-xlarge w3-text-red" onclick="toggleThumbsDown(2)"></i>
//       </div>

//     </li>
//   </ul>
//   </div>

// </div>

function alunosNaAula(horario, dia, planilhaNome) {
  //var horario = "07H00"
  //var dia = "02/08";
  //var planilhaNome = "PRESENÇA AULA 2";
  //var planilha = SpreadsheetApp.getActiveSpreadsheet();
  //var sheet = planilha.getSheetByName("Página1");
  Logger.log(horario);
  console.log(horario);
  var sheetAula = planilha.getSheetByName(planilhaNome);
  Logger.log("esse é vairavel planilhanome " + planilhaNome);
  Logger.log("esse é vairavel sheetaula " + sheetAula);
  var diaQVaiSerAula = sheetAula.getRange("B2").getValue();

  Logger.log("esse é vairavel dia q vai ser " + diaQVaiSerAula);
  Logger.log(dia);
  console.log(dia);
  if (diaQVaiSerAula === dia) {
    var dados = sheetAula.getRange("B3:AM53").getValues();
  } else {
    var dados = sheetAula.getRange("B71:AM121").getValues();
  }
  Logger.log(dados);
  var alunosNaAula = [];

  // Verificar se o critério de pesquisa está presente em alguma coluna
  for (var coluna = 0; coluna < dados[0].length; coluna++) {
    var cabecalho = dados[0][coluna].toString().toLowerCase();
    if (cabecalho.includes(horario.toString().toLowerCase())) {
      // Se o critério de pesquisa for encontrado em uma coluna, armazenar os valores na variável carregar
      for (var linha = 1; linha < dados.length; linha++) {
        alunosNaAula.push(dados[linha][coluna]); // Adiciona os valores da coluna atual
        if (coluna < dados[0].length - 1) { // Verifica se é possível obter a próxima coluna (à direita)
          alunosNaAula.push(dados[linha][coluna + 1]); // Adiciona os valores da próxima coluna (à direita)
        }
      }
      // Verificar se a array carregar está vazia

      var todosVazios = true;
      for (var i = 0; i < alunosNaAula.length; i++) {
        if (alunosNaAula[i] !== '') {
          todosVazios = false;
          break;
        }
      }

      if (todosVazios) {
        Logger.log("resultado de não ter alunos = " + alunosNaAula);
        return ["Não há alunos!"];
      }
      //if (alunosNaAula.length === 0) {
      //  return ["Não há alunos"];
      //}
      Logger.log(alunosNaAula[0]);
      Logger.log(alunosNaAula[1]);
      Logger.log(alunosNaAula[2]);
      Logger.log(alunosNaAula[3]);
      Logger.log(alunosNaAula[4]);
      Logger.log(alunosNaAula[5]);
      Logger.log(alunosNaAula);
      return alunosNaAula;
    }
  }

  // Se o critério de pesquisa não for encontrado em nenhuma coluna, retornar "Não foi possível"
  return ["Não encontrado!"];
  //Logger.log(alunosNaAula);
  //return alunosNaAula;

}
function alunosNaEspera(horario, dia, planilhaNome) {
  //var horario = "07H00"
  //var dia = "02/08";
  //var planilhaNome = "PRESENÇA AULA 2";
  var sheetAula = planilha.getSheetByName(planilhaNome);
  var diaQVaiSerAula = sheetAula.getRange("B2").getValue();
  if (diaQVaiSerAula === dia) {
    var dados = sheetAula.getRange("B56:AM66").getValues();
  } else {
    var dados = sheetAula.getRange("B124:AM134").getValues();
  }
  var alunosNaEspera = [];
  // Verificar se o critério de pesquisa está presente em alguma coluna
  for (var coluna = 0; coluna < dados[0].length; coluna++) {
    var cabecalho = dados[0][coluna].toString().toLowerCase();
    if (cabecalho.includes(horario.toString().toLowerCase())) {
      // Se o critério de pesquisa for encontrado em uma coluna, armazenar os valores na variável carregar
      for (var linha = 1; linha < dados.length; linha++) {
        alunosNaEspera.push(dados[linha][coluna]);
      }
      // Verificar se a array carregar está vazia

      var todosVazios = true;
      for (var i = 0; i < alunosNaEspera.length; i++) {
        if (alunosNaEspera[i] !== '') {
          todosVazios = false;
          break;
        }
      }

      if (todosVazios) {
        Logger.log("resultado de não ter alunos = " + alunosNaEspera);
        return ["Não há alunos!"];
      }
      //if (alunosNaEspera.every(function(element) { return element === ''; })) {
      //if (alunosNaEspera.length === 0) {
      //  Logger.log("resultado de não ter alunos = " + alunosNaEspera);

      //  return ["Não há alunos"];
      //}
      Logger.log(alunosNaEspera);
      return alunosNaEspera;
    }
  }

  // Se o critério de pesquisa não for encontrado em nenhuma coluna, retornar "Não foi possível"
  return ["Não encontrado!"];
}



function alunosDiaSeguinte(horario, planilhaNome) {
  //  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  //  var sheet = planilha.getSheetByName("Página1");
  var sheetAula = planilha.getSheetByName(planilhaNome);
  var dados = sheetAula.getRange("B65:T70").getValues();
  var alunosDiaSeguinte = [];
  // Verificar se o critério de pesquisa está presente em alguma coluna
  for (var coluna = 0; coluna < dados[0].length; coluna++) {
    var cabecalho = dados[0][coluna].toString().toLowerCase();
    if (cabecalho.includes(horario.toString().toLowerCase())) {
      // Se o critério de pesquisa for encontrado em uma coluna, armazenar os valores na variável carregar
      for (var linha = 1; linha < dados.length; linha++) {
        alunosDiaSeguinte.push(dados[linha][coluna]);
      }
      // Verificar se a array carregar está vazia

      var todosVazios = true;
      for (var i = 0; i < alunosDiaSeguinte.length; i++) {
        if (alunosDiaSeguinte[i] !== '') {
          todosVazios = false;
          break;
        }
      }

      if (todosVazios) {
        Logger.log("resultado de não ter alunos = " + alunosDiaSeguinte);
        return ["Não há alunos!"];
      }
      //if (alunosDiaSeguinte.every(function(element) { return element === ''; })) {
      //if (alunosDiaSeguinte.length === 0) {
      //  Logger.log("resultado de não ter alunos = " + alunosDiaSeguinte);

      //  return ["Não há alunos"];
      //}
      Logger.log(alunosDiaSeguinte);
      return alunosDiaSeguinte;
    }
  }

  // Se o critério de pesquisa não for encontrado em nenhuma coluna, retornar "Não foi possível"
  return ["Não encontrado!"];
}



// function alunosNaAula2(horario) {
//   Logger.log(horario);
//   var dados = sheet1.getRange("B3:T62").getValues();
//   Logger.log(dados);
//   var alunosNaAula = [];

//   // Verificar se o critério de pesquisa está presente em alguma coluna
//   for (var coluna = 0; coluna < dados[0].length; coluna++) {
//     var cabecalho = dados[0][coluna];

//     // Adicionar verificação para evitar erro se cabecalho for undefined
//     if (cabecalho && cabecalho.toString().toLowerCase().includes(horario.toString().toLowerCase())) {
//       // Se o critério de pesquisa for encontrado em uma coluna, armazenar os valores na variável carregar
//       for (var linha = 1; linha < dados.length; linha++) {
//         alunosNaAula.push(dados[linha][coluna]);
//       }

//       // Verificar se a array carregar está vazia
//      var todosVazios = true;
// for (var i = 0; i < alunosNaAula.length; i++) {
//   if (alunosNaAula[i] !== '') {
//     todosVazios = false;
//     break;
//   }
// }

// if (todosVazios) {
//   Logger.log("resultado de não ter alunos = " + alunosNaAula);
//   return ["Não há alunos!"];
// }

//       Logger.log(alunosNaAula);
//       return alunosNaAula;
//     }
//   }

//   // Se o critério de pesquisa não for encontrado em nenhuma coluna, retornar "Não encontrado!"
//   return ["Não encontrado!"];
// }

var modalidadesInfo = obterInformacoesModalidades();

// ... (seu código existente)

function obterInformacoesModalidades() {

  var dadosModalidades = sheetModalidades.getRange("A2:B" + sheetModalidades.getLastRow()).getValues();

  var modalidadesInfo = {};

  for (var i = 0; i < dadosModalidades.length; i++) {
    var modalidade = dadosModalidades[i][0];
    var planilhaIndex = i + 1;
    var planilhaNome = "PRESENÇA AULA " + planilhaIndex;

    // Armazenar informações da modalidade
    modalidadesInfo[modalidade] = {
      planilhaNome: planilhaNome
      // Adicione outras informações se necessário
    };
  }

  return modalidadesInfo;
}

// Função para ser chamada no HTML para obter as informações da modalidade
function obterInformacoesModalidadesParaHTML() {
  return modalidadesInfo;
}


function agendarHorario(nome, restaVaga, diaAula, email, modalAula) {
  //var planilha = SpreadsheetApp.getActiveSpreadsheet();
  //var webAppSheet = planilha.getSheetByName("Página1");
  sheetdados.appendRow([new Date(), nome, restaVaga, diaAula, email, modalAula]);
}

function cancelarHorario(nome, restaVaga, diaAula, email, modalAula) {
  //var planilha = SpreadsheetApp.getActiveSpreadsheet();
  //var webAppSheet = planilha.getSheetByName("Página1");
  sheetdados.appendRow([new Date(), nome, restaVaga, diaAula, email, modalAula]);
}

function checkAgendamento(codAluno) {
  var codAluno = '0OWaZ3dsrNltd7KNMbjV';
  var plancheckins = planilha.getSheetByName('TODOS CHECKINS');
  var data = plancheckins.getDataRange().getValues();
  var agendamentos = [];
  var validStatuses = ["CONFIRMADO", "ESPERA", "REALOCADO"];

  for (var i = 1; i < data.length; i++) { // Começa em 1 para ignorar o cabeçalho
    if (data[i][0] == codAluno && validStatuses.indexOf(data[i][8]) !== -1) { // Coluna I (SEGUNDO STATUS)
      Logger.log("to aqui");
      Logger.log(validStatuses);
      Logger.log(data[i][8]);
      agendamentos.push({
        
        id: i, // ID único baseado no índice da linha
        modalidade: data[i][6], // Coluna G (MODALIDADE)
        dia: data[i][4], // Coluna E (DIA)
        hora: data[i][10], // Coluna K (HORA AULA)
        statusEspera: data[i][11], // Coluna L (STATUS ESPERA)
        numTreinosPermitidos: data[i][13], // Coluna N (NUM TREINOS PERMITIDOS)
        segundoStatus: data[i][8], // Coluna I (SEGUNDO STATUS)
        statusFinal: data[i][9] //Coluna J (STATUS FINAL)
      });
    }
  }
  
  Logger.log(agendamentos);
  return agendamentos;
  
}

//=========XOOXOXOX VERSAO NOVA=====
function verificarRegrasAgendamento(codAluno, nome, restaVaga, diaAula, email, modalAula, horaAula) {
  // Obter o dia de hoje da célula F1
  var diadehoje = sheetEstatistica.getRange("F1").getValue();
  Logger.log('Dia de hoje: ' + diadehoje);

  var hoje = new Date();
  var dataAmanha = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() + 1); // Incrementa 1 dia
  var diaAmanha = Utilities.formatDate(dataAmanha, Session.getScriptTimeZone(), "dd/MM");
  Logger.log('Dia de amanhã: ' + diaAmanha);

  // Obter dados das planilhas
  var checkins = sheetCheckins.getDataRange().getValues();
  var estatisticas = sheetEstatistica.getDataRange().getValues();
  var planos = sheetAlunoFinanceiro.getDataRange().getValues();

  // Localizar o plano do aluno
  var plano = null;
  for (var i = 1; i < planos.length; i++) {
    if (planos[i][1] == codAluno) { // Coluna B: ID ALUNO
      plano = planos[i];
      break;
    }
  }
  if (!plano) return "Plano não encontrado para o aluno.";

  // Obter limites do plano
  var limiteDia = plano[13];    // Coluna N: Limite de agendamentos por dia
  var limiteSemana = plano[14]; // Coluna O: Limite de agendamentos por semana
  var limiteMes = plano[15];    // Coluna P: Limite de agendamentos por mês

  // Obter estatísticas do aluno
  var estatistica = null;
  for (var j = 1; j < estatisticas.length; j++) {
    if (estatisticas[j][0] == codAluno) { // Coluna A: ID ALUNO
      estatistica = estatisticas[j];
      break;
    }
  }
  if (!estatistica) return "Estatísticas não encontradas para o aluno.";

  // Quantidades obtidas diretamente da planilha
  var agendamentosNoDia = estatistica[3];   // Coluna D: N CHECKINS DIA
  var agendamentosNaSemana = estatistica[4]; // Coluna E: N CHECKINS SEMANA
  var agendamentosNoMes = estatistica[5];    // Coluna F: N CHECKINS MÊS
  var agendamentosAmanha = estatistica[7];   // Coluna H: N CHECKINS AMANHÃ

  // Função para verificar conflitos de agendamento
  function verificarConflitos(dia, hora, modalidade) {
    for (var i = 1; i < checkins.length; i++) {
      if (checkins[i][0] == codAluno) { // Coluna A: ID ALUNO
        var checkinDia = checkins[i][4];       // Coluna E: DIA
        var checkinHora = checkins[i][10];     // Coluna K: HORA AULA
        var checkinModalidade = checkins[i][6];// Coluna G: MODALIDADE
        var statusFinal = checkins[i][9];      // Coluna J: STATUS FINAL

        // Conflito de dia e hora
        if (checkinDia === dia && checkinHora === hora) {
          return "Já existe um agendamento para o mesmo dia e hora.";
        }

        // Conflito de modalidade com cancelamento após horário
        if (checkinDia === dia && checkinModalidade === modalidade && 
            (statusFinal === "CANCELADO APÓS HORÁRIO" || statusFinal === "CONFIRMADO")) {
          return `Não é permitido novo agendamento para esta modalidade neste dia.`;
        }
      }
    }
    return null; // Sem conflitos
  }

  // Função para verificar limites de agendamentos
  function verificarLimites(dia, agendamentosDia, limiteDia, agendamentosSemana, limiteSemana, agendamentosMes, limiteMes) {
    if (dia === diadehoje) {
      if (agendamentosDia >= limiteDia) return "Limite de agendamentos diários atingido.";
    } else if (dia === diaAmanha) {
      if (agendamentosAmanha >= limiteDia) return "Limite de agendamentos diários para amanhã atingido.";
    }
    if (agendamentosSemana >= limiteSemana) return "Limite de agendamentos semanais atingido.";
    if (agendamentosMes >= limiteMes) return "Limite de agendamentos mensais atingido.";
    return null; // Sem problemas com limites
  }

  // Verificar limites e conflitos para hoje
  var erroLimite = verificarLimites(diaAula, agendamentosNoDia, limiteDia, agendamentosNaSemana, limiteSemana, agendamentosNoMes, limiteMes);
  if (erroLimite) return erroLimite;

  var erroConflito = verificarConflitos(diaAula, horaAula, modalAula);
  if (erroConflito) return erroConflito;

  // Verificar limites e conflitos para amanhã
  if (diaAula === diaAmanha) {
    erroLimite = verificarLimites(diaAula, agendamentosAmanha, limiteDia, agendamentosNaSemana, limiteSemana, agendamentosNoMes, limiteMes);
    if (erroLimite) return erroLimite;
  }

  // Registrar agendamento se todas as verificações passarem
  sheetdados.appendRow([new Date(), nome, restaVaga, diaAula, email, modalAula]);
  Logger.log("Agendamento realizado com sucesso.");
  return ""; // Sem problemas, retorno vazio
}


//=======================XXXXXXXXXXXXXXXXXXXXOOOOOOOOOOOOOOOOOOOOOOOO=====================

function salvarPresencas(presencas) {
  //var planilha = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('NomeDaSuaAba');
  var ultimaLinha = sheetdados.getLastRow();

  // Obter os dados da planilha
  var range = sheetdados.getRange(2, 3, ultimaLinha - 1, 4);
  var dados = range.getValues();
 Logger.log("dados recebidos: " + presencas);
  // Percorrer as presenças
  for (var email in presencas) {
    var presencasPorEmail = presencas[email];
    for (var i = 0; i < presencasPorEmail.length; i++) {
      var presenca = presencasPorEmail[i];
      var data = presenca.data;
      var hora = presenca.hora;

      // Comparar com os dados da planilha
      
      for (var j = 0; j < dados.length; j++) {
        var rowData = dados[j];
        // Logger.log(rowData);
        var rowDataHora = rowData[0].toString().substring(0, 5); // Pegar apenas os primeiros 5 caracteres da coluna C

// Logger.log("dia: " + data);
// Logger.log("hora: " + hora);
// Logger.log("email: " + email);
        if (rowData[2] == email && rowData[1] == data && rowDataHora == hora) {
          // Encontrou a linha correspondente, salvar a presença na coluna G
          

          var colunaG = sheetdados.getRange(j + 2, 7);
          colunaG.setValue(presenca.presenca);
          break;
        }
      }
    }
  }
}



// Função auxiliar para encontrar a linha correspondente ao email na planilha
function encontrarLinhaPorEmail(aba, email) {
  var ultimaLinha = aba.getLastRow();
  var range = aba.getRange("E1:E" + ultimaLinha);
  var valoresEmail = range.getValues();
  var linhaEmail = valoresEmail.findIndex(function(row) {
    return row[0] === email;
  });
Logger.log(linhaEmail);
console.log("nao sei o que TO FAZENDO AQUI" + linhaEmail);
  return linhaEmail;

}

function testarSalvarPresencas() {
  // Dados de exemplo
  var presencas = {
    "barbara.fracaroli@gmail.com": ["OK"],
    "rudimar.wobeto@gmail.com": ["FALTOU"],
    "fani.fracaroli@terra.com.br": ["FALTOU"],
    "vendas@calltech.net.br": ["OK"]
  };

//var presencas = "barbara.fracaroli@gmail.com,OK,rudimar.wobeto@gmail.com,OK,fani.fracaroli@terra.com.br,SEM,vendas@calltech.net.br,SEM";

  // Chama a função salvarPresencas() passando os dados como parâmetro
  salvarPresencas(presencas);
}

function testarSalvarPresencas2() {
  var dados = {
    "barbara.fracaroli@gmail.com": [
        {
            "presenca": "OK",
            "data": "15/04",
            "hora": "06H00"
        }
    ],
    "rudimar.wobeto@gmail.com": [
        {
            "presenca": "FALTOU",
            "data": "15/04",
            "hora": "06H00"
        }
    ],
    "fani.fracaroli@terra.com.br": [
        {
            "presenca": "SEM",
            "data": "15/04",
            "hora": "06H00"
        }
    ],
    "vendas@calltech.net.br": [
        {
            "presenca": "SEM",
            "data": "15/04",
            "hora": "06H00"
        }
    ]
  };

  // Chamar a função para salvar as presenças
  salvarPresencas(dados);
}

function minhaFuncaoNoArquivoGS(dados) {
  var dadosSeparados = dados.split(','); // Divide a string pelos delimitadores
  var presencas = {};

  // Itera sobre os dados e os organiza em um objeto presencas
  for (var i = 0; i < dadosSeparados.length; i += 2) {
    var email = dadosSeparados[i].trim();
    var presenca = dadosSeparados[i + 1].trim();
    if (!presencas[email]) {
      presencas[email] = [];
    }
    presencas[email].push(presenca);
  }

  // Agora você pode fazer o que quiser com o objeto presencas
}
