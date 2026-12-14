var ss = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1PO9H-kUr1DfhsGolFg1mbdAa3xAldfba-6RdBaZyy5I/edit");
var planLoginAprov = ss.getSheetByName("LOGIN APROVADO");
var cadastroLogin = ss.getSheetByName("LOGIN");

var carregar={};

// function doGet(e) {
//   if (e.parameter.page) {
//     var pageName = e.parameter.page.trim().toLowerCase();
//     if (pageName !== "index") { //login
//       var template = HtmlService.createTemplateFromFile(pageName);
//       template.url = getPageUrl();
//       return template.evaluate()
//         .setTitle("App CrossFit Valinhos")
//         .addMetaTag('viewport', 'width=device-width, initial-scale=1')
//         .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
//     } else {
//       return homePage();
//     }
//   } else {
//     return homePage();
//   }
// }

function getPageUrl(name) {
  if (name) {
    var url = ScriptApp.getService().getUrl();
    return url + "?page=" + name;
  } else {
    return ScriptApp.getService().getUrl();
  }
}

function homePage() {
  var template = HtmlService.createTemplateFromFile("login");
  return template.evaluate()
    .setTitle("App CrossFit Valinhos")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getData() {
  
  var data = planLoginAprov.getRange(2, 1, planLoginAprov.getLastRow() - 1, planLoginAprov.getLastColumn()).getValues();
  return data;
};

function getDataTable() {
  var sheet = ss.getSheetByName("Table");
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  return data;
};

function pesquisarDados(criteriopesquisa){
  
  var dados = planLoginAprov.getRange(2, 1, planLoginAprov.getLastRow() - 1, planLoginAprov.getLastColumn()).getValues();
//  var carregar={}; 
for(var linha = 0; linha<dados.length; linha++){
     if(dados[linha][2].toString().toLowerCase() == criteriopesquisa.toString().toLowerCase()){           
        carregar = {campo1: dados[linha][0], campo2: dados[linha][1], campo3: dados[linha][2], campo4: dados[linha][3], campo5: dados[linha][4]};
                 
        dados.length = 0
         return carregar;        
     }
}
dados.length = 0;
carregar = "Não encontrado!";
return carregar;
}

function checkInput(dataInput){
  var keywords; 
  var data = getData();
  var dataNamePassword = data.map(function (r) { return r[0].toString().toLowerCase()+r[2]; });
  var position = dataNamePassword.indexOf(dataInput.input1.toString().toLowerCase()+dataInput.input2);
  if(position > -1){
     keywords = dataNamePassword[position];
  };
  return keywords;
};

function qualCaminhoTomar(dataInput) {
  var scriptURL = ScriptApp.getService().getUrl();
  
  if (dataInput && dataInput[0] === "true") {
    return scriptURL + "?page=index.html&name=" + dataInput[1] + "&email=" + dataInput[2];
  } else {
    return scriptURL + "?page=login.html";
  }
}

function goToMainPage(dataInput) {

  var scriptURL = ScriptApp.getService().getUrl();
  
  if (dataInput === "logado"){
  var mainPage = "index.html";
//var dadosU = pesquisarDados(dataInput);


    var link = scriptURL + "?page=" + mainPage + "&name=" + dataInput.input1; // + "&email=" + dadosU(2) + "&acesso=" + dadosU;
console.log(link);
    return link;
  }else{
    var mainPage = "login.html";
//var dadosU = pesquisarDados(dataInput);


    var link = scriptURL + "?page=" + mainPage + "&name=" + dataInput.input1; // + "&email=" + dadosU(2) + "&acesso=" + dadosU;
console.log(link);
    return link;
  }
};

function saveSubmit(objData){
  var approvalStatus = "AGUARDANDO";
  var tipoLogin = "USUARIO";
  var date = new Date();
var idUsuario = getUID();

  cadastroLogin.appendRow([new Date(), idUsuario, objData.signName, objData.signEmail, objData.signPass, tipoLogin, approvalStatus]);
  enviarEmailCadastro(idUsuario, objData.signEmail, objData.signName);
  return true;  
}

function getUID() {

for(var newID,success=!1;!success;)20==(newID=generatePushID()).length&&(newID,success=!0);

return newID;

}


generatePushID=function(){

   var r="0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz",e=0,t=[];

   return function(){var o=(new Date).getTime(),n=o===e;e=o;for(var a=new Array(8),h=7;h>=0;h--)a[h]=r.charAt(o%64),o=Math.floor(o/64);

   if(0!==o)throw new Error("convert entire timestamp");

   var f=a.join("");if(n){for(h=11;h>=0&&63===t[h];h--)t[h]=0;t[h]++}else for(h=0;h<12;h++)t[h]=Math.floor(64*Math.random());

   for(h=0;h<12;h++)f+=r.charAt(t[h]);

   return f}}();

function enviarEmailCadastro(id, email, nome) {
  var link = "https://desafiozone30.free.nf/cadastro.html"
  var assunto = "Bem-vindo ao nosso Web App";
  var mensagem = "Parabéns, <b>" + nome + "</b>!<br><br>Obrigado por fazer o seu pré-cadastro conosco!<br>Você está recebendo neste e-mail <b>" + email + "</b> o link abaixo para que você possa completar o seu cadastro!<br>Acesse o link " + link + "?id=" + id + " para que possa finalizar e ter acesso ao app!<br><br>Obrigado,<br>Equipe CTF Valinhos<br><i>E vou escrever mais algo aqui ;)</i>";
//var mensagem = "Parabéns, <b>" + nome + "</b>!<br><br>Obrigado por fazer o seu pré-cadastro conosco!<br>Você está recebendo neste e-mail <b>" + email + "</b> o link abaixo para que você possa completar o seu cadastro!<br>Acesse o link " + link + "?email=" + email + "&nome=" + nome + " para que possa finalizar e ter acesso ao app!<br><br>Obrigado,<br>Equipe CTF Valinhos<br><i>E vou escrever mais algo aqui ;)</i>";
  MailApp.sendEmail({
    to: email,
    subject: assunto,
    body: mensagem,
    htmlBody: mensagem
  });
}