/**
 * Cria o questionário do PEX IV para os clientes do MEI no Google Forms.
 *
 * Como usar:
 *  1. Acesse https://script.google.com e clique em "Novo projeto".
 *  2. Apague o conteúdo e cole este arquivo inteiro.
 *  3. Clique em Executar (função criarFormulario) e autorize o acesso.
 *  4. Abra "Registro de execução": aparecem o link para responder e o link de edição.
 *  5. Mande o link de resposta para 3 a 5 clientes. As respostas ficam numa planilha vinculada.
 */
function criarFormulario() {
  var form = FormApp.create('Pesquisa de satisfação — Listas e cadastros');
  form.setDescription(
    'Pesquisa rápida (2 minutos) para melhorar a qualidade das listas e cadastros entregues. ' +
    'Faz parte de um projeto de extensão do curso de Análise e Desenvolvimento de Sistemas. ' +
    'Não pedimos nome nem dados pessoais. As respostas são usadas só de forma agregada.'
  );
  form.setCollectEmail(false);
  form.setLimitOneResponsePerUser(false);

  form.addMultipleChoiceItem()
    .setTitle('Com que frequência você contrata listas ou cadastros?')
    .setChoiceValues(['Semanalmente', 'Mensalmente', 'Eventualmente'])
    .setRequired(true);

  form.addCheckboxItem()
    .setTitle('Para que você usa as listas?')
    .setChoiceValues(['Vendas / prospecção', 'Marketing / divulgação', 'Cadastro interno'])
    .showOtherOption(true)
    .setRequired(true);

  form.addScaleItem()
    .setTitle('De 1 a 5, como você avalia a qualidade dos dados recebidos?')
    .setBounds(1, 5)
    .setLabels('Muito ruim', 'Excelente')
    .setRequired(true);

  form.addMultipleChoiceItem()
    .setTitle('Você já encontrou registros duplicados ou contatos inválidos nas listas?')
    .setChoiceValues(['Nunca', 'Às vezes', 'Frequentemente'])
    .setRequired(true);

  form.addCheckboxItem()
    .setTitle('Quais problemas você já encontrou?')
    .setChoiceValues(['Contatos duplicados', 'Telefone errado ou incompleto', 'E-mail inválido',
                      'CPF/CNPJ inválido', 'Campos em branco', 'Formatação diferente entre listas',
                      'Nenhum'])
    .showOtherOption(true);

  form.addMultipleChoiceItem()
    .setTitle('Em que formato você prefere receber a lista?')
    .setChoiceValues(['Excel (.xlsx)', 'CSV', 'Google Sheets'])
    .showOtherOption(true)
    .setRequired(true);

  form.addMultipleChoiceItem()
    .setTitle('O prazo de entrega atende sua necessidade?')
    .setChoiceValues(['Sim', 'Não'])
    .setRequired(true);

  form.addTextItem()
    .setTitle('Se não atende, qual seria o prazo ideal?');

  form.addMultipleChoiceItem()
    .setTitle('Um relatório de qualidade junto com a lista (ex.: "95% dos telefones válidos") seria útil?')
    .setChoiceValues(['Sim, muito útil', 'Talvez', 'Não'])
    .setRequired(true);

  form.addParagraphTextItem()
    .setTitle('Sugestões ou comentários');

  var planilha = SpreadsheetApp.create('Respostas — Pesquisa listas e cadastros');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, planilha.getId());

  Logger.log('Link para responder: ' + form.getPublishedUrl());
  Logger.log('Link de edição: ' + form.getEditUrl());
  Logger.log('Planilha de respostas: ' + planilha.getUrl());
}
