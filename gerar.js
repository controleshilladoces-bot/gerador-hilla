const { Document, Packer, Paragraph, TextRun, AlignmentType } = require('docx');

function formatarData(data) {
  if (!data) return '';
  const [ano, mes, dia] = data.split('-');
  return `${dia}/${mes}/${ano}`;
}

function formatarCPF(cpf) {
  if (!cpf) return '';
  return cpf.replace(/\D/g, '').replace(/(\d{3})(\d{3})(\d{3})(\d{2})/, '$1.$2.$3-$4');
}

function criarDocumento(tipo, colab) {
  let children = [];

  if (tipo === 'contrato') {
    children = [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'CONTRATO DE EXPERIÊNCIA', bold: true, size: 56 })] }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `Pelo presente instrumento particular de Contrato de Experiência, a empresa AER ACRE - DOCES LTDA com sede à RUA ITAPETI,430 TATUAPÉ– SÃO PAULO/SP – CEP: 03324-002, inscrita no CNPJ do MF sob No 47.258.107/0001-06 denominada Empregadora, e a Sra(a) ${colab.nome} domiciliada na ${colab.enderecoRua}, ${colab.enderecoNumero}, ${colab.enderecoBairro}, ${colab.enderecoCidade}, portadora da CTPS nº ${colab.ctps}, série ${colab.serieCtps}/SP, doravante designado Empregado, celebram o presente Contrato Individual de Trabalho para fins de experiência, conforme legislação trabalhista em vigor, regido pelas cláusulas abaixo.` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `- O Empregado trabalhará na função de ${colab.cargo}` }),
      new Paragraph({ text: `- Remuneração: R$ ${parseFloat(colab.salario).toFixed(2)} mensal` }),
      new Paragraph({ text: `- Início: ${formatarData(colab.dataInicioExperiencia)}` }),
      new Paragraph({ text: `- Término: ${formatarData(colab.dataFimExperiencia)} (período de 45 dias)` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '- O Empregado fica ciente do Regulamento da Empresa e das Normas de Segurança que regulam suas atividades na Empregadora.' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `São Paulo, ${formatarData(colab.dataInicioExperiencia)}.` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '_____________________________          ______________________________' }),
      new Paragraph({ text: 'AER ACRE - DOCES LTDA                         ' + colab.nome }),
      new Paragraph({ text: '47.258.107/0001-06                           CPF: ' + formatarCPF(colab.cpf) }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '_____________________________          ______________________________' }),
      new Paragraph({ text: 'Testemunha                                   Responsável quando for menor' }),
    ];
  } else if (tipo === 'imagem') {
    children = [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'TERMO DE CONCESSÃO DE IMAGEM', bold: true, size: 56 })] }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `Pelo presente termo, eu ${colab.nome} portador(a) do RG nº ${colab.rg} inscrito(a) no CPF/MF sob o nº ${formatarCPF(colab.cpf)} AUTORIZO o uso da minha imagem em todo e qualquer material entre imagens de vídeo, fotos e documentos, para ser utilizada nas mídias sociais e serem vinculadas por HILLA DOCES LTDA.` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'Fica ainda autorizada, de livre e espontânea vontade, para os mesmos fins, a cessão de direitos da veiculação das imagens não recebendo para tanto qualquer tipo de remuneração.' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'Por esta ser a expressão da minha vontade declaro que autorizo o uso acima descrito e assino a presente autorização em 02 vias de igual teor e forma.' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'São Paulo, _____ de __________________ de 20_____.' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '______________________________' }),
      new Paragraph({ text: colab.nome }),
    ];
  } else if (tipo === 'uniformes') {
    children = [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'HILLA DOCES', bold: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'TERMO DE ENTREGA DE UNIFORMES / EPIs', bold: true, size: 48 })] }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'Declaro, para os devidos fins, que recebi os itens abaixo descritos para utilização durante o desempenho de minhas funções, estando ciente de que sou responsável pela conservação e bom uso dos mesmos.' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `NOME: ${colab.nome}` }),
      new Paragraph({ text: `CARGO: ${colab.cargo}` }),
      new Paragraph({ text: `TAMANHO SAPATO: ${colab.tamanhoSapato}` }),
      new Paragraph({ text: `TAMANHO CAMISETA: ${colab.tamanhoCamiseta}` }),
      new Paragraph({ text: `TAMANHO CALÇA: ${colab.tamanhoCalca}` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'ASSINATURA DO FUNCIONÁRIO: __________________________' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'DATA: ___ / ___ / ______' }),
    ];
  } else if (tipo === 'monitoramento') {
    children = [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'TERMO DE CIÊNCIA SOBRE MONITORAMENTO', bold: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'POR CÂMERAS COM CAPTAÇÃO DE ÁUDIO', bold: true, size: 24 })] }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'EMPRESA: Hilla Doces LTDA' }),
      new Paragraph({ text: 'CNPJ: 20.331.832/0001-06' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `Eu, abaixo assinado(a), ${colab.nome}, inscrito(a) no CPF sob o nº ${formatarCPF(colab.cpf)}, declaro, para os devidos fins, que estou ciente e de acordo com o fato de que as dependências da empresa Hilla Doces LTDA são monitoradas por câmeras de segurança com captação de imagens e áudio, com o objetivo de garantir a segurança patrimonial, integridade física de colaboradores e terceiros, bem como o cumprimento das normas internas da empresa.` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: '________________________________________' }),
      new Paragraph({ text: 'Assinatura do funcionário' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'São Paulo, _____ de __________________ de 20_____.' }),
    ];
  } else if (tipo === 'santander') {
    children = [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'SOLICITAÇÃO DA EMPRESA PARA ABERTURA DE CONTA PARA FUNCIONÁRIO', bold: true })] }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `São Paulo, ${formatarData(colab.dataAdmissao)}` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `Prezado(a) ${colab.nome},` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'Informamos que você foi admitido em nossa empresa e necessita abrir uma conta no Santander para recebimento de salário.' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'DADOS DO FUNCIONÁRIO:' }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: `Nome: ${colab.nome}` }),
      new Paragraph({ text: `CPF: ${formatarCPF(colab.cpf)}` }),
      new Paragraph({ text: `Endereço: ${colab.enderecoRua}, ${colab.enderecoNumero}, ${colab.enderecoBairro}, ${colab.enderecoCidade}` }),
      new Paragraph({ text: `Data de Admissão: ${formatarData(colab.dataAdmissao)}` }),
      new Paragraph({ text: `Cargo: ${colab.cargo}` }),
      new Paragraph({ text: `Salário Mensal: R$ ${parseFloat(colab.salario).toFixed(2)}` }),
      new Paragraph({ text: '' }),
      new Paragraph({ text: 'DADOS DA EMPRESA:' }),
      new Paragraph({ text: 'Razão Social: Hilla Doces LTDA' }),
      new Paragraph({ text: 'CNPJ: 20.331.832/0001-06' }),
      new Paragraph({ text: 'Endereço: Rua Apotribu, 254 - São Paulo/SP' }),
    ];
  }

  return new Document({ sections: [{ children }] });
}

module.exports = async (req, res) => {
  const { tipo, colaborador } = req.body;

  if (!tipo || !colaborador) {
    return res.status(400).json({ error: 'Dados inválidos' });
  }

  try {
    const doc = criarDocumento(tipo, colaborador);
    const buffer = await Packer.toBuffer(doc);

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${tipo}_${colaborador.nome.replace(/\s+/g, '_')}.docx"`);
    
    res.send(buffer);
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: error.message });
  }
};
