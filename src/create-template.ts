import * as XLSX from "xlsx";
import * as path from "path";

const TEMPLATE_PATH = path.join(import.meta.dir, "..", "template.xlsx");

function buildWorkbook(): XLSX.WorkBook {
    const workbook = XLSX.utils.book_new();

    // ── Config sheet ──────────────────────────────────────────────────────────
    const configData = [
        ["Campo", "Valor", "Descrição"],
        ["CNPJ_ENTIDADE", "25507920", "8 primeiros dígitos do CNPJ da entidade (sem máscara)"],
        ["SEQUENCIA_ARQUIVO", "000001", "Sequência do arquivo (6 dígitos)"],
        ["CNPJ_CREDOR", "25507920000142", "CNPJ do credor (14 dígitos, sem máscara)"],
        ["NOME_CREDOR", "DEPARTAMENTO DE AGUA E ESGOTO DO MUNI", "Nome do credor (máx. 45 caracteres)"],
        ["FILIAL_DIGITO", "000142", "Filial/Dígito (6 chars, ex: 000142)"],
    ];
    const configSheet = XLSX.utils.aoa_to_sheet(configData);
    configSheet["!cols"] = [{ wch: 22 }, { wch: 40 }, { wch: 55 }];
    XLSX.utils.book_append_sheet(workbook, configSheet, "Config");

    // ── Dados sheet ───────────────────────────────────────────────────────────
    const headers = [
        "OPERACAO",
        "FILIAL_DIGITO",
        "CNPJ_CREDOR",
        "NOME_CREDOR",
        "DATA_VENCIMENTO",
        "DATA_EMISSAO",
        "CODIGO_NATUREZA",
        "NUMERO_CONTRATO",
        "VALOR_TITULO",
        "TIPO_PESSOA",
        "DOCUMENTO",
        "NOME_DEVEDOR",
        "DATA_NASCIMENTO",
        "NOME_PAI",
        "NOME_MAE",
        "ENDERECO_COMPLETO",
        "BAIRRO",
        "CIDADE",
        "UF",
        "CEP",
        "MOTIVO_BAIXA",
    ];

    // Example row matching the sample TXT provided
    const exampleRow = [
        "I",                              // OPERACAO
        "000142",                         // FILIAL_DIGITO (can be blank to use Config value)
        "",                               // CNPJ_CREDOR (blank = use Config value)
        "",                               // NOME_CREDOR (blank = use Config value)
        "28/11/2023",                     // DATA_VENCIMENTO
        "",                               // DATA_EMISSAO (blank = same as DATA_VENCIMENTO)
        "SB",                             // CODIGO_NATUREZA (Saneamento Básico)
        "0000000000067221",               // NUMERO_CONTRATO
        "251.38",                         // VALOR_TITULO (R$ 251,38 → last 2 digits = cents)
        "F",                              // TIPO_PESSOA (F = Física)
        "19852942816",                    // DOCUMENTO (CPF sem máscara)
        "CARLOS LOURENCO DINIZ",          // NOME_DEVEDOR
        "21/06/1952",                     // DATA_NASCIMENTO
        "",                               // NOME_PAI
        "TEREZINHA RAMOS DINIZ",          // NOME_MAE
        "RUA SAO FRANCISCO Q 3 LOTE 7",   // ENDERECO_COMPLETO
        "JARDIM DAS FLORES",              // BAIRRO
        "VARZEA GRANDE",                  // CIDADE
        "MT",                             // UF
        "78000000",                       // CEP
        "",                               // MOTIVO_BAIXA (only for OPERACAO=E)
    ];

    const dataRows = [headers, exampleRow];
    const dataSheet = XLSX.utils.aoa_to_sheet(dataRows);

    // Column widths
    const colWidths = [10, 14, 16, 46, 16, 16, 18, 18, 14, 12, 16, 72, 14, 72, 72, 46, 22, 27, 5, 10, 14];
    dataSheet["!cols"] = colWidths.map((w) => ({ wch: w }));

    XLSX.utils.book_append_sheet(workbook, dataSheet, "Dados");

    // ── Natureza sheet (reference) ─────────────────────────────────────────────
    const naturezaData = [
        ["Código", "Descrição"],
        ["DC", "DÍVIDAS ORIGINÁRIAS DE CHEQUES"],
        ["AD", "ADIANTAMENTO A DEPOSITANTES - CONTA CORRENTE DEVEDORA"],
        ["AG", "EMPRÉSTIMO / FINANCIAMENTO AGRÍCOLA / RURAL-COMERCIAL, INDUS"],
        ["AL", "ALUGUEL"],
        ["AR", "ARRENDAMENTO, INCLUSIVE LEASING"],
        ["C1", "CONSÓRCIO IMÓVEL"],
        ["C2", "CONSÓRCIO VEÍCULOS PESADOS"],
        ["C3", "CONSÓRCIO VEÍCULOS"],
        ["C4", "CONSÓRCIO MOTOCICLETAS E MOTONETAS"],
        ["C5", "CONSÓRCIO OUTROS BENS MÓVEIS"],
        ["C6", "CONSÓRCIO PASSAGENS AÉREAS"],
        ["CA", "OPERAÇÕES DE FINANCIAMENTO DE CÂMBIO EM GERAL"],
        ["CC", "COTA CONDOMINIAL"],
        ["CD", "CRÉDITO DIRETO – CREDIÁRIO"],
        ["CO", "CONSÓRCIO CONTEMPLADO"],
        ["CP", "CRÉDITO PESSOAL"],
        ["CR", "IMPEDIDOS DE CRÉDITO RURAL PELO BACEN"],
        ["CT", "OPERAÇÕES COM CARTÃO DE CRÉDITO"],
        ["EC", "EMPRÉSTIMOS EM CONTA / CAPITAL DE GIRO"],
        ["DE", "DÍVIDAS ORIGINÁRIAS DE CHEQUE ELETRÔNICO"],
        ["DP", "DUPLICATA"],
        ["EE", "ENERGIA ELÉTRICA-FATURAS DE FORNECIMENTO DE LUZ"],
        ["EG", "EMPRÉSTIMO CONSIGNADO"],
        ["FG", "GÁS-FATURAS DE FORNECIMENTO DE GÁS"],
        ["FI", "CRÉDITOS E FINANCIAMENTOS"],
        ["HO", "DESPESAS COM HOSPITAIS"],
        ["IE", "INSTITUIÇÃO DE ENSINO: BOLSA RESTITUÍVEL"],
        ["IM", "OPERAÇÕES IMOBILIÁRIAS"],
        ["ME", "MENSALIDADES ESCOLARES"],
        ["NF", "NOTAS FISCAIS"],
        ["OA", "OPERAÇÕES AGRÍCOLAS"],
        ["OJ", "OPERAÇÕES AJUIZADAS"],
        ["OO", "OUTRAS OPERAÇÕES"],
        ["RE", "OPERAÇÕES DE REPASSE, FINAME, 63, RECON ETC."],
        ["RR", "ARRECADADORES-PRESTADORES DE SERVIÇOS"],
        ["SB", "SANEAMENTO BÁSICO-FATURAS DE FORNECIMENTO DE ÁGUA"],
        ["SF", "SEGURO FIANÇA LOCATÍCIA"],
        ["SG", "SEGURO GARANTIA"],
        ["SQ", "SEGURO QUEBRA DE GARANTIA"],
        ["SR", "SEGURO DE RISCO DECORRIDO"],
        ["SS", "MENSALIDADE DE PLANO/SEGURO DE SAÚDE"],
        ["TC", "TERMO DE CONFISSÃO DE DÍVIDA DESCUMPRIDO"],
        ["TD", "TÍTULOS DESCONTADOS, DUPLICATAS, PROMISSÓRIAS ETC."],
        ["TE", "TELEFONIA MÓVEL – OUTRAS CONTAS"],
        ["TF", "TELEFONIA FIXA – OUTRAS CONTAS APÓS RESCISÃO"],
        ["TI", "SERVIÇOS DE DADOS E INTERNET"],
        ["TM", "TELEFONIA MÓVEL – RES221/00"],
        ["TP", "TELEFONIA / VENDAS DE PRODUTOS"],
        ["TR", "TELEFONIA – RENEGOCIAÇÃO DA DÍVIDA"],
        ["TT", "TELEFONIA FIXA – RES 085/98"],
        ["WM", "PRESTAÇÃO DE SERVIÇOS-VENDAS DE MERCADORIAS"],
    ];
    const naturezaSheet = XLSX.utils.aoa_to_sheet(naturezaData);
    naturezaSheet["!cols"] = [{ wch: 8 }, { wch: 65 }];
    XLSX.utils.book_append_sheet(workbook, naturezaSheet, "Tabela_Natureza");

    // ── Motivo Baixa sheet (reference) ─────────────────────────────────────────
    const motivoData = [
        ["Código", "Descrição"],
        ["00", "MOTIVO ANTES DA IMPLANTAÇÃO (PASSADO)."],
        ["01", "PAGAMENTO DA DÍVIDA."],
        ["02", "RENEGOCIAÇÃO DA DÍVIDA"],
        ["03", "POR SOLICITAÇÃO DO CLIENTE."],
        ["04", "ORDEM JUDICIAL."],
        ["05", "CORREÇÃO DE ENDEREÇO."],
        ["06", "ATUALIZAÇÃO DO VALOR – VALORIZAÇÃO."],
        ["07", "ATUALIZAÇÃO DO VALOR – PAGAMENTO PARCIAL."],
        ["08", "ATUALIZAÇÃO DE DATA."],
        ["09", "CORREÇÃO DO NOME."],
        ["10", "CORREÇÃO DO NÚMERO DO CONTRATO."],
        ["11", "CORREÇÃO DE VÁRIOS DADOS."],
        ["12", "BAIXA POR PERDA DE CONTROLE"],
        ["13", "MOTIVO NÃO IDENTIFICADO."],
        ["14", "PONTUALIZAÇÃO DA DÍVIDA."],
        ["15", "BAIXA POR CONCESSÃO DE CRÉDITO."],
        ["16", "INCORPORAÇÃO/MUDANÇA DE TITULARIDADE."],
        ["17", "COMUNICADO DEVOLVIDO DOS CORREIOS"],
        ["18", "CORREÇÃO DE DADOS DO COOBRIGADO/AVALISTA."],
        ["19", "RENEGOCIAÇÃO DA DÍVIDA POR ACORDO."],
        ["20", "PAGAMENTO DA DÍVIDA POR DEPÓSITO BÁNCARIO."],
        ["21", "ANÁLISE DE DOCUMENTOS."],
        ["22", "CORREÇÃO DE DADOS PELA LOJA/FILIAL."],
        ["23", "PGTO DA DÍVIDA POR EMISSÃO DE NOTA PROMISSÓRIA."],
        ["24", "ANÁLISE DE DOCUMENTO POR SEGURO."],
        ["25", "DEVOLUÇÃO OU TROCA DE BEM FINANCIADO."],
        ["88", "CARTA/COMPROVANTE NÃO RETORNADO DOS CORREIOS."],
        ["89", "MOTIVOS DIVERSOS."],
        ["90", "FALTA DE DOCUMENTAÇÃO DA DÍVIDA."],
        ["91", "CONTESTAÇÃO/DECLARAÇÃO DO INTERESSADO"],
        ["92", "ADITIVO CONTRATUAL."],
        ["93", "EXCLUSÃO POR EXTINÇÃO DO CONTRATO."],
        ["94", "DECURSO DE PRAZO ESPECIAL."],
        ["95", "COMUNICADO DEVOLVIDO DOS CORREIOS."],
        ["96", "DETERMINAÇÃO JUDICIAL."],
        ["97", "DECURSO DE PRAZO."],
        ["98", "DECURSO DE PRAZO CONTRATADO."],
        ["99", "MOTIVO DA BAIXA NÃO INFORMADO."],
    ];
    const motivoSheet = XLSX.utils.aoa_to_sheet(motivoData);
    motivoSheet["!cols"] = [{ wch: 8 }, { wch: 50 }];
    XLSX.utils.book_append_sheet(workbook, motivoSheet, "Tabela_MotivoBaixa");

    return workbook;
}

export function generateTemplateBuffer(): Buffer {
    const workbook = buildWorkbook();
    return XLSX.write(workbook, { type: "buffer", bookType: "xlsx" }) as Buffer;
}

function createTemplate(): void {
    const workbook = buildWorkbook();
    XLSX.writeFile(workbook, TEMPLATE_PATH);
    console.log(`Template criado em: ${TEMPLATE_PATH}`);
}

if (import.meta.main) {
    createTemplate();
}
