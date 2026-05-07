export interface SpreadsheetRow {
    // Config (header) - only read from first row or a config sheet
    // These can also be set globally via CLI args or config

    // Operation
    operacao: "I" | "E"; // I = inclusion, E = exclusion (baixa)

    // Creditor info (same for all rows usually, but kept per-row for flexibility)
    filialDigito: string; // 6 chars, e.g. "000142"
    cnpjCredor: string; // 14 digits (CNPJ without mask)
    nomeCredor: string; // max 45 chars

    // Debt info
    dataVencimento: string; // dd/mm/yyyy or yyyymmdd
    dataEmissao?: string; // dd/mm/yyyy or yyyymmdd – data de emissão/entrada (pos 17-24), defaults to dataVencimento
    codigoNatureza: string; // 2 chars, e.g. "SB"
    numeroContrato: string; // max 16 chars (for DC: bank(3)+agency(3)+check(5)+alinea(1))
    valorTitulo: string | number; // decimal value, e.g. 251.38 → "000000000025138" (15 chars, last 2 = decimals)

    // Debtor info
    tipoPessoa: "F" | "J"; // F = individual, J = company
    documento: string; // CPF (11 digits) or CNPJ (14 digits) without mask
    nomeDevedor: string; // max 70 chars
    dataNascimento?: string; // dd/mm/yyyy or ddmmyyyy (optional for J)
    nomePai?: string; // max 70 chars
    nomeMae?: string; // max 70 chars

    // Address
    enderecoCompleto: string; // max 45 chars
    bairro: string; // max 20 chars
    cidade: string; // max 25 chars
    uf: string; // 2 chars
    cep: string; // 8 digits without mask

    // Baixa (only when operacao = E)
    motivoBaixa?: string; // 2-digit code from table 02
}

export interface ConfigSheet {
    cnpjEntidade: string; // 8 first digits of CNPJ (header)
    sequenciaArquivo: string; // 6 digits
    cnpjCredor: string; // 14 digits
    nomeCredor: string; // 45 chars
    filialDigito: string; // 6 chars
}
