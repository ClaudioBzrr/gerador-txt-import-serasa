import * as XLSX from "xlsx";
import * as fs from "fs";
import type { ConfigSheet, SpreadsheetRow } from "./types";

const COLUMN_MAP: Record<string, keyof SpreadsheetRow> = {
    OPERACAO: "operacao",
    FILIAL_DIGITO: "filialDigito",
    CNPJ_CREDOR: "cnpjCredor",
    NOME_CREDOR: "nomeCredor",
    DATA_VENCIMENTO: "dataVencimento",
    DATA_EMISSAO: "dataEmissao",
    CODIGO_NATUREZA: "codigoNatureza",
    NUMERO_CONTRATO: "numeroContrato",
    VALOR_TITULO: "valorTitulo",
    TIPO_PESSOA: "tipoPessoa",
    DOCUMENTO: "documento",
    NOME_DEVEDOR: "nomeDevedor",
    DATA_NASCIMENTO: "dataNascimento",
    NOME_PAI: "nomePai",
    NOME_MAE: "nomeMae",
    ENDERECO_COMPLETO: "enderecoCompleto",
    BAIRRO: "bairro",
    CIDADE: "cidade",
    UF: "uf",
    CEP: "cep",
    MOTIVO_BAIXA: "motivoBaixa",
};

export function readSpreadsheet(filePath: string): {
    config: ConfigSheet;
    rows: SpreadsheetRow[];
} {
    const data = fs.readFileSync(filePath);
    const workbook = XLSX.read(data, { cellDates: true });

    // ── Config sheet ────────────────────────────────────────────────────────
    const configSheet = workbook.Sheets["Config"];
    if (!configSheet) {
        throw new Error('Sheet "Config" not found. Please use the template spreadsheet.');
    }

    const configJson = XLSX.utils.sheet_to_json<Record<string, string>>(configSheet, {
        header: ["chave", "valor"],
        raw: false,
        defval: "",
    });

    const configMap: Record<string, string> = {};
    for (const row of configJson) {
        if (row.chave) configMap[row.chave.trim()] = (row.valor || "").trim();
    }

    const config: ConfigSheet = {
        cnpjEntidade: configMap["CNPJ_ENTIDADE"] || "",
        sequenciaArquivo: configMap["SEQUENCIA_ARQUIVO"] || "000001",
        cnpjCredor: configMap["CNPJ_CREDOR"] || "",
        nomeCredor: configMap["NOME_CREDOR"] || "",
        filialDigito: configMap["FILIAL_DIGITO"] || "",
    };

    // ── Dados sheet ─────────────────────────────────────────────────────────
    const dataSheet = workbook.Sheets["Dados"];
    if (!dataSheet) {
        throw new Error('Sheet "Dados" not found. Please use the template spreadsheet.');
    }

    const jsonRows = XLSX.utils.sheet_to_json<Record<string, string>>(dataSheet, {
        raw: false,
        defval: "",
    });

    const rows: SpreadsheetRow[] = jsonRows.map((rawRow, index) => {
        const row: Partial<SpreadsheetRow> = {};

        for (const [colName, fieldKey] of Object.entries(COLUMN_MAP)) {
            const value = String(rawRow[colName] ?? "").trim();
            if (value) {
                (row as Record<string, unknown>)[fieldKey] = value;
            }
        }

        // Apply config defaults if not set per-row
        if (!row.filialDigito) row.filialDigito = config.filialDigito;
        if (!row.cnpjCredor) row.cnpjCredor = config.cnpjCredor;
        if (!row.nomeCredor) row.nomeCredor = config.nomeCredor;

        const required: (keyof SpreadsheetRow)[] = [
            "operacao",
            "dataVencimento",
            "codigoNatureza",
            "tipoPessoa",
            "documento",
            "nomeDevedor",
            "enderecoCompleto",
            "bairro",
            "cidade",
            "uf",
            "cep",
            "valorTitulo",
            "cnpjCredor",
            "nomeCredor",
        ];

        for (const field of required) {
            if (!row[field]) {
                throw new Error(`Row ${index + 2}: missing required field "${field}"`);
            }
        }

        return row as SpreadsheetRow;
    });

    return { config, rows };
}

