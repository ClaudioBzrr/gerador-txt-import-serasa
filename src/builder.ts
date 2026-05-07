import { LINE_LENGTH, padLeft, padRight, place } from "./layout";
import type { ConfigSheet, SpreadsheetRow } from "./types";

function emptyLine(): string[] {
    return Array(LINE_LENGTH).fill(" ");
}

function formatDateToYYYYMMDD(value: string): string {
    // Accepts dd/mm/yyyy, dd-mm-yyyy, yyyymmdd â†’ returns yyyymmdd
    if (!value) return "        ";
    const clean = value.replace(/[\/\-]/g, "");
    if (clean.length === 8) {
        // Detect format by checking if first 4 chars look like a year
        const firstFour = parseInt(clean.substring(0, 4), 10);
        if (firstFour >= 1900 && firstFour <= 2100) {
            return clean; // already yyyymmdd
        }
        // ddmmyyyy â†’ yyyymmdd
        const dd = clean.substring(0, 2);
        const mm = clean.substring(2, 4);
        const yyyy = clean.substring(4, 8);
        return `${yyyy}${mm}${dd}`;
    }
    return "        ";
}

function formatCep(value: string): string {
    return value.replace(/\D/g, "").padEnd(8, " ").substring(0, 8);
}

function formatDocument(value: string, length = 15): string {
    const digits = value.replace(/\D/g, "");
    return digits.padStart(length, "0").substring(0, length);
}

function formatValor(value: string | number): string {
    // Convert decimal value to 15-char string where last 2 digits = cents
    // e.g. 251.38 â†’ "000000000025138"
    const num = typeof value === "number" ? value : parseFloat(String(value).replace(",", "."));
    if (isNaN(num)) return "0".repeat(15);
    const cents = Math.round(num * 100);
    return String(cents).padStart(15, "0").substring(0, 15);
}

function normalizeText(text: string): string {
    return (text || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[^\x20-\x7E]/g, " ")
        .toUpperCase()
        .trim();
}

export function buildHeaderLine(config: ConfigSheet, sequence: number): string {
    const line = emptyLine();
    // Pos 1: type 0
    place(line, 1, "0", 1);
    // Pos 2-10: CNPJ entity (9 chars â€” entity CNPJ first 8 digits, left-padded to 9 with '0')
    const cnpjDigits = config.cnpjEntidade.replace(/\D/g, "").substring(0, 8);
    place(line, 2, cnpjDigits.padStart(9, "0"), 9);
    // Pos 120-125: file sequence (6 digits)
    place(line, 120, config.sequenciaArquivo.padStart(6, "0"), 6);
    // Pos 594-600: sequence number
    place(line, 594, String(sequence).padStart(7, "0"), 7);
    return line.join("");
}

export function buildDetailLine(row: SpreadsheetRow, sequence: number): string {
    const line = emptyLine();

    const dataVenc = formatDateToYYYYMMDD(row.dataVencimento);
    const dataEmis = formatDateToYYYYMMDD(row.dataEmissao || row.dataVencimento);

    // Pos 1: type 1
    place(line, 1, "1", 1);
    // Pos 2: operation I or E
    place(line, 2, row.operacao, 1);
    // Pos 3-8: filial digito (6 chars)
    place(line, 3, (row.filialDigito || "").padEnd(6, " ").substring(0, 6), 6);
    // Pos 9-16: data vencimento (yyyymmdd)
    place(line, 9, dataVenc, 8);
    // Pos 17-24: data emissao/entrada (yyyymmdd) â€” same as vencimento by default
    place(line, 17, dataEmis, 8);
    // Pos 25-26: codigo natureza (2 chars)
    place(line, 25, (row.codigoNatureza || "  ").substring(0, 2), 2);
    // Pos 27-31: blank (5 chars) â€” already spaces
    // Pos 32: tipo pessoa principal F or J
    place(line, 32, row.tipoPessoa, 1);
    // Pos 33: sub-type fixed '2' (observed in example)
    place(line, 33, "2", 1);
    // Pos 34-48: documento principal (15 chars, left-padded with zeros)
    place(line, 34, formatDocument(row.documento, 15), 15);
    // Pos 49-50: motivo baixa (2 chars, only when E)
    if (row.operacao === "E" && row.motivoBaixa) {
        place(line, 49, row.motivoBaixa.padStart(2, "0"), 2);
    }
    // Pos 69: tipo documento coobrigado (blank)
    // Pos 71-85: nÃºmero documento coobrigado (blank) â€” already spaces
    // Pos 97-166: nome coobrigado (blank) â€” already spaces
    // Pos 106-175: nome devedor (70 chars)
    place(line, 106, padRight(normalizeText(row.nomeDevedor), 70), 70);
    // Pos 176-183: data nascimento (yyyymmdd)
    place(line, 176, row.dataNascimento ? formatDateToYYYYMMDD(row.dataNascimento) : "        ", 8);
    // Pos 184-253: nome pai (70 chars)
    place(line, 184, padRight(normalizeText(row.nomePai || ""), 70), 70);
    // Pos 254-323: nome mae (70 chars)
    place(line, 254, padRight(normalizeText(row.nomeMae || ""), 70), 70);
    // Pos 324-368: endereco completo (45 chars)
    place(line, 324, padRight(normalizeText(row.enderecoCompleto), 45), 45);
    // Pos 369-388: bairro (20 chars)
    place(line, 369, padRight(normalizeText(row.bairro), 20), 20);
    // Pos 389-413: cidade (25 chars)
    place(line, 389, padRight(normalizeText(row.cidade), 25), 25);
    // Pos 414-415: UF (2 chars)
    place(line, 414, (row.uf || "  ").substring(0, 2).toUpperCase(), 2);
    // Pos 416-423: CEP (8 chars)
    place(line, 416, formatCep(row.cep), 8);
    // Pos 424-438: valor titulo (15 chars)
    place(line, 424, formatValor(row.valorTitulo), 15);
    // Pos 439-454: nÃºmero contrato (16 chars)
    place(line, 439, padRight(row.numeroContrato || "", 16), 16);
    // Pos 455-463: nÃºmero contrato legado (9 chars blank) â€” already spaces
    // Pos 464: tipo pessoa credora (J)
    place(line, 464, "J", 1);
    // Pos 465-479: CNPJ credor (15 chars, left-padded with zeros)
    place(line, 465, formatDocument(row.cnpjCredor, 15), 15);
    // Pos 480: blank (observed in example)
    // Pos 481-525: nome credor (45 chars)
    place(line, 481, padRight(normalizeText(row.nomeCredor), 45), 45);
    // Pos 526-585: erros retorno (60 chars, output only â€” blank on input)
    // Pos 594-600: sequence (7 chars)
    place(line, 594, String(sequence).padStart(7, "0"), 7);

    return line.join("");
}

export function buildTrailerLine(sequence: number): string {
    const line = emptyLine();
    place(line, 1, "9", 1);
    place(line, 594, String(sequence).padStart(7, "0"), 7);
    return line.join("");
}

