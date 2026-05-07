import * as path from "path";
import * as fs from "fs";
import { readSpreadsheet } from "./reader";
import { buildHeaderLine, buildDetailLine, buildTrailerLine } from "./builder";
import { startGUI } from "./gui";
import type { SpreadsheetRow } from "./types";

function printUsage(): void {
    console.log(`
Uso: importador-serasa <arquivo.xlsx> [saida.txt]

  arquivo.xlsx   Planilha de entrada (use o template gerado)
  saida.txt      Arquivo TXT de saída (padrão: mesmo nome da entrada com .txt)

Exemplos:
  importador-serasa clientes.xlsx
  importador-serasa clientes.xlsx remessa_serasa.txt

Para gerar o template de planilha:
  importador-serasa --template
`);
}

async function main(): Promise<void> {
    const args = process.argv.slice(2);

    if (args.length === 0) {
        await startGUI();
        return;
    }

    if (args[0] === "--help" || args[0] === "-h") {
        printUsage();
        process.exit(0);
    }

    if (args[0] === "--template") {
        // Run the template creation script inline
        const { execSync } = require("child_process");
        // In dev mode this would run create-template.ts, but in compiled mode we embed it
        require("./create-template");
    }

    const inputFile = path.resolve(args[0] as string);
    if (!fs.existsSync(inputFile)) {
        console.error(`Erro: arquivo não encontrado: ${inputFile}`);
        process.exit(1);
    }

    const outputFile = args[1]
        ? path.resolve(args[1])
        : inputFile.replace(/\.[^.]+$/, "") + ".txt";

    console.log(`Lendo: ${inputFile}`);

    let config: Awaited<ReturnType<typeof readSpreadsheet>>["config"];
    let rows: Awaited<ReturnType<typeof readSpreadsheet>>["rows"];

    try {
        ({ config, rows } = readSpreadsheet(inputFile));
    } catch (err) {
        console.error(`Erro ao ler a planilha: ${(err as Error).message}`);
        process.exit(1);
    }

    if (rows.length === 0) {
        console.error("Nenhuma linha de dados encontrada na planilha.");
        process.exit(1);
    }

    const lines: string[] = [];
    lines.push(buildHeaderLine(config, 1));

    for (let i = 0; i < rows.length; i++) {
        lines.push(buildDetailLine(rows[i] as SpreadsheetRow, i + 2));
    }

    lines.push(buildTrailerLine(rows.length + 2));

    const output = lines.join("\r\n") + "\r\n";
    fs.writeFileSync(outputFile, output, { encoding: "latin1" });

    console.log(`Arquivo gerado: ${outputFile}`);
    console.log(`Total de registros: ${rows.length}`);
}

main().catch((err) => {
    console.error("Erro inesperado:", err);
    process.exit(1);
});
