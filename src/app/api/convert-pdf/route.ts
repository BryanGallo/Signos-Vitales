import { NextRequest } from "next/server";
import { writeFile, readFile, mkdir, rm } from "fs/promises";
import { existsSync } from "fs";
import { join } from "path";
import { tmpdir } from "os";
import { randomUUID } from "crypto";
import { execFile, exec } from "child_process";
import { promisify } from "util";

const execFileAsync = promisify(execFile);
const execAsync = promisify(exec);

export const dynamic = "force-dynamic";

function getConversionEngine(): "word" | "libreoffice" {
    if (process.platform === "win32") {
        return "word";
    }
    return "libreoffice";
}

async function convertWithWord(inputPath: string): Promise<void> {
    const pdfPath = inputPath.replace(".docx", ".pdf");
    const scriptPath = inputPath.replace(".docx", "_convert.ps1");
    const psContent = [
        `$ErrorActionPreference = 'Stop'`,
        `$word = New-Object -ComObject Word.Application`,
        `$word.Visible = $false`,
        `$word.DisplayAlerts = 0`,
        `try {`,
        `    $doc = $word.Documents.Open('${inputPath.replace(/\\/g, "\\\\")}')`,
        `    $doc.SaveAs([ref]'${pdfPath.replace(/\\/g, "\\\\")}', [ref]17)`,
        `    $doc.Close([ref]0)`,
        `} finally {`,
        `    $word.Quit()`,
        `    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null`,
        `}`,
    ].join("\n");

    const { writeFile: writeFs } = await import("fs/promises");
    await writeFs(scriptPath, psContent, "utf-8");

    await execAsync(
        `powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "${scriptPath}"`,
        { timeout: 30000 },
    );
}

async function convertWithLibreOffice(inputPath: string, outputDir: string): Promise<void> {
    const sofficePath = process.platform === "win32"
        ? "C:\\Program Files\\LibreOffice\\program\\soffice.exe"
        : "soffice";

    await execFileAsync(
        sofficePath,
        ["--headless", "--convert-to", "pdf", "--outdir", outputDir, inputPath],
        { timeout: 30000 },
    );
}

export async function POST(request: NextRequest) {
    const tempDir = join(tmpdir(), `docx-pdf-${randomUUID()}`);

    try {
        const formData = await request.formData();
        const file = formData.get("file") as File | null;

        if (!file || !file.name.endsWith(".docx")) {
            return Response.json({ error: "Se requiere un archivo .docx" }, { status: 400 });
        }

        await mkdir(tempDir, { recursive: true });

        const inputPath = join(tempDir, "input.docx");
        const buffer = Buffer.from(await file.arrayBuffer());
        await writeFile(inputPath, buffer);

        const engine = getConversionEngine();

        if (engine === "word") {
            await convertWithWord(inputPath);
        } else {
            await convertWithLibreOffice(inputPath, tempDir);
        }

        const pdfPath = join(tempDir, "input.pdf");
        if (!existsSync(pdfPath)) {
            return Response.json({ error: "No se genero el PDF." }, { status: 500 });
        }

        const pdfBuffer = await readFile(pdfPath);
        await rm(tempDir, { recursive: true, force: true }).catch(() => {});

        return new Response(pdfBuffer, {
            headers: {
                "Content-Type": "application/pdf",
                "Content-Disposition": `attachment; filename="${file.name.replace(".docx", ".pdf")}"`,
            },
        });
    } catch (error: any) {
        await rm(tempDir, { recursive: true, force: true }).catch(() => {});
        console.error("PDF conversion error:", error);
        return Response.json({ error: error.message || "Error al convertir." }, { status: 500 });
    }
}
