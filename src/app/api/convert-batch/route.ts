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

// Detect conversion engine: Word (Windows) or LibreOffice (Linux/Docker)
function getConversionEngine(): "word" | "libreoffice" {
    if (process.platform === "win32") {
        // Check if Word is available (most Windows machines have it)
        return "word";
    }
    return "libreoffice";
}

function getSofficePath(): string {
    if (process.platform === "win32") {
        return "C:\\Program Files\\LibreOffice\\program\\soffice.exe";
    }
    return "soffice";
}

// Convert a single DOCX to PDF using Microsoft Word via PowerShell COM
async function convertWithWord(inputPath: string, outputDir: string): Promise<void> {
    const pdfPath = inputPath.replace(".docx", ".pdf");
    // Write a temp PowerShell script to avoid escaping issues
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

// Convert multiple DOCX to PDF using LibreOffice
async function convertWithLibreOffice(inputPaths: string[], outputDir: string): Promise<void> {
    const sofficePath = getSofficePath();
    await execFileAsync(
        sofficePath,
        ["--headless", "--convert-to", "pdf", "--outdir", outputDir, ...inputPaths],
        { timeout: 120000 },
    );
}

export async function POST(request: NextRequest) {
    const tempDir = join(tmpdir(), `docx-batch-${randomUUID()}`);

    try {
        const formData = await request.formData();
        const files = formData.getAll("files") as File[];

        if (!files || files.length === 0) {
            return Response.json({ error: "No se recibieron archivos." }, { status: 400 });
        }

        await mkdir(tempDir, { recursive: true });

        // Write all DOCX files to temp
        const fileMap: { originalName: string; tempName: string }[] = [];

        for (let i = 0; i < files.length; i++) {
            const file = files[i];
            const tempName = `doc_${i}.docx`;
            const inputPath = join(tempDir, tempName);
            const buffer = Buffer.from(await file.arrayBuffer());
            await writeFile(inputPath, buffer);
            fileMap.push({
                originalName: file.name.replace(".docx", ".pdf"),
                tempName,
            });
        }

        const engine = getConversionEngine();

        if (engine === "word") {
            // Convert one by one with Word COM (more reliable, 100% fidelity)
            for (const entry of fileMap) {
                const inputPath = join(tempDir, entry.tempName);
                await convertWithWord(inputPath, tempDir);
            }
        } else {
            // Convert all at once with LibreOffice (faster batch)
            const docxPaths = fileMap.map((f) => join(tempDir, f.tempName));
            await convertWithLibreOffice(docxPaths, tempDir);
        }

        // Read generated PDFs
        const results: { name: string; data: string }[] = [];

        for (const entry of fileMap) {
            const pdfTempName = entry.tempName.replace(".docx", ".pdf");
            const pdfPath = join(tempDir, pdfTempName);

            if (existsSync(pdfPath)) {
                const pdfBuffer = await readFile(pdfPath);
                results.push({
                    name: entry.originalName,
                    data: pdfBuffer.toString("base64"),
                });
            }
        }

        // Cleanup
        await rm(tempDir, { recursive: true, force: true }).catch(() => {});

        return Response.json({
            success: true,
            pdfs: results,
            converted: results.length,
            total: files.length,
            engine,
        });
    } catch (error: any) {
        await rm(tempDir, { recursive: true, force: true }).catch(() => {});
        console.error("Batch conversion error:", error);
        return Response.json(
            { error: error.message || "Error al convertir documentos." },
            { status: 500 },
        );
    }
}
