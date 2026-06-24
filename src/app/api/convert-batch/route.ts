import { NextRequest } from "next/server";
import { writeFile, readFile, mkdir, rm } from "fs/promises";
import { existsSync } from "fs";
import { join } from "path";
import { tmpdir } from "os";
import { randomUUID } from "crypto";
import { execFile } from "child_process";
import { promisify } from "util";

const execFileAsync = promisify(execFile);

export const dynamic = "force-dynamic";

const SOFFICE_PATH = "C:\\Program Files\\LibreOffice\\program\\soffice.exe";

export async function POST(request: NextRequest) {
    const tempDir = join(tmpdir(), `docx-batch-${randomUUID()}`);

    try {
        const formData = await request.formData();
        const files = formData.getAll("files") as File[];

        if (!files || files.length === 0) {
            return Response.json({ error: "No se recibieron archivos." }, { status: 400 });
        }

        if (!existsSync(SOFFICE_PATH)) {
            return Response.json(
                { error: "LibreOffice no encontrado en: " + SOFFICE_PATH },
                { status: 500 },
            );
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

        // Convert all at once with LibreOffice
        const docxPaths = fileMap.map((f) => join(tempDir, f.tempName));

        await execFileAsync(
            SOFFICE_PATH,
            ["--headless", "--convert-to", "pdf", "--outdir", tempDir, ...docxPaths],
            { timeout: 120000 },
        );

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
