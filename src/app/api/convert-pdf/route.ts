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
    const tempDir = join(tmpdir(), `docx-pdf-${randomUUID()}`);

    try {
        const formData = await request.formData();
        const file = formData.get("file") as File | null;

        if (!file || !file.name.endsWith(".docx")) {
            return Response.json({ error: "Se requiere un archivo .docx" }, { status: 400 });
        }

        if (!existsSync(SOFFICE_PATH)) {
            return Response.json({ error: "LibreOffice no encontrado." }, { status: 500 });
        }

        await mkdir(tempDir, { recursive: true });

        const inputPath = join(tempDir, "input.docx");
        const buffer = Buffer.from(await file.arrayBuffer());
        await writeFile(inputPath, buffer);

        await execFileAsync(
            SOFFICE_PATH,
            ["--headless", "--convert-to", "pdf", "--outdir", tempDir, inputPath],
            { timeout: 30000 },
        );

        const pdfPath = join(tempDir, "input.pdf");
        if (!existsSync(pdfPath)) {
            return Response.json({ error: "No se generó el PDF." }, { status: 500 });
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
