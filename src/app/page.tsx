"use client";

import React, { useState, useRef } from "react";
import * as XLSX from "xlsx";
import PizZip from "pizzip";
import Docxtemplater from "docxtemplater";
import JSZip from "jszip";
import {
    FileSpreadsheet,
    FileText,
    UploadCloud,
    CheckCircle2,
    AlertTriangle,
    Download,
    Settings,
    RefreshCw,
    Sparkles,
    Info,
    Activity,
    UserCheck,
    Database,
    ArrowRight,
} from "lucide-react";

export default function Home() {
    // Files State
    const [templateFile, setTemplateFile] = useState<File | null>(null);
    const [excelFile, setExcelFile] = useState<File | null>(null);

    // Parsed Data State
    const [excelHeaders, setExcelHeaders] = useState<string[]>([]);
    const [excelRows, setExcelRows] = useState<any[][]>([]);
    const [wordTags, setWordTags] = useState<string[]>([]);

    // Mapping State: WordTag -> ExcelColumnHeader
    const [mappings, setMappings] = useState<Record<string, string>>({});

    // UI Status State
    const [isWordDragging, setIsWordDragging] = useState(false);
    const [isExcelDragging, setIsExcelDragging] = useState(false);
    const [isProcessing, setIsProcessing] = useState(false);
    const [progress, setProgress] = useState(0);
    const [progressMessage, setProgressMessage] = useState("");
    const [errorMessage, setErrorMessage] = useState<string | null>(null);
    const [successMessage, setSuccessMessage] = useState<string | null>(null);
    const [generatedZip, setGeneratedZip] = useState<Blob | null>(null);

    // File Inputs Refs
    const wordInputRef = useRef<HTMLInputElement>(null);
    const excelInputRef = useRef<HTMLInputElement>(null);

    // 1. Extract Tags from DOCX Template (single brace: {TAG})
    const extractTagsFromWord = async (file: File): Promise<string[]> => {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const arrayBuffer = e.target?.result as ArrayBuffer;
                    const zip = new PizZip(arrayBuffer);
                    const tagsSet = new Set<string>();

                    const xmlFiles = Object.keys(zip.files).filter(
                        (name) =>
                            name.startsWith("word/") &&
                            name.endsWith(".xml") &&
                            !name.endsWith(".rels"),
                    );

                    // Single brace regex: {TAG_NAME}
                    const tagRegex = /\{([a-zA-Z0-9_]+)\}/g;

                    xmlFiles.forEach((fileName) => {
                        if (zip.files[fileName].dir) return;
                        const content = zip.files[fileName].asText();
                        // Strip XML tags to merge runs
                        const cleanText = content.replace(/<[^>]+>/g, "");
                        let match;
                        tagRegex.lastIndex = 0;
                        while ((match = tagRegex.exec(cleanText)) !== null) {
                            tagsSet.add(match[1].trim());
                        }
                    });

                    resolve(Array.from(tagsSet));
                } catch (err) {
                    reject(
                        new Error(
                            "No se pudo procesar la plantilla Word. Asegúrate de que sea un .docx válido.",
                        ),
                    );
                }
            };
            reader.onerror = () => reject(new Error("Error al leer el archivo Word."));
            reader.readAsArrayBuffer(file);
        });
    };

    // 2. Parse Excel
    const parseExcelFile = async (
        file: File,
    ): Promise<{ headers: string[]; rows: any[][] }> => {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const arrayBuffer = e.target?.result as ArrayBuffer;
                    const workbook = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
                    const firstSheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[firstSheetName];

                    // Format dates: convert Date objects to dd/mm/yyyy strings
                    const rows = XLSX.utils.sheet_to_json<any[]>(worksheet, {
                        header: 1,
                        defval: "",
                        rawNumbers: false,
                    });

                    // Post-process: convert any remaining Date objects to formatted strings
                    const processedRows = rows.map((row) =>
                        (row as any[]).map((cell) => {
                            if (cell instanceof Date) {
                                const d = cell.getDate().toString().padStart(2, "0");
                                const m = (cell.getMonth() + 1).toString().padStart(2, "0");
                                const y = cell.getFullYear();
                                return `${d}/${m}/${y}`;
                            }
                            return cell;
                        }),
                    );

                    if (processedRows.length === 0) {
                        resolve({ headers: [], rows: [] });
                        return;
                    }

                    const headers = (processedRows[0] as any[])
                        .map((h) => String(h).trim())
                        .filter((h) => h !== "");
                    const dataRows = processedRows
                        .slice(1)
                        .filter((row) => row.some((cell) => cell !== ""));

                    resolve({ headers, rows: dataRows });
                } catch (err) {
                    reject(new Error("No se pudo procesar el Excel. Verifica que sea .xlsx válido."));
                }
            };
            reader.onerror = () => reject(new Error("Error al leer el archivo Excel."));
            reader.readAsArrayBuffer(file);
        });
    };

    // 3. Auto map Word tags with Excel columns
    const autoMapTags = (tags: string[], headers: string[]) => {
        const newMappings: Record<string, string> = {};
        tags.forEach((tag) => {
            const exactMatch = headers.find((h) => h === tag);
            if (exactMatch) {
                newMappings[tag] = exactMatch;
            } else {
                const caseMatch = headers.find(
                    (h) => h.toLowerCase() === tag.toLowerCase(),
                );
                newMappings[tag] = caseMatch || "";
            }
        });
        setMappings(newMappings);
    };

    // Handlers for file selection
    const handleWordSelect = async (file: File) => {
        if (!file.name.endsWith(".docx")) {
            setErrorMessage("Selecciona un archivo .docx válido.");
            return;
        }
        setErrorMessage(null);
        setSuccessMessage(null);
        setGeneratedZip(null);
        setTemplateFile(file);

        try {
            const tags = await extractTagsFromWord(file);
            setWordTags(tags);
            if (excelHeaders.length > 0) autoMapTags(tags, excelHeaders);
        } catch (err: any) {
            setErrorMessage(err.message);
            setTemplateFile(null);
            setWordTags([]);
        }
    };

    const handleExcelSelect = async (file: File) => {
        if (!file.name.endsWith(".xlsx") && !file.name.endsWith(".xls")) {
            setErrorMessage("Selecciona un archivo Excel válido (.xlsx, .xls)");
            return;
        }
        setErrorMessage(null);
        setSuccessMessage(null);
        setGeneratedZip(null);
        setExcelFile(file);

        try {
            const { headers, rows } = await parseExcelFile(file);
            setExcelHeaders(headers);
            setExcelRows(rows);
            if (wordTags.length > 0) autoMapTags(wordTags, headers);
        } catch (err: any) {
            setErrorMessage(err.message);
            setExcelFile(null);
            setExcelHeaders([]);
            setExcelRows([]);
        }
    };

    const handleMappingChange = (tag: string, excelCol: string) => {
        setMappings((prev) => ({ ...prev, [tag]: excelCol }));
        setGeneratedZip(null);
        setSuccessMessage(null);
    };

    // Generate Reports: Word + PDF in a ZIP
    const handleGenerate = async () => {
        if (!templateFile || !excelFile || excelRows.length === 0) return;

        setIsProcessing(true);
        setProgress(0);
        setProgressMessage("Leyendo plantilla...");
        setErrorMessage(null);
        setSuccessMessage(null);
        setGeneratedZip(null);

        try {
            // Read template as ArrayBuffer
            const templateBuffer = await new Promise<ArrayBuffer>(
                (resolve, reject) => {
                    const reader = new FileReader();
                    reader.onload = () => resolve(reader.result as ArrayBuffer);
                    reader.onerror = () => reject(new Error("No se pudo leer la plantilla."));
                    reader.readAsArrayBuffer(templateFile);
                },
            );

            const zip = new JSZip();
            const wordFolder = zip.folder("Word");
            const pdfFolder = zip.folder("PDF");
            const total = excelRows.length;
            const generatedDocs: { fileName: string; blob: Blob }[] = [];

            // Step 1: Generate all DOCX
            setProgressMessage("Generando documentos Word...");

            for (let i = 0; i < total; i++) {
                const row = excelRows[i];
                const patientData: Record<string, string> = {};

                Object.entries(mappings).forEach(([wordTag, excelColName]) => {
                    if (excelColName) {
                        const colIndex = excelHeaders.indexOf(excelColName);
                        if (colIndex !== -1 && row[colIndex] !== undefined) {
                            patientData[wordTag] = String(row[colIndex]);
                        } else {
                            patientData[wordTag] = "";
                        }
                    } else {
                        patientData[wordTag] = "";
                    }
                });

                // Auto-calculate IMC if empty
                const imcKey = Object.keys(patientData).find(
                    (k) => k.toUpperCase().includes("IMC"),
                );
                if (imcKey && (!patientData[imcKey] || patientData[imcKey].trim() === "")) {
                    const pesoKey = Object.keys(patientData).find((k) =>
                        k.toUpperCase().includes("PESO"),
                    );
                    const tallaKey = Object.keys(patientData).find(
                        (k) => k.toUpperCase().includes("TALLA") || k.toUpperCase().includes("ALTURA"),
                    );
                    if (pesoKey && tallaKey && patientData[pesoKey] && patientData[tallaKey]) {
                        const peso = parseFloat(patientData[pesoKey].replace(",", "."));
                        const talla = parseFloat(patientData[tallaKey].replace(",", "."));
                        if (!isNaN(peso) && !isNaN(talla) && talla > 0) {
                            const h = talla > 3 ? talla / 100 : talla;
                            patientData[imcKey] = (peso / (h * h)).toFixed(1);
                        }
                    }
                }

                // Create docx from template using SINGLE BRACE delimiters
                const docZip = new PizZip(templateBuffer);
                const doc = new Docxtemplater(docZip, {
                    paragraphLoop: true,
                    linebreaks: true,
                    delimiters: { start: "{", end: "}" },
                    nullGetter() { return ""; },
                });
                doc.render(patientData);

                const outBlob = doc.getZip().generate({
                    type: "blob",
                    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                });

                // Build filename
                const nameTag = Object.keys(mappings).find((t) => t.toUpperCase().includes("NOMBRE"));
                const cedulaTag = Object.keys(mappings).find((t) => t.toUpperCase().includes("CEDULA"));
                let identifier = "";
                if (nameTag && patientData[nameTag]) identifier = patientData[nameTag];
                else if (cedulaTag && patientData[cedulaTag]) identifier = patientData[cedulaTag];
                else identifier = `Paciente_${i + 1}`;

                const sanitizedId = identifier.replace(/[^a-zA-Z0-9áéíóúÁÉÍÓÚñÑ\s_-]/g, "").trim();
                const fileName = `Signos_Vitales_${sanitizedId || i + 1}.docx`;

                wordFolder!.file(fileName, outBlob);
                generatedDocs.push({ fileName, blob: outBlob });

                setProgress(Math.round(((i + 1) / total) * 50));
            }

            // Step 2: Convert DOCX to PDF via API
            setProgressMessage("Convirtiendo a PDF con LibreOffice...");
            setProgress(50);

            try {
                const BATCH_SIZE = 5;
                const allPdfs: { name: string; data: string }[] = [];

                for (let batchStart = 0; batchStart < generatedDocs.length; batchStart += BATCH_SIZE) {
                    const batch = generatedDocs.slice(batchStart, batchStart + BATCH_SIZE);
                    const formData = new FormData();
                    batch.forEach((doc) => {
                        formData.append("files", doc.blob, doc.fileName);
                    });

                    const response = await fetch("/api/convert-batch", {
                        method: "POST",
                        body: formData,
                    });

                    if (!response.ok) {
                        const err = await response.json();
                        throw new Error(err.error || "Error al convertir a PDF");
                    }

                    const result = await response.json();
                    if (result.pdfs) allPdfs.push(...result.pdfs);

                    const batchProgress = ((batchStart + batch.length) / generatedDocs.length) * 50;
                    setProgress(50 + Math.round(batchProgress));
                }

                // Add PDFs to ZIP
                allPdfs.forEach((pdf) => {
                    const pdfBytes = Uint8Array.from(atob(pdf.data), (c) => c.charCodeAt(0));
                    pdfFolder!.file(pdf.name, pdfBytes);
                });

                setProgress(100);
                setProgressMessage("Empaquetando archivos...");

                const zipBlob = await zip.generateAsync({ type: "blob" });
                setGeneratedZip(zipBlob);
                setSuccessMessage(
                    `${total} archivos Word + ${allPdfs.length} PDFs generados correctamente.`,
                );
            } catch (pdfError: any) {
                // Fallback: deliver Word files only
                console.warn("PDF conversion failed:", pdfError);
                const zipBlob = await zip.generateAsync({ type: "blob" });
                setGeneratedZip(zipBlob);
                setSuccessMessage(`${total} archivos Word generados. PDF falló: ${pdfError.message}`);
            }
        } catch (err: any) {
            console.error(err);
            setErrorMessage(err.message || "Error inesperado al procesar documentos.");
        } finally {
            setIsProcessing(false);
            setProgressMessage("");
        }
    };

    const handleDownload = () => {
        if (!generatedZip) return;
        const url = URL.createObjectURL(generatedZip);
        const a = document.createElement("a");
        a.href = url;
        a.download = `Reportes_Signos_Vitales_${new Date().toISOString().slice(0, 10)}.zip`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    };

    const handleReset = () => {
        setTemplateFile(null);
        setExcelFile(null);
        setExcelHeaders([]);
        setExcelRows([]);
        setWordTags([]);
        setMappings({});
        setProgress(0);
        setProgressMessage("");
        setErrorMessage(null);
        setSuccessMessage(null);
        setGeneratedZip(null);
        // Reset file inputs so the same file can be re-selected
        if (wordInputRef.current) wordInputRef.current.value = "";
        if (excelInputRef.current) excelInputRef.current.value = "";
    };

    return (
        <main className="app-container">
            {/* Header */}
            <header className="header-container">
                <div className="logo-section">
                    <Activity size={36} className="medical-icon" />
                    <div>
                        <h1 style={{ fontSize: "1.5rem", fontWeight: 800 }} className="text-gradient">
                            NEXUS MEDICAL
                        </h1>
                        <p style={{ fontSize: "0.8rem", color: "var(--text-muted)" }}>
                            Servicios Integrales de Salud | Automatización de Fichas
                        </p>
                    </div>
                </div>
                <div style={{ display: "flex", gap: "0.75rem", alignItems: "center" }}>
                    <span style={{ fontSize: "0.85rem", color: "var(--text-muted)" }}>
                        Procesamiento local + LibreOffice
                    </span>
                    <div style={{ width: 8, height: 8, borderRadius: "50%", backgroundColor: "var(--success)", boxShadow: "0 0 8px var(--success)" }} />
                </div>
            </header>

            {/* Dashboard */}
            <section className="dashboard-grid">
                {/* Left Column */}
                <div style={{ display: "flex", flexDirection: "column", gap: "1.5rem" }}>
                    {/* Card 1: Word Template */}
                    <div className="card">
                        <h3 className="card-title">
                            <FileText size={20} style={{ color: "var(--secondary)" }} />
                            1. Plantilla Word (.docx)
                        </h3>
                        <p style={{ fontSize: "0.875rem", color: "var(--text-muted)" }}>
                            Usa marcadores con llaves simples: <code style={{ fontFamily: "var(--font-geist-mono)", backgroundColor: "var(--surface-border)", padding: "2px 4px", borderRadius: 4 }}>{"{NOMBRE}"}</code>
                        </p>

                        <div
                            className={`upload-zone ${isWordDragging ? "active" : ""} ${templateFile ? "success" : ""}`}
                            onDragOver={(e) => { e.preventDefault(); setIsWordDragging(true); }}
                            onDragLeave={() => setIsWordDragging(false)}
                            onDrop={(e) => { e.preventDefault(); setIsWordDragging(false); if (e.dataTransfer.files?.[0]) handleWordSelect(e.dataTransfer.files[0]); }}
                        >
                            <input type="file" ref={wordInputRef} className="file-input" accept=".docx" onChange={(e) => { if (e.target.files?.[0]) handleWordSelect(e.target.files[0]); }} />
                            <UploadCloud size={40} className="upload-icon" />
                            {templateFile ? (
                                <div>
                                    <p style={{ fontWeight: 600, color: "var(--success)" }}>{templateFile.name}</p>
                                    <p style={{ fontSize: "0.75rem", color: "var(--text-muted)", marginTop: "0.25rem" }}>
                                        {(templateFile.size / 1024).toFixed(1)} KB | {wordTags.length} etiquetas detectadas
                                    </p>
                                </div>
                            ) : (
                                <div>
                                    <p style={{ fontWeight: 500 }}>Arrastra tu plantilla aquí o haz clic</p>
                                    <p style={{ fontSize: "0.75rem", color: "var(--text-light)", marginTop: "0.25rem" }}>Solo archivos .docx</p>
                                </div>
                            )}
                        </div>

                        {wordTags.length > 0 && (
                            <div style={{ display: "flex", flexWrap: "wrap", gap: "0.5rem" }}>
                                {wordTags.map((tag) => (
                                    <span key={tag} style={{ fontSize: "0.75rem", fontFamily: "var(--font-geist-mono)", padding: "0.2rem 0.5rem", borderRadius: "4px", backgroundColor: mappings[tag] ? "var(--primary-light)" : "var(--warning-light)", color: mappings[tag] ? "var(--primary-dark)" : "#92400e", border: "1px solid rgba(0,0,0,0.05)" }}>
                                        {"{" + tag + "}"} {mappings[tag] ? "✓" : "?"}
                                    </span>
                                ))}
                            </div>
                        )}
                    </div>

                    {/* Card 2: Excel */}
                    <div className="card">
                        <h3 className="card-title">
                            <FileSpreadsheet size={20} style={{ color: "var(--primary)" }} />
                            2. Datos Excel (.xlsx)
                        </h3>
                        <p style={{ fontSize: "0.875rem", color: "var(--text-muted)" }}>
                            Fila 1 = encabezados de columna. Cada fila siguiente = un paciente.
                        </p>

                        <div
                            className={`upload-zone ${isExcelDragging ? "active" : ""} ${excelFile ? "success" : ""}`}
                            onDragOver={(e) => { e.preventDefault(); setIsExcelDragging(true); }}
                            onDragLeave={() => setIsExcelDragging(false)}
                            onDrop={(e) => { e.preventDefault(); setIsExcelDragging(false); if (e.dataTransfer.files?.[0]) handleExcelSelect(e.dataTransfer.files[0]); }}
                        >
                            <input type="file" ref={excelInputRef} className="file-input" accept=".xlsx,.xls" onChange={(e) => { if (e.target.files?.[0]) handleExcelSelect(e.target.files[0]); }} />
                            <UploadCloud size={40} className="upload-icon" />
                            {excelFile ? (
                                <div>
                                    <p style={{ fontWeight: 600, color: "var(--success)" }}>{excelFile.name}</p>
                                    <p style={{ fontSize: "0.75rem", color: "var(--text-muted)", marginTop: "0.25rem" }}>
                                        {(excelFile.size / 1024).toFixed(1)} KB | {excelRows.length} registros
                                    </p>
                                </div>
                            ) : (
                                <div>
                                    <p style={{ fontWeight: 500 }}>Arrastra tu Excel aquí o haz clic</p>
                                    <p style={{ fontSize: "0.75rem", color: "var(--text-light)", marginTop: "0.25rem" }}>Archivos .xlsx y .xls</p>
                                </div>
                            )}
                        </div>

                        {excelHeaders.length > 0 && (
                            <div style={{ display: "flex", flexWrap: "wrap", gap: "0.4rem" }}>
                                {excelHeaders.map((header) => (
                                    <span key={header} style={{ fontSize: "0.75rem", padding: "0.2rem 0.5rem", borderRadius: "4px", backgroundColor: "rgba(148,163,184,0.1)", color: "var(--text)", border: "1px solid var(--surface-border)" }}>
                                        {header}
                                    </span>
                                ))}
                            </div>
                        )}
                    </div>
                </div>

                {/* Right Column */}
                <div style={{ display: "flex", flexDirection: "column", gap: "1.5rem" }}>
                    {/* Card 3: Mapping */}
                    <div className="card" style={{ flex: 1, minHeight: "300px" }}>
                        <h3 className="card-title">
                            <Settings size={20} style={{ color: "var(--text)" }} />
                            3. Mapear Variables
                        </h3>

                        {wordTags.length === 0 ? (
                            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", flex: 1, color: "var(--text-light)", padding: "2rem 0", gap: "0.5rem" }}>
                                <Sparkles size={32} style={{ opacity: 0.5 }} />
                                <p style={{ textAlign: "center", fontSize: "0.9rem" }}>Carga la plantilla Word para ver sus variables.</p>
                            </div>
                        ) : excelHeaders.length === 0 ? (
                            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", flex: 1, color: "var(--text-light)", padding: "2rem 0", gap: "0.5rem" }}>
                                <Database size={32} style={{ opacity: 0.5 }} />
                                <p style={{ textAlign: "center", fontSize: "0.9rem" }}>Carga el Excel para asociar campos.</p>
                            </div>
                        ) : (
                            <div style={{ display: "flex", flexDirection: "column", gap: "1rem", flex: 1 }}>
                                <p style={{ fontSize: "0.85rem", color: "var(--text-muted)" }}>
                                    Asocia cada variable de la plantilla con su columna Excel.
                                </p>
                                <div className="mapping-list">
                                    {wordTags.map((tag) => (
                                        <div key={tag} className="mapping-row">
                                            <div className="mapping-tag" title={tag}>{"{" + tag + "}"}</div>
                                            <ArrowRight size={16} style={{ color: "var(--text-light)" }} />
                                            <select
                                                className={`mapping-select ${mappings[tag] ? "mapped" : "unmapped"}`}
                                                value={mappings[tag] || ""}
                                                onChange={(e) => handleMappingChange(tag, e.target.value)}
                                            >
                                                <option value="" style={{color: "var(--text-light)" }}>-- No mapear --</option>
                                                {excelHeaders.map((h) => (
                                                    <option style={{color: "var(--text-light)" }} key={h} value={h}>{h}</option>
                                                ))}
                                            </select>
                                        </div>
                                    ))}
                                </div>
                            </div>
                        )}
                    </div>

                    {/* Card 4: Generate */}
                    <div className="card">
                        <h3 className="card-title">
                            <UserCheck size={20} style={{ color: "var(--success)" }} />
                            4. Generar Documentos
                        </h3>

                        {errorMessage && (
                            <div className="alert-banner alert-banner-warning">
                                <AlertTriangle size={20} style={{ flexShrink: 0 }} />
                                <span>{errorMessage}</span>
                            </div>
                        )}

                        {successMessage && (
                            <div className="alert-banner alert-banner-info">
                                <CheckCircle2 size={20} style={{ flexShrink: 0, color: "var(--success)" }} />
                                <span>{successMessage}</span>
                            </div>
                        )}

                        {isProcessing && (
                            <div className="progress-container">
                                <div style={{ display: "flex", justifyContent: "space-between", fontSize: "0.85rem", fontWeight: 600 }}>
                                    <span>{progressMessage || "Procesando..."}</span>
                                    <span>{progress}%</span>
                                </div>
                                <div className="progress-bar-bg">
                                    <div className="progress-bar-fill" style={{ width: `${progress}%` }}></div>
                                </div>
                            </div>
                        )}

                        <div style={{ display: "flex", gap: "1rem", width: "100%" }}>
                            {!generatedZip ? (
                                <button
                                    className="btn btn-primary"
                                    style={{ flex: 1 }}
                                    disabled={!templateFile || !excelFile || excelRows.length === 0 || isProcessing}
                                    onClick={handleGenerate}
                                >
                                    {isProcessing ? (
                                        <><RefreshCw className="spin-loader" size={18} /> Generando {progress}%</>
                                    ) : (
                                        <><Sparkles size={18} /> Generar Word + PDF ({excelRows.length} filas)</>
                                    )}
                                </button>
                            ) : (
                                <button
                                    className="btn"
                                    style={{ flex: 1, backgroundColor: "var(--success)", color: "white", boxShadow: "0 4px 12px rgba(16,185,129,0.2)" }}
                                    onClick={handleDownload}
                                >
                                    <Download size={18} /> Descargar ZIP
                                </button>
                            )}

                            {(templateFile || excelFile) && (
                                <button
                                    className="btn"
                                    style={{ border: "1px solid var(--surface-border)", backgroundColor: "transparent", color: "var(--text-muted)" }}
                                    onClick={handleReset}
                                    disabled={isProcessing}
                                >
                                    Limpiar
                                </button>
                            )}
                        </div>

                        <div style={{ display: "flex", gap: "0.5rem", alignItems: "flex-start", padding: "0.5rem", backgroundColor: "rgba(148,163,184,0.05)", borderRadius: "var(--radius-sm)", border: "1px solid var(--surface-border)" }}>
                            <Info size={16} style={{ color: "var(--primary)", flexShrink: 0, marginTop: "2px" }} />
                            <p style={{ fontSize: "0.75rem", color: "var(--text-muted)", lineHeight: "1.25" }}>
                                <strong>Formato de tags:</strong> Usa llaves simples en tu plantilla Word: {"{NOMBRE}"}, {"{CEDULA}"}, etc.
                                Los nombres deben coincidir con las columnas del Excel.
                            </p>
                        </div>
                    </div>
                </div>
            </section>

            {/* Footer */}
            <footer className="footer-text">
                <Activity size={14} /> NEXUS MEDICAL &copy; {new Date().getFullYear()} | Generador de Fichas Clínicas
            </footer>
        </main>
    );
}
