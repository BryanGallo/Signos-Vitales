# NEXUS MEDICAL - Generador de Fichas de Signos Vitales

Aplicacion web que automatiza la generacion masiva de fichas clinicas de signos vitales.
Toma una plantilla Word (.docx) con marcadores, un Excel con datos de pacientes, y genera documentos Word + PDF individuales por cada paciente.

## Funcionalidades

- Carga de plantilla Word con marcadores `{TAG}`
- Carga de Excel con datos de pacientes
- Mapeo automatico y manual de variables
- Generacion masiva de documentos Word (.docx)
- Conversion automatica a PDF (Word en Windows, LibreOffice en Docker/Linux)
- Descarga en ZIP organizado (carpetas Word/ y PDF/)
- Calculo automatico de IMC si peso y talla estan disponibles
- Procesamiento de fechas Excel (formato dd/mm/yyyy)

## Conversion a PDF - Enfoque Hibrido

| Entorno | Motor PDF | Fidelidad |
|---------|-----------|-----------|
| Windows (local) | Microsoft Word via COM/PowerShell | 100% identico |
| Docker / Linux | LibreOffice headless | ~95% similar |

La app detecta automaticamente el sistema operativo y usa el mejor motor disponible.

## Formato de la Plantilla Word

En tu documento Word, usa llaves simples para los marcadores:

```
Nombre: {NOMBRE}
Cedula: {CEDULA}
Fecha de nacimiento: {FECHA_NACIMIENTO}
Peso: {PESO} kg
Talla: {TALLA} cm
IMC: {IMC}
Tension arterial: {TENSION_ARTERIAL}
```

Los nombres de los tags deben coincidir con los encabezados del Excel (mapeo automatico) o puedes asignarlos manualmente en la interfaz.

## Requisitos

### Desarrollo local (Windows)
- Node.js 18+
- Microsoft Word instalado (para PDF 100% fiel)

### Docker (produccion)
- Docker y Docker Compose

## Instalacion Local

```bash
# Instalar dependencias
npm install

# Desarrollo
npm run dev

# Build de produccion
npm run build
npm start
```

## Docker (recomendado para produccion)

No necesitas instalar nada extra. Docker incluye LibreOffice:

```bash
# Construir y ejecutar
docker compose up --build

# O solo construir la imagen
docker build -t nexus-medical .
docker run -p 3000:3000 nexus-medical
```

La app estara disponible en http://localhost:3000

## Estructura del Proyecto

```
src/
  app/
    page.tsx          # Interfaz principal (client-side)
    layout.tsx        # Layout raiz
    globals.css       # Estilos globales
    api/
      convert-batch/  # API: conversion masiva DOCX -> PDF
      convert-pdf/    # API: conversion individual DOCX -> PDF
```

## Stack Tecnologico

- **Framework**: Next.js 16 (App Router, webpack)
- **UI**: React 19, Lucide Icons, CSS custom
- **Template engine**: docxtemplater + PizZip
- **Excel parser**: SheetJS (xlsx)
- **PDF (Windows)**: Microsoft Word COM Automation via PowerShell
- **PDF (Linux/Docker)**: LibreOffice headless
- **Empaquetado**: JSZip

## Notas Tecnicas

- El bundler es webpack (flag `--webpack`) por compatibilidad con xlsx, pizzip y docxtemplater.
- Las API routes detectan el SO automaticamente para usar Word (Windows) o LibreOffice (Linux).
- `output: "standalone"` optimiza la imagen Docker.
- Las fechas de Excel tipo Date se convierten automaticamente a formato dd/mm/yyyy.
