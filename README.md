# Inversión Abierta · SSI Extractor (MEF / ANIN)

Plataforma web de código abierto inspirada en el **Sistema de Seguimiento de Inversiones (SSI)** del **Ministerio de Economía y Finanzas (MEF)** del Perú, diseñada para desbloquear todas las secciones del SSI y permitir la selección granular de campos antes de ejecutar extracciones masivas de listas completas de CUIs (por ejemplo, **192, 500 o hasta 2,000 CUIs**) mediante **Python + Playwright**.

## Características principales

- **Frontend puro sin frameworks**: Construido exclusivamente con HTML5 (`frontend/index.html`), CSS3 (`frontend/style.css`) y JavaScript vanilla (`frontend/script.js`).
- **Identidad institucional y logos**: Incluye logo original de la plataforma, **MEF** y **AWS**.
- **Modo oscuro y multilingüe**: Cambio reactivo en tiempo real entre **Español (`es`)**, **English (`en`)**, **Runasimi / Quechua (`qu`)** y **Aymar aru / Aymara (`ay`)**.
- **Personalización de pestaña**: Permite subir un logo `.png` o `.jpg` como favicon dinámico del navegador.
- **Carga masiva de CUIs (192+ proyectos)**: Por texto (separado por líneas, comas o espacios) o importando archivos **Excel (`.xlsx`, `.xls`, `.csv`)** con detección automática de columna y paginación en cola/tabla.
- **Resiliencia estatal automatizada**: Cierre automático de modales y diálogos bloqueantes del portal MEF, tolerancia configurable en segundos (`timeout`), número de reintentos con espera incremental y concurrencia paralela.

---

## Arquitectura Gratuita en AWS (Capa Gratuita / Free Tier)

Para desplegar la plataforma de forma gratuita con un **link público HTTPS** accesible por cualquier ciudadano:

1. **Amazon S3 + Amazon CloudFront (o AWS Amplify Hosting)**
   - Aloja el frontend estático puro (`frontend/`).
   - **Capa gratuita**: CloudFront incluye **1 TB/mes** de transferencia saliente y **10 millones de solicitudes HTTP/HTTPS Always Free**. AWS Amplify permite conectar directamente el repositorio público de GitHub con despliegue automático.
2. **AWS Certificate Manager (ACM)**
   - Emite certificados **SSL/TLS públicos gratuitos** para servir el link bajo `https://`.
3. **Cómputo para Python + Playwright (2 opciones gratuitas)**:
   - **Opción A — Amazon EC2 (`t2.micro` / `t3.micro` con Docker)**: **750 horas/mes gratuitas** durante 12 meses usando el `Dockerfile` incluido. *(Recomendación: habilitar 1–2 GB de swap para ejecutar Chromium headless con 2–3 pestañas paralelas).*
   - **Opción B — AWS Lambda (Container Image) + Amazon API Gateway**: **1 millón de solicitudes y 400,000 GB-segundos/mes Always Free**, ejecutando lotes divididos de CUIs bajo demanda sin servidor encendido 24/7.
4. **Amazon SQS + Amazon S3 (Resultados Excel)**
   - **SQS (1 millón de mensajes/mes Always Free)** encola listas largas (192+ CUIs) evitando timeouts de red; los `.xlsx` generados se almacenan temporalmente en **S3 (5 GB Free Tier)** para descarga por enlace prefirmado.
5. **Amazon CloudWatch + AWS IAM**
   - **CloudWatch (5 GB de logs Always Free)** registra el historial de reintentos y alertas cerradas; **IAM** (gratuito) asegura permisos mínimos entre servicios.

---

## Impacto Social en Beneficio de la Comunidad

1. **Vigilancia ciudadana y control social**: Permite a juntas vecinales, comités de vigilancia, municipalidades, investigadores y periodistas auditar masivamente cientos de proyectos (colegios, hospitales, agua potable, obras de la **ANIN**) en minutos en lugar de consultar CUI por CUI.
2. **Detección temprana de obras paralizadas o con sobrecostos**: Al cruzar en un solo archivo Excel la ejecución física (**Formato 12-B**), financiera (**SIAF**) y modificaciones (**Formato 08-A**), facilita identificar proyectos estancados antes de que afecten a la población.
3. **Inclusión lingüística intercultural**: Incorpora traducción completa al **Quechua (Runasimi)** y **Aymara (Aymar aru)** para acercar la fiscalización de la inversión pública a comunidades andinas.
4. **Software libre y acceso equitativo**: Al publicarse en un repositorio público de GitHub y desplegarse en la capa gratuita de AWS, cualquier gobierno local con recursos limitados o ciudadano puede acceder mediante un enlace web sin licencias comerciales.

---

## Ejecución local

### Opción 1: Backend Python + FastAPI + Playwright
```bash
pip install -r backend/requirements.txt
playwright install chromium
uvicorn backend.app:app --host 0.0.0.0 --port 8000
```

### Opción 2: CLI directo en Python con configuración exportada
```bash
python backend/scraper.py --config ssi_extraction_config.json --output resultados_192_cuis.xlsx
```

### Opción 3: Servidor Node/Express integrado (Puerto 3000)
```bash
npm install
npm run dev
```
