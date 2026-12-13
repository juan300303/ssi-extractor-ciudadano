"""
Motor Playwright optimizado para el SSI del MEF (ofi5.mef.gob.pe/ssi/).
Combina la lógica probada de ssi-extractor-platform (URL directa, neutralización
de #modAlertassi y polling inteligente) con extracción modular por secciones.
"""

import asyncio
import csv
import io
import logging
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set

from openpyxl import Workbook
from playwright.async_api import (
    Browser,
    BrowserContext,
    Dialog,
    Page,
    TimeoutError as PWTimeout,
    async_playwright,
)

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger("ssi_scraper")

URL_DIRECTA_CUI = "https://ofi5.mef.gob.pe/ssi/Ssi/Index?codigo={cui}&tipo=2"

# Extraído de tu proyecto funcional: elimina el modal de alerta de riesgo #modAlertassi
JS_NEUTRALIZAR_MODAL = """() => {
    let cerradas = 0;
    const modal = document.getElementById('modAlertassi');
    if (modal && (modal.classList.contains('show') || modal.style.display !== 'none')) {
        modal.classList.remove('show');
        modal.style.display = 'none';
        cerradas++;
    }
    const backdrops = document.querySelectorAll('.modal-backdrop');
    if (backdrops.length > 0) {
        backdrops.forEach(b => b.remove());
        cerradas++;
    }
    document.querySelectorAll('.modal.show').forEach(m => {
        m.classList.remove('show');
        m.style.display = 'none';
        cerradas++;
    });
    document.body.classList.remove('modal-open');
    document.body.style.overflow = '';
    document.body.style.paddingRight = '';
    return cerradas;
}"""

# Extraído de tu proyecto funcional: lee pares etiqueta -> valor dentro de #m_datos02
JS_EXTRAER_FINANCIERA = """() => {
    const data = {};
    const container = document.querySelector('#m_datos02') || document;
    const tablas = container.querySelectorAll('table');

    for (const tabla of tablas) {
        const filas = tabla.querySelectorAll('tr');
        for (const fila of filas) {
            const celdas = Array.from(fila.querySelectorAll('td, th')).map(c => c.innerText.trim());
            for (let i = 0; i < celdas.length - 1; i++) {
                const etiqueta = celdas[i].toUpperCase();
                const valor = celdas[i + 1].trim().replace(/DETALLE/gi, '').trim();

                if ((etiqueta.includes('COSTO TOTAL') || etiqueta.includes('COSTO DE LA INVERSIÓN') || etiqueta.includes('COSTO ACTUALIZADO')) && !data.costo_actualizado) {
                    data.costo_actualizado = valor;
                } else if (etiqueta.includes('MONTO VIABLE') && !data.monto_viable) {
                    data.monto_viable = valor;
                } else if (etiqueta.includes('DEVENGADO ACUMULADO') && !data.devengado_acumulado) {
                    data.devengado_acumulado = valor;
                } else if (etiqueta.includes('PIA') && !data.pia) {
                    data.pia = valor;
                } else if (etiqueta.includes('PIM') && !etiqueta.includes('AVANCE') && !data.pim) {
                    data.pim = valor;
                } else if (etiqueta.includes('CERTIFICADO') && !data.certificado) {
                    data.certificado = valor;
                } else if (etiqueta.includes('COMPROMISO') && !data.compromiso_anual) {
                    data.compromiso_anual = valor;
                } else if (etiqueta.includes('DEVENGADO') && !etiqueta.includes('ACUMULADO')
                           && !etiqueta.includes('FECHA') && !etiqueta.includes('AVANCE') && !data.devengado_anio_vigente) {
                    data.devengado_anio_vigente = valor;
                } else if (etiqueta.includes('AVANCE FINANCIERO') && !data.avance_financiero_pct) {
                    data.avance_financiero_pct = valor;
                }
            }
        }
    }
    return data;
}"""

# Extractor genérico por pares clave-valor de cualquier contenedor de sección del SSI
JS_EXTRAER_TABLA_GENERICA = """(selectorContenedor) => {
    const pares = {};
    const container = document.querySelector(selectorContenedor) || document.body;
    container.querySelectorAll('tr').forEach(fila => {
        const celdas = Array.from(fila.querySelectorAll('td, th')).map(c => c.innerText.trim());
        for (let i = 0; i < celdas.length - 1; i += 2) {
            const k = celdas[i].toUpperCase();
            const v = celdas[i + 1].replace(/\\s+/g, ' ').trim();
            if (k && v) pares[k] = v;
        }
    });
    // Soporte para atributos data-ssi-field (entorno de prueba local)
    document.querySelectorAll('[data-ssi-field]').forEach(el => {
        pares['__ATTR__' + el.getAttribute('data-ssi-field')] = el.textContent.trim();
    });
    return pares;
}"""

# Mapeo de campos del frontend hacia las secciones reales del SSI
CAMPOS_FINANCIEROS = {
    "monto_viable", "costo_actualizado", "pia", "pim", "certificado",
    "compromiso_anual", "devengado_anio_vigente", "devengado_acumulado",
    "avance_financiero_pct", "saldo_por_devengar",
}

CAMPOS_GENERALES = {
    "codigo_snip", "nombre_inversion", "estado_inversion", "situacion",
    "fecha_viabilidad", "unidad_formuladora", "unidad_ejecutora",
    "cadena_funcional", "beneficiarios", "departamento", "provincia",
    "distrito", "ubigeo", "coordenadas_lat_lon",
}

CAMPOS_CONTRATACIONES = {
    "procedimientos_seleccion", "contratos_suscritos", "monto_adjudicado",
    "contratista_principal", "fecha_suscripcion", "obras_por_impuestos_oxi",
}

CAMPOS_SEGUIMIENTO = {
    "avance_fisico_pct", "fecha_inicio_obra", "fecha_termino_actualizada",
    "estado_situacional_obra", "modalidad_ejecucion", "problematica_registrada",
}

CAMPOS_MODIFICACIONES = {
    "nro_modificaciones", "variacion_costo_pct", "fecha_ultimo_f08a", "consistencia_et",
}

CAMPOS_CIERRE = {
    "estado_cierre_f9", "fecha_registro_cierre", "liquidacion_financiera_monto", "entidad_receptora",
}


def limpiar_cui(cui: Any) -> str:
    return str(cui).split(".")[0].strip()


def _mapear_pares_a_campos(pares: Dict[str, str], selected_fields: List[str]) -> Dict[str, str]:
    """Asocia etiquetas extraídas de tablas HTML SSI a las claves del frontend."""
    out: Dict[str, str] = {}
    reglas = {
        "codigo_snip": ["SNIP"],
        "nombre_inversion": ["NOMBRE DE LA INVERSI", "NOMBRE DEL PROYECTO", "INVERSIÓN"],
        "estado_inversion": ["ESTADO"],
        "situacion": ["SITUACIÓN", "SITUACION"],
        "fecha_viabilidad": ["FECHA DE VIABILIDAD", "VIABILIDAD"],
        "unidad_formuladora": ["UNIDAD FORMULADORA", "UF"],
        "unidad_ejecutora": ["UNIDAD EJECUTORA DE INVERSI", "UEI", "UNIDAD EJECUTORA"],
        "cadena_funcional": ["FUNCIÓN", "CADENA FUNCIONAL"],
        "beneficiarios": ["BENEFICIARIOS"],
        "departamento": ["DEPARTAMENTO"],
        "provincia": ["PROVINCIA"],
        "distrito": ["DISTRITO"],
        "ubigeo": ["UBIGEO"],
        "avance_fisico_pct": ["AVANCE FÍSICO", "AVANCE FISICO"],
        "estado_situacional_obra": ["SITUACIÓN DE LA OBRA", "ESTADO SITUACIONAL"],
        "modalidad_ejecucion": ["MODALIDAD DE EJECUCIÓN", "MODALIDAD"],
        "contratista_principal": ["CONTRATISTA", "PROVEEDOR"],
        "monto_adjudicado": ["MONTO ADJUDICADO", "MONTO CONTRATADO"],
        "estado_cierre_f9": ["FORMATO 09", "CIERRE DE INVERSIÓN"],
    }

    for field_key in selected_fields:
        attr_key = f"__ATTR__{field_key}"
        if attr_key in pares:
            out[field_key] = pares[attr_key]
            continue
        patrones = reglas.get(field_key, [])
        for k_tabla, val_tabla in pares.items():
            if k_tabla.startswith("__ATTR__"):
                continue
            if any(p in k_tabla for p in patrones):
                out[field_key] = val_tabla
                break
    return out


@dataclass
class ScraperConfig:
    target: str = "mef"  # "mef" o "local"
    local_url: str = "http://127.0.0.1:8000/mock-ssi"
    auto_dismiss_alerts: bool = True
    timeout_seconds: int = 45
    max_retries: int = 3
    retry_delay_seconds: int = 2
    concurrency: int = 2  # 2 workers es óptimo para AWS EC2 t2.micro/t3.micro (1GB RAM)
    headless: bool = True


@dataclass
class ExtractionResult:
    cui: str
    status: str  # "ok" | "no_data" | "error"
    data: Dict[str, Any] = field(default_factory=dict)
    alerts_closed: int = 0
    retries_used: int = 0
    error: Optional[str] = None


class SSIScraper:
    def __init__(self, config: ScraperConfig):
        self.config = config

    def _secciones_requeridas(self, selected_fields: List[str]) -> Set[str]:
        s = set(selected_fields)
        req: Set[str] = set()
        if s & CAMPOS_GENERALES or not s:
            req.add("general")
        if s & CAMPOS_FINANCIEROS:
            req.add("financiera")
        if s & CAMPOS_CONTRATACIONES:
            req.add("contrataciones")
        if s & CAMPOS_SEGUIMIENTO:
            req.add("seguimiento")
        if s & CAMPOS_MODIFICACIONES:
            req.add("modificaciones")
        if s & CAMPOS_CIERRE:
            req.add("cierre")
        return req

    async def _neutralizar_alertas(self, page: Page) -> int:
        if not self.config.auto_dismiss_alerts:
            return 0
        try:
            cerradas = await page.evaluate(JS_NEUTRALIZAR_MODAL)
            return int(cerradas or 0)
        except Exception:
            return 0

    async def _esperar_montos_financieros(self, page: Page, max_seg: float = 8.0) -> None:
        """Espera inteligente de hasta 8s a que carguen números en #m_datos02 (de tu proyecto base)."""
        loop = asyncio.get_running_loop()
        inicio = loop.time()
        while loop.time() - inicio < max_seg:
            txt = await page.evaluate(
                "() => { const s = document.querySelector('#m_datos02'); return s ? s.innerText : ''; }"
            )
            if txt and re.search(r"\d{1,3}(,\d{3})*(\.\d{2})", txt):
                return
            await asyncio.sleep(0.45)

    async def _abrir_y_extraer_seccion(
        self, page: Page, btn_selectores: List[str], contenedor: str, selected_fields: List[str]
    ) -> Dict[str, str]:
        for sel in btn_selectores:
            try:
                loc = page.locator(sel).first
                if await loc.is_visible(timeout=800):
                    await self._neutralizar_alertas(page)
                    await loc.click(timeout=3000)
                    await page.wait_for_timeout(700)
                    break
            except Exception:
                continue
        pares = await page.evaluate(JS_EXTRAER_TABLA_GENERICA, contenedor)
        return _mapear_pares_a_campos(pares, selected_fields)

    async def scrape_single_cui(
        self,
        page: Page,
        cui_raw: str,
        selected_fields: List[str],
        log_cb: Optional[Callable[[str, str], None]] = None,
    ) -> ExtractionResult:
        cui = limpiar_cui(cui_raw)
        timeout_ms = self.config.timeout_seconds * 1000
        secciones = self._secciones_requeridas(selected_fields)
        alerts_total = 0
        ultimo_error: Optional[str] = None

        def emit(msg: str, level: str = "info") -> None:
            logger.info("[%s] %s", cui, msg)
            if log_cb:
                log_cb(msg, level)

        async def on_dialog(dialog: Dialog) -> None:
            nonlocal alerts_total
            if self.config.auto_dismiss_alerts:
                alerts_total += 1
                await dialog.accept()
            else:
                await dialog.dismiss()

        page.on("dialog", lambda d: asyncio.create_task(on_dialog(d)))

        for intento in range(self.config.max_retries + 1):
            try:
                if intento > 0:
                    espera = self.config.retry_delay_seconds * intento
                    emit(f"CUI {cui}: reintento {intento}/{self.config.max_retries} en {espera}s...", "warn")
                    await asyncio.sleep(espera)

                if self.config.target == "local":
                    await page.goto(self.config.local_url, wait_until="domcontentloaded", timeout=timeout_ms)
                    alerts_total += await self._neutralizar_alertas(page)
                    await page.locator("#txtCodigo").fill(cui)
                    await page.locator("#btnBuscar").click()
                    await page.locator('#ssi-results-ready[data-ready="true"]').wait_for(
                        state="attached", timeout=timeout_ms
                    )
                    alerts_total += await self._neutralizar_alertas(page)
                    pares = await page.evaluate(JS_EXTRAER_TABLA_GENERICA, "body")
                    datos = {"cui": cui, **_mapear_pares_a_campos(pares, selected_fields)}
                else:
                    # RUTA PROBADA DE TU PROYECTO FUNCIONAL: navegación directa por CUI
                    url = URL_DIRECTA_CUI.format(cui=cui)
                    await page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
                    alerts_total += await self._neutralizar_alertas(page)

                    datos: Dict[str, Any] = {"cui": cui}

                    # 1. Datos Generales / Ubicación (suelen cargar por defecto en #m_datos01 o body)
                    if "general" in secciones:
                        pares_gral = await page.evaluate(JS_EXTRAER_TABLA_GENERICA, "#m_datos01")
                        datos.update(_mapear_pares_a_campos(pares_gral, selected_fields))

                    # 2. Ejecución Financiera (lógica exacta de tu proyecto funcional)
                    if "financiera" in secciones:
                        await page.wait_for_selector("#btn_finan", timeout=15000)
                        alerts_total += await self._neutralizar_alertas(page)
                        await page.evaluate("() => document.getElementById('btn_finan')?.click()")
                        await self._esperar_montos_financieros(page, max_seg=8.0)

                        fin_res = await page.evaluate(JS_EXTRAER_FINANCIERA)
                        for k in CAMPOS_FINANCIEROS:
                            if k in selected_fields and k in fin_res:
                                datos[k] = fin_res[k]

                    # 3. Secciones modulares adicionales (botones SSI estándar)
                    if "contrataciones" in secciones:
                        datos.update(await self._abrir_y_extraer_seccion(
                            page, ["#btn_contra", "a:has-text('Contrataciones')", "button:has-text('Contrataciones')"],
                            "#m_datos03", selected_fields
                        ))
                    if "seguimiento" in secciones:
                        datos.update(await self._abrir_y_extraer_seccion(
                            page, ["#btn_f12b", "#btn_segui", "button:has-text('Formato 12-B')", "button:has-text('Ejecución Física')"],
                            "#m_datos04", selected_fields
                        ))
                    if "modificaciones" in secciones:
                        datos.update(await self._abrir_y_extraer_seccion(
                            page, ["#btn_modif", "button:has-text('Modificaciones')", "button:has-text('Formato 08-A')"],
                            "#m_datos05", selected_fields
                        ))
                    if "cierre" in secciones:
                        datos.update(await self._abrir_y_extraer_seccion(
                            page, ["#btn_cierre", "button:has-text('Cierre')", "button:has-text('Formato 09')"],
                            "#m_datos06", selected_fields
                        ))

                    if "enlace_ficha_oficial" in selected_fields:
                        datos["enlace_ficha_oficial"] = url
                    if "alerta_detectada_texto" in selected_fields:
                        datos["alerta_detectada_texto"] = (
                            f"{alerts_total} alerta(s) neutralizada(s)" if alerts_total else "Sin alerta"
                        )

                campos_con_dato = [v for k, v in datos.items() if k != "cui" and v not in (None, "")]
                estado = "ok" if campos_con_dato else "no_data"
                emit(f"CUI {cui}: {estado.upper()} (alertas cerradas: {alerts_total})", "ok" if estado == "ok" else "warn")

                return ExtractionResult(
                    cui=cui,
                    status=estado,
                    data=datos,
                    alerts_closed=alerts_total,
                    retries_used=intento,
                )

            except (PWTimeout, Exception) as exc:
                ultimo_error = str(exc).strip().splitlines()[0]
                emit(f"CUI {cui}: error intento {intento + 1}: {ultimo_error[:120]}", "err")

        return ExtractionResult(
            cui=cui,
            status="error",
            data={"cui": cui},
            alerts_closed=alerts_total,
            retries_used=self.config.max_retries,
            error=ultimo_error or "Error desconocido",
        )


async def lanzar_navegador(p, headless: bool = True) -> Browser:
    """Abre Chromium de Playwright o hace fallback a Edge/Chrome del sistema (de tu proyecto base)."""
    args = ["--no-sandbox", "--disable-setuid-sandbox", "--disable-dev-shm-usage", "--disable-gpu"]
    try:
        return await p.chromium.launch(headless=headless, args=args)
    except Exception as err:
        for canal in ("msedge", "chrome"):
            try:
                return await p.chromium.launch(channel=canal, headless=headless, args=args)
            except Exception:
                continue
        raise RuntimeError("No se encontró navegador. Ejecuta: playwright install chromium") from err


async def configurar_bloqueo_recursos(context: BrowserContext) -> None:
    """Bloquea imágenes, fuentes y medios para acelerar lotes de 192+ CUIs y ahorrar RAM en AWS."""
    async def intercept(route):
        if route.request.resource_type in ("image", "media", "font"):
            await route.abort()
        else:
            await route.continue_()

    await context.route("**/*", intercept)


def generar_excel_bytes(results: List[ExtractionResult], selected_fields: List[str]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Extraccion_SSI"

    columns = list(dict.fromkeys(["cui"] + selected_fields))
    ws.append(columns + ["estado_extraccion", "alertas_cerradas", "reintentos", "error"])

    for r in results:
        row = [r.data.get(col, "") for col in columns]
        row.extend([r.status, r.alerts_closed, r.retries_used, r.error or ""])
        ws.append(row)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generar_csv_bytes(results: List[ExtractionResult], selected_fields: List[str]) -> bytes:
    columns = list(dict.fromkeys(["cui"] + selected_fields))
    headers = columns + ["estado_extraccion", "alertas_cerradas", "reintentos", "error"]
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(headers)

    for r in results:
        row = []
        for col in columns:
            val = str(r.data.get(col, ""))
            # Previene inyección de fórmulas en Excel
            if val.startswith(("=", "+", "-", "@")):
                val = f"'{val}"
            row.append(val)
        row.extend([r.status, r.alerts_closed, r.retries_used, r.error or ""])
        writer.writerow(row)

    return ("\ufeff" + output.getvalue()).encode("utf-8")