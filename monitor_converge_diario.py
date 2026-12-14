#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Monitor Diario Automatizado de INIA Converge
============================================
1. Rastrea el portal https://inia.uy/Converge y todas sus categorías/subcategorías.
2. Compara las soluciones online con las registradas localmente en el catálogo.
3. Si detecta una o más soluciones nuevas:
   - Extrae enlaces a reporte PDF, informe técnico detallado, testimonio (video/PDF), ficha gráfica y web oficial.
   - Infiere la fecha real de publicación mediante la cabecera HTTP 'Last-Modified'.
   - Extrae el período de evaluación analizando el contenido del reporte PDF mediante Gemini 2.5 Flash (con fallback a regex).
   - Agrega las soluciones a la base y regenera todos los artefactos (Excel, PDF, CSV, JSON, index.html).
4. Compatible para ejecución en GitHub Actions y de forma local en Windows/Linux.
"""

import os
import sys
import json
import time
import re
import html
import ssl
import smtplib
import unicodedata
import subprocess
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from urllib.parse import urljoin, unquote, urlparse, urlsplit, urlunsplit
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import parsedate_to_datetime
import requests
from bs4 import BeautifulSoup

try:
    import fitz  # PyMuPDF para analizar texto en PDF
except ImportError:
    fitz = None

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
JSON_FILE = os.path.join(BASE_DIR, "soluciones_inia_converge.json")
BASE_JSON_FILE = os.path.join(BASE_DIR, "soluciones_converge_fechas_completas.json")
LOG_FILE = os.path.join(BASE_DIR, "monitor_converge.log")
PORTAL_URL = "https://inia.uy/Converge"
ALERT_RECIPIENTS = ["elpablogomez@gmail.com", "alutenberg@inia.org.uy"]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

CATEGORY_MAP = {
    "vegetal-extensivo": "Vegetal Extensivo",
    "vegetal-intensivo": "Vegetal Intensivo",
    "producción-animal": "Producción Animal",
    "produccion-animal": "Producción Animal",
    "producci%c3%b3n-animal": "Producción Animal",
}

SUBCATEGORY_MAP = {
    "agricultura-de-precisión": "Agricultura De Precisión",
    "agricultura-de-precision": "Agricultura De Precisión",
    "agricultura-de-precisi%c3%b3n": "Agricultura De Precisión",
    "arroz": "Arroz",
    "control-de-aplicaciones": "Control De Aplicaciones",
    "control-de-aplicación": "Control De Aplicación",
    "control-de-aplicacion": "Control De Aplicación",
    "control-de-aplicaci%c3%b3n": "Control De Aplicación",
    "forestal": "Forestal",
    "monitoreo-fitosanitario": "Monitoreo Fitosanitario",
    "avicola": "Avicola",
    "avícola": "Avicola",
    "av%c3%adcola": "Avicola",
    "ganadería": "Ganadería",
    "ganaderia": "Ganadería",
    "ganader%c3%ada": "Ganadería",
    "lechería": "Lechería",
    "lecheria": "Lechería",
    "lecher%c3%ada": "Lechería",
    "porcinos": "Porcinos",
    "gestión-de-operaciones": "Gestión De Operaciones",
    "gestion-de-operaciones": "Gestión De Operaciones",
    "gesti%c3%b3n-de-operaciones": "Gestión De Operaciones",
    "hidroponia": "Hidroponia",
    "riego": "Riego",
}

def log(msg: str):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {msg}"
    print(line)
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass

def normalize_name(s: str) -> str:
    s = unicodedata.normalize("NFKD", str(s)).encode("ASCII", "ignore").decode()
    return re.sub(r"[\s\-_]+", "", s).lower()

def strip_accents(s: str) -> str:
    return unicodedata.normalize("NFKD", str(s)).encode("ASCII", "ignore").decode().lower()

def clean_resource_url(u: str) -> str:
    if not u or u.strip() == "-":
        return "-"
    p = urlsplit(u.strip())
    path = re.sub(r"/+", "/", p.path).replace(" ", "%20")
    return urlunsplit((p.scheme, p.netloc, path, p.query, p.fragment))

def get_known_data():
    target = BASE_JSON_FILE if os.path.exists(BASE_JSON_FILE) else JSON_FILE
    if not os.path.exists(target):
        return []
    try:
        with open(target, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        log(f"Error leyendo base conocida {target}: {e}")
        return []

def format_category(raw: str) -> str:
    cleaned = unquote(raw).lower().strip().replace(" ", "-")
    return CATEGORY_MAP.get(cleaned, unquote(raw).replace("-", " ").title())

def format_subcategory(raw: str) -> str:
    cleaned = unquote(raw).lower().strip().replace(" ", "-")
    return SUBCATEGORY_MAP.get(cleaned, unquote(raw).replace("-", " ").title())

def get_gemini_api_key() -> str:
    key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not key:
        key_path = os.path.expanduser(r"~\.gemini\credentials\gemini_api_key.txt")
        if os.path.exists(key_path):
            try:
                with open(key_path, "r", encoding="utf-8") as f:
                    key = f.read().strip()
            except Exception:
                pass
    return key

def extract_period_with_gemini(pdf_text: str, session: requests.Session) -> str:
    api_key = get_gemini_api_key()
    if not api_key or not pdf_text or len(pdf_text.strip()) < 50:
        return ""

    prompt = (
        "Analiza el siguiente texto extraído del reporte técnico de verificación de INIA Converge "
        "y extrae de forma concisa el 'Período de Verificación Técnica' (cuándo y dónde se realizaron las "
        "pruebas a campo, por ejemplo: 'Octubre 2025 (INIA La Estanzuela)', 'Setiembre 2024 a Febrero 2025', "
        "'Junio 2024 a Junio 2025 (INIA Las Brujas)'). "
        "Responde ÚNICAMENTE con una línea con el período formateado, sin asteriscos, sin comillas y sin texto adicional.\n\n"
        f"Texto del reporte:\n{pdf_text[:4000]}"
    )

    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.1
        }
    }

    try:
        resp = session.post(url, json=payload, timeout=25)
        if resp.status_code == 200:
            data = resp.json()
            candidate = data["candidates"][0]["content"]["parts"][0]["text"].strip()
            clean_period = candidate.strip().strip('"').strip("'")
            if clean_period and len(clean_period) < 100:
                log(f"  [Gemini 2.5 Flash] Período de verificación extraído: {clean_period}")
                return clean_period
        else:
            log(f"  [Gemini] Respuesta HTTP {resp.status_code}: {resp.text[:150]}")
    except Exception as e:
        log(f"  [Gemini] Error al consultar API de Gemini: {e}")

    return ""

def crawl_portal(session: requests.Session):
    log("Rastreando categorías y soluciones en INIA Converge...")
    r = session.get(PORTAL_URL, timeout=25)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")

    # 1. Encontrar categorías principales
    cat_urls = []
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if any(c in href.lower() for c in ["producci", "vegetal-extensivo", "vegetal-intensivo"]):
            url = urljoin(PORTAL_URL, href)
            if url not in cat_urls:
                cat_urls.append(url)

    # 2. Encontrar subcategorías
    subcat_urls = []
    for cat in cat_urls:
        try:
            r_cat = session.get(cat, timeout=25)
            soup_cat = BeautifulSoup(r_cat.text, "html.parser")
            for a in soup_cat.find_all("a", href=True):
                href = a["href"]
                if "/converge/" in href.lower():
                    url = urljoin(cat, href)
                    parts = [p for p in urlparse(url).path.strip("/").split("/") if p]
                    if len(parts) == 3 and url not in subcat_urls and url not in cat_urls:
                        subcat_urls.append(url)
        except Exception as e:
            log(f"Aviso al acceder a categoría {cat}: {e}")

    # 3. Encontrar páginas de soluciones individuales
    solutions = {}
    for sub in subcat_urls:
        try:
            r_sub = session.get(sub, timeout=25)
            soup_sub = BeautifulSoup(r_sub.text, "html.parser")
            for a in soup_sub.find_all("a", href=True):
                href = a["href"]
                if "/converge/" in href.lower():
                    url = urljoin(sub, href)
                    parts = [p for p in urlparse(url).path.strip("/").split("/") if p]
                    if len(parts) == 4:
                        sol_name = unquote(parts[3])
                        raw_cat = parts[1]
                        raw_subcat = parts[2]
                        url_key = url.lower().rstrip("/")
                        if url_key not in solutions:
                            solutions[url_key] = {
                                "name": sol_name,
                                "url": url,
                                "raw_cat": raw_cat,
                                "raw_subcat": raw_subcat
                            }
        except Exception as e:
            log(f"Aviso al acceder a subcategoría {sub}: {e}")

    return solutions

def parse_solution_page_html(html_text: str, url: str, sol_slug: str) -> dict:
    """Extrae los enlaces y recursos visibles directamente en el HTML de una ficha de INIA Converge."""
    soup = BeautifulSoup(html_text, "html.parser")

    display_name = sol_slug
    for img in soup.find_all("img"):
        alt = img.get("alt", "").strip()
        if alt and normalize_name(alt) == normalize_name(sol_slug):
            display_name = alt
            break

    parsed = {
        "display_name": display_name,
        "reporte_verificacion": "-",
        "informe_detallado": "-",
        "testimonio_validacion": "-",
        "tipo_testimonio": "-",
        "ficha_grafica": "-",
        "pagina_web": "-",
    }

    inia_social = [
        "facebook.com/inia", "twitter.com/inia", "x.com/inia",
        "youtube.com/user/inia", "youtube.com/@inia",
        "instagram.com/inia", "linkedin.com/company/inia",
    ]
    fallback_ext_links = []

    for a in soup.find_all("a", href=True):
        raw_href = a["href"].strip()
        if not raw_href or raw_href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        href = clean_resource_url(urljoin(url, raw_href))
        text = strip_accents(a.get_text(strip=True))
        href_lower = href.lower()
        file_name = unquote(os.path.basename(urlparse(href).path)).lower()

        if any(ign in href_lower for ign in inia_social):
            continue

        if ("testimonio" in file_name or "video" in file_name or "testimonio" in text) and (
            any(ext in file_name for ext in [".pdf", ".mp4"]) or "youtu" in href_lower
        ):
            parsed["testimonio_validacion"] = href
            parsed["tipo_testimonio"] = "Video" if (".mp4" in file_name or "youtu" in href_lower) else "PDF"
        elif ("informe" in file_name or "detallado" in text) and file_name.endswith(".pdf"):
            parsed["informe_detallado"] = href
        elif ("reporte" in file_name or "reporte" in text) and file_name.endswith(".pdf"):
            parsed["reporte_verificacion"] = href
        elif "pagina web" in text or "sitio web" in text:
            parsed["pagina_web"] = href
        elif sol_slug.lower() in href_lower and "inia.uy" not in href_lower and not any(
            s in href_lower for s in ["facebook", "twitter", "x.com", "youtube", "youtu.be", "instagram", "linkedin"]
        ):
            fallback_ext_links.append(href)

    if parsed["pagina_web"] == "-" and fallback_ext_links:
        parsed["pagina_web"] = fallback_ext_links[0]

    for img in soup.find_all("img"):
        src = img.get("src", "").strip()
        if src and any(term in unquote(src).lower() for term in ["ficha", sol_slug.lower(), "paginasproductos"]):
            parsed["ficha_grafica"] = clean_resource_url(urljoin(url, src))
            break

    return parsed


def enrich_report_metadata(
    session: requests.Session,
    item: dict,
    sol_slug: str,
    refresh_report: bool = True,
    refresh_testimonio: bool = True,
):
    """Completa informe detallado, fechas HTTP Last-Modified y período de evaluación desde los PDFs."""
    if refresh_report and item["informe_detallado"] == "-":
        for cand_name in [f"Informe_{sol_slug}.pdf", f"Informe%20{sol_slug}.pdf"]:
            candidate = f"https://inia.uy/sites/default/files/gras/contenidogras/Reportes/Converge/PaginasProductos/{sol_slug}/{cand_name}"
            try:
                head_cand = session.head(candidate, timeout=10)
                if head_cand.status_code == 200:
                    item["informe_detallado"] = clean_resource_url(candidate)
                    break
            except Exception:
                pass

    if refresh_report and item["reporte_verificacion"] != "-":
        try:
            r_rep = session.head(item["reporte_verificacion"], timeout=10)
            if r_rep.status_code == 200 and "Last-Modified" in r_rep.headers:
                dt = parsedate_to_datetime(r_rep.headers["Last-Modified"])
                item["fecha_publicacion_web"] = dt.strftime("%Y-%m-%d")
                if item.get("fecha_publicacion", "-") == "-":
                    item["fecha_publicacion"] = dt.strftime("%Y-%m-%d")
        except Exception as e:
            log(f"Error obteniendo fecha reporte: {e}")

    if refresh_testimonio and item["testimonio_validacion"] != "-":
        try:
            r_test = session.head(item["testimonio_validacion"], timeout=10)
            if r_test.status_code == 200 and "Last-Modified" in r_test.headers:
                dt = parsedate_to_datetime(r_test.headers["Last-Modified"])
                item["fecha_testimonio"] = dt.strftime("%Y-%m-%d")
        except Exception as e:
            log(f"Error obteniendo fecha testimonio: {e}")

    if refresh_report and fitz and item["reporte_verificacion"] != "-":
        try:
            r_pdf = session.get(item["reporte_verificacion"], timeout=20)
            if r_pdf.status_code == 200:
                doc = fitz.open(stream=r_pdf.content, filetype="pdf")
                txt = " ".join(p.get_text() for p in doc)

                gemini_period = extract_period_with_gemini(txt, session)
                if gemini_period:
                    item["periodo_evaluacion"] = gemini_period
                elif item.get("periodo_evaluacion", "-") == "-":
                    m = re.search(
                        r"(?:entre|durante|desde|en|con siembra realizada el)\s+([0-9a-záéíóúñ\s\–\-]+(?:de\s+)?202[0-9])",
                        txt,
                        re.IGNORECASE,
                    )
                    if m:
                        item["periodo_evaluacion"] = m.group(0).strip().capitalize()

                if item["informe_detallado"] == "-":
                    for p in doc:
                        for l in p.get_links():
                            uri = l.get("uri", "")
                            if "informe" in uri.lower() and uri.lower().endswith(".pdf"):
                                if sol_slug.lower() in unquote(uri).lower():
                                    item["informe_detallado"] = clean_resource_url(uri)
                                    break
        except Exception as e:
            log(f"Aviso al analizar texto PDF: {e}")


def extract_solution_details(session: requests.Session, sol_info: dict) -> dict:
    url = sol_info["url"]
    name = sol_info["name"]
    log(f"Extrayendo información detallada para nueva solución: {name} ({url})")

    resp = session.get(url, timeout=25)
    parsed = parse_solution_page_html(resp.text, url, name)

    item = {
        "categoria": format_category(sol_info["raw_cat"]),
        "subcategoria": format_subcategory(sol_info["raw_subcat"]),
        "solucion": parsed["display_name"],
        "fecha_publicacion": "-",
        "periodo_evaluacion": "-",
        "url_inia": url,
        "reporte_verificacion": parsed["reporte_verificacion"],
        "informe_detallado": parsed["informe_detallado"],
        "testimonio_validacion": parsed["testimonio_validacion"],
        "tipo_testimonio": parsed["tipo_testimonio"],
        "ficha_grafica": parsed["ficha_grafica"],
        "pagina_web": parsed["pagina_web"],
        "fecha_publicacion_web": "-",
        "evidencia_correo": "-",
        "fecha_testimonio": "-",
        "convocatoria_postulacion": "-",
    }

    enrich_report_metadata(session, item, name, refresh_report=True, refresh_testimonio=True)
    return item


def _fetch_existing_page(item: dict) -> tuple[int, str, dict | None]:
    url = item.get("url_inia", "").strip()
    if not url or url == "-":
        return 0, "", None
    sol_slug = unquote(urlparse(url).path.strip("/").split("/")[-1])
    try:
        resp = requests.get(url, headers=HEADERS, timeout=25)
        if resp.status_code != 200:
            return resp.status_code, sol_slug, None
        parsed = parse_solution_page_html(resp.text, url, sol_slug)
        return 200, sol_slug, parsed
    except Exception as exc:
        log(f"  [Aviso Sync] Error consultando ficha {url}: {exc}")
        return 0, sol_slug, None


def sync_existing_solutions(session: requests.Session, known_data: list) -> bool:
    """Sincroniza diariamente todos los enlaces y recursos de las fichas existentes con INIA Converge."""
    log("Sincronizando contenido de fichas existentes con el portal INIA Converge...")
    changed = False
    results = {}

    with ThreadPoolExecutor(max_workers=8) as executor:
        future_map = {executor.submit(_fetch_existing_page, item): idx for idx, item in enumerate(known_data)}
        for future in as_completed(future_map):
            idx = future_map[future]
            results[idx] = future.result()

    direct_fields = [
        "pagina_web",
        "reporte_verificacion",
        "testimonio_validacion",
        "tipo_testimonio",
        "ficha_grafica",
    ]

    for idx, item in enumerate(known_data):
        status_code, sol_slug, parsed = results.get(idx, (0, "", None))
        if status_code != 200 or not parsed:
            continue

        # Guarda de integridad: una ficha válida de Converge tiene al menos imagen de ficha o un documento
        if (
            parsed["reporte_verificacion"] == "-"
            and parsed["testimonio_validacion"] == "-"
            and parsed["ficha_grafica"] == "-"
        ):
            log(f"  [Aviso Sync] Ficha {item['solucion']} devolvió HTML sin recursos; se omite por seguridad.")
            continue

        report_changed = False
        testimonio_changed = False

        for field in direct_fields:
            old_val = clean_resource_url(item.get(field, "-")) if field != "tipo_testimonio" else (item.get(field) or "-")
            new_val = parsed[field]
            if old_val != new_val:
                log(f"  [SYNC FICHA] {item['solucion']} -> {field}: '{item.get(field, '-')}' => '{new_val}'")
                item[field] = new_val
                changed = True
                if field == "reporte_verificacion":
                    report_changed = True
                elif field == "testimonio_validacion":
                    testimonio_changed = True

        # Si el HTML incluye explícitamente un nuevo informe detallado, actualizarlo
        if parsed["informe_detallado"] != "-":
            old_inf = clean_resource_url(item.get("informe_detallado", "-"))
            if old_inf != parsed["informe_detallado"]:
                log(f"  [SYNC FICHA] {item['solucion']} -> informe_detallado: '{item.get('informe_detallado', '-')}' => '{parsed['informe_detallado']}'")
                item["informe_detallado"] = parsed["informe_detallado"]
                changed = True

        # Si cambió el PDF de reporte o testimonio, re-extraer metadatos asociados
        if report_changed or testimonio_changed:
            if report_changed and parsed["informe_detallado"] == "-":
                item["informe_detallado"] = "-"
            enrich_report_metadata(
                session,
                item,
                sol_slug,
                refresh_report=report_changed,
                refresh_testimonio=testimonio_changed,
            )

    return changed


def check_single_website(item: dict) -> dict:
    """Verifica si el sitio web de una solución responde correctamente."""
    solucion = item.get("solucion", "Desconocida")
    url = (item.get("pagina_web") or "").strip()
    if not url or url == "-":
        return {"solucion": solucion, "url": "-", "estado": "Sin web", "detalle": "No registrada"}

    def _classify_status(code: int) -> tuple[str, str]:
        if 200 <= code < 400:
            return "Activa", f"HTTP {code}"
        if code in (403, 429):
            return "Bloqueo WAF", f"HTTP {code} (protección anti-bot)"
        return "Inactiva", f"HTTP {code}"

    try:
        resp = None
        try:
            resp = requests.head(url, headers=HEADERS, timeout=15, allow_redirects=True)
        except requests.exceptions.RequestException:
            resp = None

        if resp is None or resp.status_code in (403, 405, 406, 501) or resp.status_code >= 400:
            try:
                resp = requests.get(url, headers=HEADERS, timeout=15, allow_redirects=True, stream=True)
            except (requests.exceptions.ConnectionError, requests.exceptions.Timeout):
                resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15, allow_redirects=True, stream=True)
            resp.close()
        estado, detalle = _classify_status(resp.status_code)
    except requests.exceptions.SSLError:
        estado, detalle = "Inactiva", "Error SSL / certificado"
    except requests.exceptions.Timeout:
        estado, detalle = "Inactiva", "Timeout (>15s)"
    except requests.exceptions.ConnectionError:
        estado, detalle = "Inactiva", "Error de conexión / DNS"
    except Exception as exc:
        estado, detalle = "Inactiva", str(exc)[:120]

    # Respaldo ante bloqueos de IP a datacenters (GitHub Actions / Azure) o WAF
    if estado in ("Inactiva", "Bloqueo WAF") and (
        "Timeout" in detalle or "conexión" in detalle or estado == "Bloqueo WAF"
    ):
        try:
            probe = requests.get("https://api.microlink.io", params={"url": url}, timeout=20)
            if probe.status_code == 200:
                pdata = probe.json()
                pcode = pdata.get("statusCode")
                if pdata.get("status") == "success" and isinstance(pcode, int) and 200 <= pcode < 400:
                    estado, detalle = "Activa", f"HTTP {pcode}"
        except Exception:
            pass

    return {"solucion": solucion, "url": url, "estado": estado, "detalle": detalle}


GLOBALPING_API = "https://api.globalping.io/v1/measurements"


def _short_isp_name(network: str) -> str:
    low = (network or "").lower()
    if "administracion nacional de telecomunicaciones" in low or "antel" in low:
        return "Antel"
    if "telefonica" in low or "movistar" in low:
        return "Telefonica"
    if "telecom" in low:
        return "Telecom"
    if "telecentro" in low:
        return "Telecentro"
    return (network or "ISP")[:22].strip()


def _run_globalping_http(url: str, locations: list[dict]) -> list[dict] | None:
    """Ejecuta una medición HTTP en Globalping desde las ubicaciones solicitadas."""
    p = urlparse(url)
    if not p.hostname:
        return None

    scheme = (p.scheme or "https").lower()
    req_obj = {
        "method": "GET",
        "path": p.path if p.path else "/",
        "headers": {"User-Agent": "Mozilla/5.0"},
    }
    if p.query:
        req_obj["query"] = p.query

    payload = {
        "type": "http",
        "target": p.hostname,
        "locations": locations,
        "measurementOptions": {
            "protocol": "HTTPS" if scheme == "https" else "HTTP",
            "port": p.port or (443 if scheme == "https" else 80),
            "request": req_obj,
        },
    }

    try:
        resp = requests.post(GLOBALPING_API, json=payload, timeout=15)
        if resp.status_code == 422 and len(locations) > 1:
            fallback_locs = [
                {"country": "UY", "limit": 1},
                {"country": "AR", "tags": ["eyeball-network"], "limit": 2},
            ]
            resp = requests.post(
                GLOBALPING_API,
                json={**payload, "locations": fallback_locs},
                timeout=15,
            )
        if resp.status_code != 202:
            return None

        mid = resp.json().get("id")
        if not mid:
            return None

        for _ in range(14):
            time.sleep(1.2)
            poll = requests.get(f"{GLOBALPING_API}/{mid}", timeout=15)
            if poll.status_code != 200:
                continue
            data = poll.json()
            if data.get("status") != "in-progress":
                return data.get("results", [])
    except Exception as exc:
        log(f"  [Aviso Globalping] Error consultando {url}: {exc}")
    return None


def _is_probe_failure(res_entry: dict) -> tuple[bool, str]:
    rr = res_entry.get("result", {})
    status = rr.get("status")
    code = rr.get("statusCode")
    if status == "finished" and isinstance(code, int):
        if 200 <= code < 400 or code in (403, 429):
            return False, ""
        return True, f"HTTP {code}"

    if status == "failed":
        raw = (rr.get("rawOutput") or "").lower()
        if "timed out" in raw:
            return True, "Timeout"
        if "dns" in raw:
            return True, "Error DNS"
        if "tls" in raw or "ssl" in raw or "cert" in raw:
            return True, "Error SSL"
        return True, "Error de conexión"

    return False, ""


def _check_url_regional_uy_ar(url: str) -> tuple[bool, str]:
    """Verifica que una URL sea accesible desde ISPs residenciales de Uruguay y Argentina."""
    primary_locations = [
        {"country": "UY", "tags": ["eyeball-network"], "limit": 1},
        {"country": "AR", "network": "Telecom", "limit": 1},
        {"country": "AR", "network": "Telefonica", "limit": 1},
    ]
    results = _run_globalping_http(url, primary_locations)
    if not results:
        return True, ""

    confirmed_failures = []
    for entry in results:
        failed, reason = _is_probe_failure(entry)
        if not failed:
            continue

        probe = entry.get("probe", {})
        country = probe.get("country", "SA")
        asn = probe.get("asn")
        isp_label = _short_isp_name(probe.get("network", ""))

        # Reintento puntual en el mismo ASN/país para descartar hipos aislados del nodo
        confirm_loc = [{"country": country, "asn": asn, "limit": 1}] if asn else [{"country": country, "limit": 1}]
        time.sleep(1.0)
        confirm_res = _run_globalping_http(url, confirm_loc)
        if confirm_res:
            c_failed, c_reason = _is_probe_failure(confirm_res[0])
            if c_failed:
                confirmed_failures.append(f"{c_reason or reason} en {country} ({isp_label})")

    if confirmed_failures:
        # Deduplicar manteniendo orden
        uniq = list(dict.fromkeys(confirmed_failures))
        return False, "; ".join(uniq)
    return True, ""


def verify_regional_access_uy_ar(urls: list[str]) -> dict[str, tuple[bool, str]]:
    """Valida en paralelo controlado la accesibilidad desde UY y AR para un conjunto de URLs únicas."""
    if not urls:
        return {}
    log(f"Verificando accesibilidad regional desde Uruguay y Argentina ({len(urls)} URL(s) únicas)...")
    outcomes = {}
    with ThreadPoolExecutor(max_workers=4) as executor:
        future_map = {executor.submit(_check_url_regional_uy_ar, u): u for u in urls}
        for future in as_completed(future_map):
            u = future_map[future]
            try:
                outcomes[u] = future.result()
            except Exception as exc:
                log(f"  [Aviso Regional] Excepción evaluando {u}: {exc}")
                outcomes[u] = (True, "")
    return outcomes


def check_company_websites(known_data: list) -> tuple[list[dict], bool]:
    """Comprueba en paralelo el estado de los sitios web registrados en el catálogo (directo + UY/AR)."""
    log("Verificando estado de los sitios web de las empresas...")
    results_by_idx = {}
    with ThreadPoolExecutor(max_workers=8) as executor:
        future_map = {executor.submit(check_single_website, item): idx for idx, item in enumerate(known_data)}
        for future in as_completed(future_map):
            idx = future_map[future]
            try:
                results_by_idx[idx] = future.result()
            except Exception as exc:
                item = known_data[idx]
                results_by_idx[idx] = {
                    "solucion": item.get("solucion", "Desconocida"),
                    "url": item.get("pagina_web", "-"),
                    "estado": "Inactiva",
                    "detalle": str(exc)[:120],
                }

    # Segunda fase: validar desde Uruguay (Antel) y Argentina (Telecom / Telefonica) las webs activas
    active_unique_urls = sorted(
        {
            res["url"]
            for res in results_by_idx.values()
            if res["estado"] == "Activa" and res["url"] and res["url"] != "-"
        }
    )
    regional_map = verify_regional_access_uy_ar(active_unique_urls)
    for res in results_by_idx.values():
        if res["estado"] == "Activa" and res["url"] in regional_map:
            ok_reg, reg_detail = regional_map[res["url"]]
            if not ok_reg:
                res["estado"] = "Inactiva"
                res["detalle"] = reg_detail

    today_str = datetime.now().strftime("%Y-%m-%d")
    inactive_items = []
    state_changed = False

    for idx, item in enumerate(known_data):
        res = results_by_idx[idx]
        prev_estado = item.get("web_estado")
        new_estado = res["estado"]
        new_detalle = res["detalle"]

        detail_changed = (new_estado != "Activa" and item.get("web_detalle") != new_detalle)
        if prev_estado != new_estado or detail_changed or not item.get("web_ultimo_chequeo"):
            item["web_estado"] = new_estado
            item["web_detalle"] = new_detalle
            item["web_ultimo_chequeo"] = today_str
            state_changed = True

        if new_estado == "Inactiva":
            inactive_items.append({
                "solucion": item.get("solucion", "Desconocida"),
                "url": res["url"],
                "detalle": new_detalle,
                "url_inia": item.get("url_inia", "-"),
            })
            log(f"  [WEB INACTIVA] {item.get('solucion')}: {res['url']} ({new_detalle})")
        elif new_estado == "Bloqueo WAF":
            log(f"  [AVISO WAF] {item.get('solucion')}: {res['url']} ({new_detalle})")

    log(f"Chequeo de sitios finalizado: {len(inactive_items)} web(s) inactiva(s) detectada(s).")
    return inactive_items, state_changed


def send_dead_links_alert(inactive_items: list):
    """Envía un correo HTML con el listado de webs inactivas vía SMTP de Gmail."""
    if not inactive_items:
        return

    smtp_user = os.environ.get("SMTP_USER", "").strip()
    smtp_pass = os.environ.get("SMTP_APP_PASSWORD", "").strip()
    if not smtp_user or not smtp_pass:
        log("[Alerta Email] SMTP_USER o SMTP_APP_PASSWORD no configurados; se omite envío de correo.")
        return

    fecha_hoy = datetime.now().strftime("%d/%m/%Y")
    subject = f"[INIA Converge] Alerta: {len(inactive_items)} web(s) de empresas no activas ({fecha_hoy})"

    rows_html = ""
    plain_lines = [f"Se detectaron {len(inactive_items)} sitio(s) web no activos en INIA Converge ({fecha_hoy}):\n"]
    for it in inactive_items:
        sol_esc = html.escape(it["solucion"])
        url_esc = html.escape(it["url"])
        det_esc = html.escape(it["detalle"])
        inia_esc = html.escape(it["url_inia"])
        rows_html += (
            f"<tr>"
            f"<td style='padding:8px;border:1px solid #cbd5e1;'><strong>{sol_esc}</strong></td>"
            f"<td style='padding:8px;border:1px solid #cbd5e1;'><a href='{url_esc}'>{url_esc}</a></td>"
            f"<td style='padding:8px;border:1px solid #cbd5e1;color:#b91c1c;'>{det_esc}</td>"
            f"<td style='padding:8px;border:1px solid #cbd5e1;'><a href='{inia_esc}'>Ficha INIA</a></td>"
            f"</tr>"
        )
        plain_lines.append(f"- {it['solucion']}: {it['url']} ({it['detalle']}) | Ficha INIA: {it['url_inia']}")

    html_body = f"""
    <html>
      <body style="font-family: Arial, sans-serif; color: #1e293b;">
        <h3 style="color: #134e2c;">INIA Converge — Alerta de Sitios Web No Activos</h3>
        <p>El monitor automático detectó <strong>{len(inactive_items)}</strong> sitio(s) web que no respondieron correctamente al {fecha_hoy}:</p>
        <table style="border-collapse: collapse; width: 100%; max-width: 820px; font-size: 14px;">
          <thead>
            <tr style="background-color: #1a472a; color: #ffffff;">
              <th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Solución / Empresa</th>
              <th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">URL Registrada</th>
              <th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Motivo</th>
              <th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Ficha INIA</th>
            </tr>
          </thead>
          <tbody>
            {rows_html}
          </tbody>
        </table>
        <p style="font-size: 12px; color: #64748b; margin-top: 16px;">
          Enviado automáticamente por el workflow de actualización de INIA Converge en GitHub Actions.
        </p>
      </body>
    </html>
    """

    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = smtp_user
    msg["To"] = ", ".join(ALERT_RECIPIENTS)
    msg.attach(MIMEText("\n".join(plain_lines), "plain", "utf-8"))
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    try:
        context = ssl.create_default_context()
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=20) as server:
            server.starttls(context=context)
            server.login(smtp_user, smtp_pass)
            server.sendmail(smtp_user, ALERT_RECIPIENTS, msg.as_string())
        log(f"[Alerta Email] Correo enviado exitosamente a {', '.join(ALERT_RECIPIENTS)}.")
    except Exception as exc:
        log(f"[Alerta Email] Error al enviar correo SMTP: {exc}")

def check_new_solutions():
    log("=== Iniciando Verificación Automática de INIA Converge ===")
    known_data = get_known_data()
    known_by_url = {d["url_inia"].lower().rstrip("/"): d for d in known_data if d.get("url_inia")}
    log(f"Soluciones registradas localmente en la base: {len(known_data)}")

    session = requests.Session()
    session.headers.update(HEADERS)

    try:
        online_solutions = crawl_portal(session)
    except Exception as e:
        log(f"ERROR: Fallo al rastrear portal INIA Converge: {e}")
        return

    log(f"Soluciones detectadas online en portal INIA: {len(online_solutions)}")

    # Emparejar primero por URL exacta y usar nombre normalizado solo para sellos cuya URL cambió
    unmatched_known_by_name = {
        normalize_name(d["solucion"]): d
        for d in known_data
        if d.get("url_inia", "").lower().rstrip("/") not in online_solutions
    }

    nuevas = []
    cambios_detectados = False
    matched_known_ids = set()

    for url_key, info in online_solutions.items():
        new_cat = format_category(info["raw_cat"])
        new_subcat = format_subcategory(info["raw_subcat"])

        if url_key in known_by_url:
            item = known_by_url[url_key]
            matched_known_ids.add(id(item))
            if item.get("subcategoria") != new_subcat or item.get("categoria") != new_cat:
                log(f"  [ACTUALIZACIÓN DE CATEGORÍA] {item['solucion']}: {item.get('categoria')}/{item.get('subcategoria')} -> {new_cat}/{new_subcat}")
                item["categoria"] = new_cat
                item["subcategoria"] = new_subcat
                cambios_detectados = True
        else:
            norm_name = normalize_name(info["name"])
            if norm_name in unmatched_known_by_name:
                item = unmatched_known_by_name.pop(norm_name)
                matched_known_ids.add(id(item))
                log(f"  [ACTUALIZACIÓN DE SELLO REUBICADO] {item['solucion']}:")
                log(f"    URL INIA: {item.get('url_inia')} -> {info['url']}")
                item["url_inia"] = info["url"]
                item["categoria"] = new_cat
                item["subcategoria"] = new_subcat
                cambios_detectados = True
            else:
                nuevas.append(info)

    # Verificar si alguna solución local ya no existe en el portal (confirmando HTTP 404 directo)
    if online_solutions:
        bajas = []
        for d in known_data:
            if id(d) not in matched_known_ids and d.get("url_inia"):
                try:
                    r_chk = session.get(d["url_inia"], timeout=15)
                    if r_chk.status_code == 404:
                        log(f"  [BAJA EN PORTAL INIA] {d['solucion']} ({d['url_inia']}) devolvió HTTP 404 y fue retirada.")
                        bajas.append(id(d))
                except Exception:
                    pass
        if bajas:
            known_data[:] = [d for d in known_data if id(d) not in bajas]
            cambios_detectados = True

    # Sincronizar enlaces y recursos de todas las soluciones existentes contra las fichas actuales de INIA
    ficha_changes = sync_existing_solutions(session, known_data)
    if ficha_changes:
        cambios_detectados = True

    if nuevas:
        log(f"¡ALERTA! Se detectaron {len(nuevas)} solución(es) NUEVA(S) en el portal:")
        for n in nuevas:
            log(f"  -> {n['name']} en {n['url']}")
        for n in nuevas:
            new_sol = extract_solution_details(session, n)
            known_data.append(new_sol)

    if cambios_detectados:
        log("Se aplicaron actualizaciones desde el portal INIA Converge en la base local.")

    inactive_items, web_state_changed = check_company_websites(known_data)
    if inactive_items:
        send_dead_links_alert(inactive_items)

    if not nuevas and not cambios_detectados and not web_state_changed:
        log(f"Verificación finalizada: no hay novedades ni cambios en la web (Total: {len(known_data)}).")
        subprocess.run([sys.executable, os.path.join(BASE_DIR, "generar_catalogo_completo_con_pdf.py")], cwd=BASE_DIR)
        return

    # Guardar en BASE_JSON_FILE y JSON_FILE
    with open(BASE_JSON_FILE, "w", encoding="utf-8") as f:
        json.dump(known_data, f, ensure_ascii=False, indent=2)

    with open(JSON_FILE, "w", encoding="utf-8") as f:
        json.dump(known_data, f, ensure_ascii=False, indent=2)

    log(f"Base de datos actualizada con éxito ({len(known_data)} soluciones totales).")

    # Ejecutar regeneración de Excel, PDF, CSV, JSON e index.html
    log("Regenerando todos los artefactos de catálogo (Excel, PDF, CSV, JSON, index.html)...")
    res = subprocess.run([sys.executable, os.path.join(BASE_DIR, "generar_catalogo_completo_con_pdf.py")], cwd=BASE_DIR, capture_output=True, text=True, encoding="utf-8")
    if res.returncode == 0:
        log("¡Todos los artefactos del catálogo se regeneraron exitosamente!")
    else:
        log(f"Aviso durante la generación del catálogo: {res.stderr[:300]}")

if __name__ == "__main__":
    check_new_solutions()
