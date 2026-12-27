"""
ALERTA-SPN - Robô automático de monitoramento bibliográfico.
Lê inscrições ativas no Supabase, consulta a OpenAlex (janela de 90 dias),
gera PDF (formato Vancouver) + XLSX (padrão bibliográfico/CTFB) e envia por Gmail SMTP.
"""

import io
import os
import re
import smtplib
import ssl
import sys
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from urllib.parse import quote

import requests
from openpyxl import Workbook
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

# ================= CONFIGURAÇÕES (vindas dos Secrets do GitHub) =================
SUPABASE_URL = os.environ.get("SUPABASE_URL", "").rstrip("/")
SUPABASE_SECRET_KEY = os.environ.get("SUPABASE_SECRET_KEY", "")
GMAIL_USER = os.environ.get("GMAIL_USER", "")
GMAIL_APP_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD", "").replace(" ", "")
OPENALEX_MAILTO = os.environ.get("OPENALEX_MAILTO", GMAIL_USER or "alerta-spn@example.com")

OVERLAP_DAYS = 90  # Janela de sobreposição para atrasos de indexação na OpenAlex
MAX_RESULTS_PER_TAXON = 100

XLSX_COLUMNS = [
    "id",
    "taxon_name",
    "record_type",
    "title",
    "authors",
    "publication_year",
    "publication_date",
    "journal",
    "volume",
    "issue",
    "pages",
    "doi",
    "doi_url",
    "openalex_id",
    "openalex_url",
    "zoobank_lsid",
    "country_filter",
    "abstract",
    "reference_vancouver",
    "retrieved_at",
]


def sb_headers(extra=None):
    headers = {
        "apikey": SUPABASE_SECRET_KEY,
        "Authorization": f"Bearer {SUPABASE_SECRET_KEY}",
        "Content-Type": "application/json",
    }
    if extra:
        headers.update(extra)
    return headers


def get_due_subscriptions():
    now_iso = datetime.now(timezone.utc).isoformat()
    url = (
        f"{SUPABASE_URL}/rest/v1/alert_subscriptions"
        f"?status=eq.active&next_run_at=lte.{quote(now_iso)}&order=created_at.asc"
    )
    resp = requests.get(url, headers=sb_headers(), timeout=30)
    resp.raise_for_status()
    return resp.json()


def get_sent_article_ids(subscription_id):
    try:
        url = (
            f"{SUPABASE_URL}/rest/v1/alert_sent_articles"
            f"?subscription_id=eq.{subscription_id}&select=openalex_id"
        )
        resp = requests.get(url, headers=sb_headers(), timeout=20)
        if resp.ok:
            return {row["openalex_id"] for row in resp.json() if row.get("openalex_id")}
    except Exception as exc:
        print(f"Aviso ao consultar alert_sent_articles: {exc}")
    return set()


def reconstruct_abstract(inv_index):
    if not inv_index or not isinstance(inv_index, dict):
        return ""
    pos_map = {}
    for word, positions in inv_index.items():
        for pos in positions:
            pos_map[pos] = word
    return " ".join(pos_map[i] for i in sorted(pos_map))


def format_vancouver(item):
    authors = item.get("authors_list") or []
    if len(authors) > 6:
        auth_str = ", ".join(authors[:6]) + ", et al."
    elif authors:
        auth_str = ", ".join(authors)
    else:
        auth_str = "Autor não informado"

    title = (item.get("title") or "Sem título").rstrip(".")
    journal = item.get("journal") or "Periódico não informado"
    year = item.get("publication_year") or "s.d."
    vol = item.get("volume") or ""
    issue = item.get("issue") or ""
    pages = item.get("pages") or ""

    loc = f"{year}"
    if vol:
        loc += f";{vol}"
        if issue:
            loc += f"({issue})"
    if pages:
        loc += f":{pages}"

    doi = item.get("doi") or ""
    link_part = f" doi:{doi}." if doi else (f" Disponível em: {item['openalex_url']}" if item.get("openalex_url") else "")
    return f"{auth_str}. {title}. {journal}. {loc}.{link_part}"


def search_openalex(taxon_name, days=OVERLAP_DAYS):
    from_date = (datetime.now(timezone.utc) - timedelta(days=days)).strftime("%Y-%m-%d")
    # Busca pelo táxon + filtro de texto para Brasil / Brazilian
    query = f'"{taxon_name}" (Brazil OR Brasil OR Brazilian)'
    params = {
        "search": query,
        "filter": f"from_publication_date:{from_date}",
        "sort": "publication_date:desc",
        "per-page": min(MAX_RESULTS_PER_TAXON, 100),
        "mailto": OPENALEX_MAILTO,
    }
    resp = requests.get("https://api.openalex.org/works", params=params, timeout=45)
    resp.raise_for_status()
    data = resp.json()

    results = []
    retrieved_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    for work in data.get("results", []):
        oa_url = work.get("id") or ""
        oa_id = oa_url.rsplit("/", 1)[-1] if oa_url else ""
        doi_raw = work.get("doi") or ""
        doi = re.sub(r"^https?://(dx\.)?doi\.org/", "", doi_raw, flags=re.I).strip()
        doi_url = f"https://doi.org/{doi}" if doi else ""

        authorships = work.get("authorships") or []
        authors_list = [
            a.get("author", {}).get("display_name", "").strip()
            for a in authorships
            if a.get("author", {}).get("display_name")
        ]

        primary_loc = work.get("primary_location") or {}
        source = primary_loc.get("source") or {}
        biblio = work.get("biblio") or {}
        first_p = biblio.get("first_page") or ""
        last_p = biblio.get("last_page") or ""
        pages = f"{first_p}-{last_p}" if first_p and last_p else (first_p or last_p)

        item = {
            "id": oa_id,
            "taxon_name": taxon_name,
            "record_type": work.get("type") or "",
            "title": work.get("title") or "",
            "authors": "; ".join(authors_list),
            "authors_list": authors_list,
            "publication_year": work.get("publication_year") or "",
            "publication_date": work.get("publication_date") or "",
            "journal": source.get("display_name") or "",
            "volume": biblio.get("volume") or "",
            "issue": biblio.get("issue") or "",
            "pages": pages,
            "doi": doi,
            "doi_url": doi_url,
            "openalex_id": oa_id,
            "openalex_url": oa_url,
            "zoobank_lsid": "",
            "country_filter": "Brazil",
            "abstract": reconstruct_abstract(work.get("abstract_inverted_index")),
            "retrieved_at": retrieved_at,
        }
        item["reference_vancouver"] = format_vancouver(item)
        results.append(item)

    return results


def build_xlsx_bytes(items):
    wb = Workbook()
    ws = wb.active
    ws.title = "ALERTA-SPN"
    ws.append(XLSX_COLUMNS)
    for item in items:
        ws.append([item.get(col, "") for col in XLSX_COLUMNS])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_pdf_bytes(taxon_name, items):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=2 * cm,
        rightMargin=2 * cm,
        topMargin=2 * cm,
        bottomMargin=2 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "AlertaTitle",
        parent=styles["Heading1"],
        fontSize=15,
        spaceAfter=6,
    )
    meta_style = ParagraphStyle(
        "AlertaMeta",
        parent=styles["Normal"],
        fontSize=9,
        textColor="#555555",
        spaceAfter=14,
    )
    ref_style = ParagraphStyle(
        "AlertaRef",
        parent=styles["Normal"],
        fontSize=10,
        leading=14,
        spaceAfter=10,
    )

    now_str = datetime.now(timezone.utc).strftime("%d/%m/%Y %H:%M UTC")
    story = [
        Paragraph(f"ALERTA-SPN — {taxon_name}", title_style),
        Paragraph(
            f"Relatório automático (formato Vancouver) · Gerado em {now_str} · {len(items)} publicação(ões)",
            meta_style,
        ),
    ]

    if not items:
        story.append(Paragraph("Nenhuma nova publicação encontrada para este táxon na janela consultada.", ref_style))
    else:
        for idx, item in enumerate(items, 1):
            text = item["reference_vancouver"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            link = item["doi_url"] or item["openalex_url"]
            if link:
                text += f' <a href="{link}" color="#244f3f">[Abrir artigo]</a>'
            story.append(Paragraph(f"<b>{idx}.</b> {text}", ref_style))
            story.append(Spacer(1, 2))

    doc.build(story)
    return buf.getvalue()


def send_email(to_email, taxon_name, frequency, items, pdf_bytes, xlsx_bytes):
    freq_labels = {
        "immediate": "Imediato",
        "weekly": "Semanal",
        "monthly": "Mensal",
        "yearly": "Anual",
    }
    freq_pt = freq_labels.get(frequency, frequency)
    safe_taxon = re.sub(r"[^A-Za-z0-9_-]+", "_", taxon_name).strip("_") or "taxon"
    date_tag = datetime.now(timezone.utc).strftime("%Y%m%d")

    msg = EmailMessage()
    msg["Subject"] = f"[ALERTA-SPN] {taxon_name} ({freq_pt}) — {len(items)} publicação(ões)"
    msg["From"] = GMAIL_USER
    msg["To"] = to_email

    lines = [
        f"Olá!",
        "",
        f"Segue o relatório {freq_pt.lower()} do ALERTA-SPN para o táxon: {taxon_name}",
        f"Total de publicações encontradas (janela de {OVERLAP_DAYS} dias): {len(items)}",
        "",
    ]
    if items:
        lines.append("Principais referências (Vancouver):")
        for idx, item in enumerate(items[:10], 1):
            lines.append(f"{idx}. {item['reference_vancouver']}")
        if len(items) > 10:
            lines.append(f"... e mais {len(items) - 10} publicação(ões) nos anexos PDF e XLSX.")
    else:
        lines.append("Nenhuma nova publicação foi encontrada nesta verificação.")

    lines.extend([
        "",
        "Em anexo você encontra:",
        f"- PDF com as referências em formato Vancouver e links diretos",
        f"- XLSX com os metadados estruturados",
        "",
        "ALERTA-SPN — Monitoramento científico da fauna brasileira",
    ])
    msg.set_content("\n".join(lines))

    msg.add_attachment(
        pdf_bytes,
        maintype="application",
        subtype="pdf",
        filename=f"ALERTA_SPN_{safe_taxon}_{date_tag}.pdf",
    )
    msg.add_attachment(
        xlsx_bytes,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=f"ALERTA_SPN_{safe_taxon}_{date_tag}.xlsx",
    )

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as server:
        server.login(GMAIL_USER, GMAIL_APP_PASSWORD)
        server.send_message(msg)


def record_sent_articles(subscription_id, items):
    if not items:
        return
    rows = [{"subscription_id": subscription_id, "openalex_id": it["openalex_id"]} for it in items if it.get("openalex_id")]
    if not rows:
        return
    try:
        resp = requests.post(
            f"{SUPABASE_URL}/rest/v1/alert_sent_articles",
            headers=sb_headers({"Prefer": "resolution=ignore-duplicates,return=minimal"}),
            json=rows,
            timeout=30,
        )
        if not resp.ok:
            print(f"Aviso ao gravar alert_sent_articles ({resp.status_code}): {resp.text}")
    except Exception as exc:
        print(f"Aviso ao gravar alert_sent_articles: {exc}")


def compute_next_run(frequency):
    now = datetime.now(timezone.utc)
    if frequency == "weekly":
        return (now + timedelta(days=7)).isoformat()
    if frequency == "monthly":
        return (now + timedelta(days=30)).isoformat()
    if frequency == "yearly":
        return (now + timedelta(days=365)).isoformat()
    return None


def update_subscription_after_run(sub):
    sub_id = sub["id"]
    freq = sub.get("frequency", "monthly")
    now_iso = datetime.now(timezone.utc).isoformat()

    payload = {"last_run_at": now_iso}
    if freq == "immediate":
        payload["status"] = "completed"
    else:
        payload["next_run_at"] = compute_next_run(freq)

    resp = requests.patch(
        f"{SUPABASE_URL}/rest/v1/alert_subscriptions?id=eq.{sub_id}",
        headers=sb_headers({"Prefer": "return=minimal"}),
        json=payload,
        timeout=20,
    )
    if not resp.ok and freq == "immediate":
        # Fallback caso a tabela tenha constraint de status que não aceite 'completed'
        fallback = {"next_run_at": (datetime.now(timezone.utc) + timedelta(days=3650)).isoformat()}
        requests.patch(
            f"{SUPABASE_URL}/rest/v1/alert_subscriptions?id=eq.{sub_id}",
            headers=sb_headers({"Prefer": "return=minimal"}),
            json=fallback,
            timeout=20,
        )


def main():
    missing = [
        name
        for name, val in [
            ("SUPABASE_URL", SUPABASE_URL),
            ("SUPABASE_SECRET_KEY", SUPABASE_SECRET_KEY),
            ("GMAIL_USER", GMAIL_USER),
            ("GMAIL_APP_PASSWORD", GMAIL_APP_PASSWORD),
        ]
        if not val
    ]
    if missing:
        print("ERRO: Variáveis de ambiente faltando:", ", ".join(missing))
        sys.exit(1)

    subs = get_due_subscriptions()
    print(f"Inscrições pendentes encontradas: {len(subs)}")

    for sub in subs:
        taxon = (sub.get("taxon_name") or "").strip()
        email = (sub.get("email") or "").strip()
        freq = (sub.get("frequency") or "monthly").strip()
        if not taxon or not email:
            continue

        print(f"-> Processando {taxon} para {email} ({freq})...")
        sent_ids = get_sent_article_ids(sub["id"])
        all_items = search_openalex(taxon, days=OVERLAP_DAYS)
        new_items = [it for it in all_items if it["openalex_id"] not in sent_ids]

        pdf_bytes = build_pdf_bytes(taxon, new_items)
        xlsx_bytes = build_xlsx_bytes(new_items)

        send_email(email, taxon, freq, new_items, pdf_bytes, xlsx_bytes)
        record_sent_articles(sub["id"], new_items)
        update_subscription_after_run(sub)
        print(f"   Enviado com sucesso ({len(new_items)} artigo(s)).")


if __name__ == "__main__":
    main()
