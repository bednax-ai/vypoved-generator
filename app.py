import streamlit as st
import requests
from datetime import date
from io import BytesIO
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import json

# Hardcoded operator data (from ARES)
OPERATORS = {
    "O2": {
        "name": "O2 Czech Republic a.s.",
        "ico": "60193336",
        "dic": "CZ60193336",
        "address": "Za Brumlovkou 266/2, Michle, 140 00 Praha 4",
        "street": "Za Brumlovkou 266/2",
        "city": "140 22 Praha 4 – Michle",
        "email": "firmy@o2.cz",
        "phone": "800 111 777",
        "guide_email": "firmy@o2.cz",
        "guide_note": "Dopis můžete naskenovat a poslat na firmy@o2.cz nebo doporučeně poštou na výše uvedenou adresu."
    },
    "Vodafone": {
        "name": "Vodafone Czech Republic a.s.",
        "ico": "25788001",
        "dic": "CZ25788001",
        "address": "náměstí Junkových 2808/2, Stodůlky, 155 00 Praha 5",
        "street": "náměstí Junkových 2808/2",
        "city": "155 00 Praha 5",
        "email": "firemnipece@vodafone.cz",
        "phone": "800 77 00 77",
        "guide_email": "firemnipece@vodafone.cz",
        "guide_note": "Výpověď je třeba vytisknout, podepsat, naskenovat a odeslat na e-mail: firemnipece@vodafone.cz."
    }
}

ARES_BASE = "https://ares.gov.cz/ekonomicke-subjekty-v-be/rest"

@st.cache_data(ttl=3600)
def fetch_ares(ico: str):
    """Fetch basic company data + current statutaries from ARES."""
    ico = ico.strip().zfill(8)
    try:
        r = requests.get(f"{ARES_BASE}/ekonomicke-subjekty/{ico}", timeout=10)
        r.raise_for_status()
        data = r.json()
        name = data.get("obchodniJmeno", "")
        dic = data.get("dic", "")
        sidlo = data.get("sidlo", {})
        address = sidlo.get("textovaAdresa", "")
        if not address:
            addr = data.get("adresaDorucovaci", {})
            address = ", ".join(filter(None, [addr.get("radekAdresy1"), addr.get("radekAdresy2"), addr.get("radekAdresy3")]))

        # Statutaries from VR
        jednatel = name  # fallback for OSVČ
        funkce = ""
        try:
            rv = requests.get(f"{ARES_BASE}/ekonomicke-subjekty-vr/{ico}", timeout=10)
            if rv.status_code == 200:
                vr = rv.json()
                zaznamy = vr.get("zaznamy", [])
                if zaznamy:
                    z = zaznamy[0]
                    current = []
                    for org in z.get("statutarniOrgany", []):
                        if not org.get("datumVymazu"):
                            for clen in org.get("clenoveOrganu", []):
                                if not clen.get("datumVymazu"):
                                    fo = clen.get("fyzickaOsoba", {})
                                    full = " ".join(filter(None, [
                                        fo.get("titulPredJmenem", ""),
                                        fo.get("jmeno", ""),
                                        fo.get("prijmeni", "")
                                    ])).strip()
                                    fce = clen.get("clenstvi", {}).get("funkce", {}).get("nazev", "")
                                    current.append((full, fce))
                    if current:
                        # Prefer předseda / jednatel
                        preferred = next((c for c in current if any(k in c[1].lower() for k in ["předseda", "jednatel", "předsedkyně"])), current[0])
                        jednatel = preferred[0]
                        funkce = preferred[1]
        except Exception:
            pass

        return {
            "name": name,
            "ico": ico,
            "dic": dic,
            "address": address,
            "jednatel": jednatel,
            "funkce": funkce,
            "ok": True
        }
    except Exception as e:
        return {"ok": False, "error": str(e)}

def add_page_number(paragraph):
    """Add page number field to a paragraph (centered)."""
    run = paragraph.add_run()
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')

    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = "PAGE"

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')

    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)

    # Optional: add " / " and NUMPAGES
    run2 = paragraph.add_run(" / ")
    run2.font.size = Pt(9)
    run2.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    run3 = paragraph.add_run()
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'begin')

    instrText2 = OxmlElement('w:instrText')
    instrText2.set(qn('xml:space'), 'preserve')
    instrText2.text = "NUMPAGES"

    fldChar4 = OxmlElement('w:fldChar')
    fldChar4.set(qn('w:fldCharType'), 'end')

    run3._r.append(fldChar3)
    run3._r.append(instrText2)
    run3._r.append(fldChar4)

    for r in [run, run3]:
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

def create_document(op_key, sender, place, datum, ramcova, email_notif, services_terminate, services_port):
    op = OPERATORS[op_key]
    doc = Document()

    # Styles
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    # Add footer with page numbers to all sections
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.clear()
        add_page_number(p)

    # Sender block
    p = doc.add_paragraph()
    p.add_run(sender["name"]).bold = True
    if sender.get("ico"):
        doc.add_paragraph(f"IČO: {sender['ico']}")
    if sender.get("dic"):
        doc.add_paragraph(f"DIČ: {sender['dic']}")
    if sender.get("address"):
        doc.add_paragraph(sender["address"])
    doc.add_paragraph()

    # Date and place
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.add_run(f"V {place} dne {datum.strftime('%d.%m.%Y')}")

    doc.add_paragraph()

    # Recipient
    p = doc.add_paragraph()
    p.add_run(op["name"]).bold = True
    doc.add_paragraph(op["street"])
    doc.add_paragraph(op["city"])
    doc.add_paragraph()

    # Subject
    p = doc.add_paragraph()
    run = p.add_run("Věc: Výpověď smlouvy o poskytování služeb / žádost o ukončení služeb")
    run.bold = True
    run.underline = True
    doc.add_paragraph()

    # Body
    doc.add_paragraph("Vážení,")

    ramcova_text = f"číslo rámcové smlouvy: {ramcova}" if ramcova else "číslo rámcové smlouvy: ________________"
    doc.add_paragraph(
        f"tímto vypovídám rámcovou smlouvu o poskytování služeb uzavřenou mezi {op['name']} a {sender['name']} "
        f"({ramcova_text}) k jejímu výročí (nejbližšímu možnému datu po uplynutí výpovědní doby) "
        f"a žádám o ukončení všech s ní spojených služeb."
    )

    if services_terminate:
        doc.add_paragraph("Žádám o ukončení následujících služeb (nevyužívaných):")
        for s in services_terminate:
            doc.add_paragraph(s, style="List Bullet")

    if services_port:
        doc.add_paragraph("Současně žádám o přenos (portaci) následujících služeb k novému poskytovateli a o zaslání souhrnného ČVOP kódu (číslo výpovědi opouštěného poskytovatele) / OKU ke všem níže uvedeným službám na moji e-mailovou adresu:")
        for s in services_port:
            doc.add_paragraph(s, style="List Bullet")
        email_text = email_notif if email_notif else "________________"
        doc.add_paragraph(f"E-mail pro zaslání ČVOP / potvrzení: {email_text}")

    doc.add_paragraph(
        "Přijetí této výpovědi a potvrzení o zpracování žádosti prosím zašlete na výše uvedený e-mail."
    )

    doc.add_paragraph(
        "Pro případ, že by v souvislosti s ukončením po výročí smlouvy vznikly jakékoliv náklady, poplatky či smluvní pokuty, "
        "žádám o jejich předchozí oznámení na můj e-mail, abych měl možnost se k nim vyjádřit."
    )

    # GDPR / consents
    doc.add_paragraph(
        "Současně tímto odvolávám veškeré souhlasy, které jsem udělil, zejména souhlas se zpracováním údajů za účelem marketingu, "
        "souhlas s kontaktováním mé osoby a souhlas se zasíláním obchodních sdělení."
    )
    doc.add_paragraph(
        "Uplatňuji námitku proti zpracování mých osobních údajů za účelem marketingu (včetně přímého marketingu) dle čl. 21 GDPR "
        "a nepřeji si být nadále kontaktován v souvislosti s marketingem dle § 96 zákona č. 127/2005 Sb. ani zákona č. 480/2004 Sb."
    )

    doc.add_paragraph()
    doc.add_paragraph("S pozdravem")
    doc.add_paragraph()
    doc.add_paragraph("_______________________________")
    doc.add_paragraph(sender.get("jednatel", sender["name"]))
    if sender.get("funkce"):
        doc.add_paragraph(sender["funkce"])
    else:
        doc.add_paragraph("(podpis oprávněné osoby / jednatele)")

    # Footer note
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.add_run("Poznámka: Doplňte případně ručně číslo rámcové smlouvy, e-mail a čísla služeb, pokud nebyla vyplněna v aplikaci. Výpověď vytiskněte, podepište a odešlete.").italic = True

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generate_guide(op_key, services_terminate, services_port, ramcova, email):
    op = OPERATORS[op_key]
    guide = f"""NÁVOD PRO ODESLÁNÍ VÝPOVĚDI – {op_key}

1. Vytiskněte vygenerovaný Word dokument.
2. Doplňte ručně (pokud chybí):
   - Místo a datum podpisu
   - Číslo rámcové smlouvy: {ramcova or '_______________'}
   - E-mail pro potvrzení a ČVOP: {email or '_______________'}
   - Případně upravte seznam služeb
3. Podepište dokument (oprávněná osoba / jednatel).
4. Naskenujte podepsaný dokument do PDF.
5. Odešlete na e-mail: {op['guide_email']}
   Předmět: Výpověď smlouvy – {op_key} – IČO odesílatele

{op['guide_note']}

Služby k ukončení: {', '.join(services_terminate) if services_terminate else 'žádné'}
Služby k portaci (žádost o ČVOP): {', '.join(services_port) if services_port else 'žádné'}

Zkontrolujte, že žádost o souhrnný ČVOP / OKU je v dokumentu uvedena u služeb k portaci.
"""
    return guide

# === STREAMLIT UI ===
st.set_page_config(page_title="Generátor výpovědí O2 / Vodafone", page_icon="📄", layout="wide")
st.title("📄 Generátor výpovědí pro O2 a Vodafone")
st.caption("Vygeneruje profesionální Word dokument výpovědi včetně žádosti o ČVOP a návod k odeslání.")

col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Operátor")
    op_key = st.radio("Komu posílám výpověď?", list(OPERATORS.keys()), horizontal=True)
    op = OPERATORS[op_key]
    st.info(f"**{op['name']}**\n\nIČO: {op['ico']}\n\n{op['address']}")

with col2:
    st.subheader("2. Odesílatel (zákazník)")
    ico_input = st.text_input("IČO odesílatele", placeholder="např. 10635335", max_chars=10)
    if st.button("Načíst z ARES", type="primary") and ico_input:
        with st.spinner("Načítám z ARES..."):
            sender_data = fetch_ares(ico_input)
        if sender_data.get("ok"):
            st.session_state["sender"] = sender_data
            st.success("Údaje načteny")
        else:
            st.error(f"Chyba ARES: {sender_data.get('error')}")

    if "sender" in st.session_state:
        s = st.session_state["sender"]
        st.write(f"**{s['name']}**")
        st.write(f"IČO: {s['ico']}")
        if s.get("dic"):
            st.write(f"DIČ: {s['dic']}")
        st.write(f"Adresa: {s['address']}")
        st.write(f"Jednatel / oprávněná osoba: **{s['jednatel']}** {s.get('funkce','')}")

st.divider()

st.subheader("3. Údaje do výpovědi")
c1, c2, c3 = st.columns(3)
with c1:
    place = st.text_input("Místo podpisu", value="Ostravě")
with c2:
    datum = st.date_input("Datum", value=date.today())
with c3:
    ramcova = st.text_input("Číslo rámcové smlouvy (volitelné – jinak se nechá prázdné políčko)", placeholder="1-2823...")

email_notif = st.text_input("E-mail pro potvrzení a zaslání ČVOP (volitelné – jinak prázdné políčko)", placeholder="vas@email.cz")

st.subheader("4. Služby")
st.markdown("Zadejte čísla služeb (telefonní čísla, ID služeb apod.), každé na nový řádek.")

col_t, col_p = st.columns(2)
with col_t:
    term_text = st.text_area("Služby k ukončení (nevyužívané)", height=150, placeholder="420123456789\nID-sluzby-123")
with col_p:
    port_text = st.text_area("Služby k portaci (žádost o ČVOP / OKU)", height=150, placeholder="420987654321\n...")

services_terminate = [s.strip() for s in term_text.splitlines() if s.strip()]
services_port = [s.strip() for s in port_text.splitlines() if s.strip()]

st.divider()

if st.button("🚀 Vygenerovat výpověď a návod", type="primary", use_container_width=True):
    if "sender" not in st.session_state:
        st.error("Nejprve načtěte odesílatele z ARES.")
    else:
        sender = st.session_state["sender"]
        doc_buffer = create_document(
            op_key, sender, place, datum, ramcova, email_notif,
            services_terminate, services_port
        )
        guide = generate_guide(op_key, services_terminate, services_port, ramcova, email_notif)

        st.success("Dokument připraven ke stažení")

        st.download_button(
            label="⬇️ Stáhnout výpověď (.docx)",
            data=doc_buffer.getvalue(),
            file_name=f"Vypoved_{op_key}_{sender['ico']}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

        st.subheader("📋 Návod pro zákazníka")
        st.text_area("Návod (zkopírujte a pošlete zákazníkovi)", guide, height=280)
        st.download_button(
            label="⬇️ Stáhnout návod (.txt)",
            data=guide.encode("utf-8"),
            file_name=f"Navod_vypoved_{op_key}.txt",
            mime="text/plain"
        )

st.sidebar.header("Info")
st.sidebar.markdown("""
**Jak používat:**
1. Vyberte operátora
2. Zadejte IČO zákazníka a načtěte z ARES
3. Doplňte služby a volitelné údaje
4. Vygenerujte Word + návod

Číslo rámcové smlouvy a e-mail se v dokumentu nechají jako prázdné políčko, pokud je nevyplníte – zákazník je může dopísať ručně.
""")
