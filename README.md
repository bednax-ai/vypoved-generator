# Generátor výpovědí O2 / Vodafone

Streamlit aplikace pro generování Word dokumentů výpovědí smluv pro firemní zákazníky O2 a Vodafone.

## Funkce
- Výběr operátora (O2 / Vodafone) – automaticky se propíší údaje z ARES
- Zadání IČO odesílatele → načtení názvu, IČO, adresy a jména jednatele z ARES
- Seznam služeb k ukončení a služeb k portaci (žádost o souhrnný ČVOP / OKU)
- Věta o výpovědi rámcové smlouvy k výročí (s místem pro číslo smlouvy)
- Věta o oznámení případných nákladů/pokut na e-mail
- Odvolání marketingových souhlasů a námitka GDPR
- Číslování stránek ve vygenerovaném Word dokumentu
- Generování návodu pro zákazníka, jak výpověď odeslat

## Nasazení na Streamlit Community Cloud

1. Nahrajte tento repozitář na GitHub (veřejný).
2. Jděte na [share.streamlit.io](https://share.streamlit.io) a přihlaste se GitHub účtem.
3. Klikněte **New app** → vyberte repozitář, větev `main` a soubor `app.py`.
4. Aplikace se nasadí a dostanete trvalý odkaz ve tvaru `https://vasejmeno-vypoved-generator.streamlit.app`.

## Lokální spuštění

```bash
cd vypoved_generator
pip install -r requirements.txt
streamlit run app.py
```

Aplikace poběží na http://localhost:8501

## Poznámky
- Údaje o operátorech jsou předvyplněné z ARES (O2 IČO 60193336, Vodafone IČO 25788001).
- Číslo rámcové smlouvy a e-mail se v dokumentu nechají jako prázdné políčko, pokud je v aplikaci nevyplníte – zákazník je může dopísať ručně před podpisem.
- Návod je přizpůsoben operátorovi (e-mail pro odeslání).
