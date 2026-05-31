import streamlit as st
import pandas as pd
import requests
import time
import re
import unicodedata
import io
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from fpdf import FPDF

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 1. CONFIGURAÇÃO
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
st.set_page_config(page_title="Leads Finder Pro", page_icon="LF", layout="wide", initial_sidebar_state="collapsed")

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 2. DESIGN SYSTEM — LIGHT THEME
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap');

/* ── Base ── */
#MainMenu, footer, header { visibility: hidden; }
html, body, [class*="st-"] { font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important; }
.block-container { padding: 2rem 2.5rem 3rem; max-width: 960px; }

/* ── Hero ── */
.hero {
    background: #ffffff;
    border-radius: 20px;
    padding: 2.8rem 2rem 2.2rem;
    text-align: center;
    margin-bottom: 2rem;
    border: 1px solid #e8ecf1;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04);
}
.hero h1 {
    font-size: 1.75rem; font-weight: 800; color: #111827;
    margin: 0 0 .4rem; letter-spacing: -0.3px; line-height: 1.2;
}
.hero h1 span { color: #4f46e5; }
.hero .subtitle { font-size: .85rem; color: #6b7280; margin: 0; line-height: 1.5; max-width: 480px; margin-left: auto; margin-right: auto; }
/* ── Form labels ── */
.form-label { font-size: .82rem; font-weight: 600; color: #374151; margin-bottom: .25rem; }
.form-hint  { font-size: .72rem; color: #9ca3af; margin-bottom: .6rem; }

/* ── Inputs ── */
.stTextInput > div > div > input {
    background: #f9fafb !important;
    border: 1.5px solid #e5e7eb !important;
    border-radius: 10px !important;
    color: #111827 !important;
    font-size: .88rem !important;
    padding: .6rem .9rem !important;
    transition: border-color .15s, box-shadow .15s;
}
.stTextInput > div > div > input:focus {
    border-color: #4f46e5 !important;
    box-shadow: 0 0 0 3px rgba(79,70,229,0.08) !important;
    background: #fff !important;
}
.stTextInput > div > div > input::placeholder { color: #c0c5cc !important; }

/* ── Primary Button ── */
.stButton > button[kind="primary"] {
    background: #4f46e5 !important;
    border: none !important;
    border-radius: 10px !important;
    color: #fff !important;
    font-size: .92rem !important;
    font-weight: 700 !important;
    padding: .7rem 1.5rem !important;
    box-shadow: 0 1px 3px rgba(79,70,229,0.3) !important;
    transition: all .15s ease !important;
}
.stButton > button[kind="primary"]:hover {
    background: #4338ca !important;
    box-shadow: 0 4px 12px rgba(79,70,229,0.35) !important;
    transform: translateY(-1px) !important;
}

/* ── Metric Cards ── */
.metrics { display: flex; gap: .75rem; margin: 1.2rem 0 1.5rem; flex-wrap: wrap; }
.mc {
    flex: 1; min-width: 120px;
    background: #fff;
    border: 1px solid #e8ecf1;
    border-radius: 14px;
    padding: 1rem .8rem;
    text-align: center;
    transition: box-shadow .2s;
}
.mc:hover { box-shadow: 0 4px 12px rgba(0,0,0,0.06); }
.mc .mc-v { font-size: 1.6rem; font-weight: 900; color: #4f46e5; display: block; line-height: 1; }
.mc .mc-l { font-size: .62rem; color: #9ca3af; text-transform: uppercase; letter-spacing: .8px; margin-top: .3rem; display: block; }

/* ── Results bar ── */
.rbar {
    background: #f9fafb;
    border: 1px solid #e8ecf1;
    border-radius: 12px;
    padding: .8rem 1.2rem;
    margin-bottom: .8rem;
    display: flex; align-items: center; justify-content: space-between;
}
.rbar p { margin: 0; font-size: .85rem; color: #374151; font-weight: 600; }
.rbar span { color: #4f46e5; font-weight: 800; }
.rbar .rsub { font-size: .72rem; color: #9ca3af; }

/* ── Download buttons ── */
.stDownloadButton > button {
    background: #fff !important;
    border: 1.5px solid #e5e7eb !important;
    border-radius: 10px !important;
    color: #374151 !important;
    font-weight: 600 !important;
    font-size: .82rem !important;
    transition: all .15s !important;
}
.stDownloadButton > button:hover {
    border-color: #4f46e5 !important;
    color: #4f46e5 !important;
    background: #eef2ff !important;
}

/* ── Table ── */
.stDataFrame { border-radius: 12px; overflow: hidden; border: 1px solid #e8ecf1; }

/* ── Misc ── */
hr { border-color: #f0f0f5 !important; margin: 1.2rem 0 !important; }
.stStatus { border-radius: 12px !important; border: 1px solid #e8ecf1 !important; }
.stAlert { border-radius: 10px !important; }
.stSlider p { color: #374151 !important; font-weight: 500 !important; }

/* ── Responsive ── */
@media (max-width: 768px) {
    .block-container { padding: 1rem 1rem 2rem; }
    .hero { padding: 2rem 1.2rem 1.6rem; }
    .hero h1 { font-size: 1.5rem; }
    .metrics { gap: .5rem; }
    .mc { min-width: 90px; padding: .7rem .5rem; }
    .mc .mc-v { font-size: 1.2rem; }
}
</style>
""", unsafe_allow_html=True)


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 3. MAPEAMENTO NICHOS → TAGS OSM
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

NICHE_TAGS: dict[str, list[tuple[str, str]]] = {
    "dentista": [("amenity", "dentist"), ("healthcare", "dentist")],
    "odontolog": [("amenity", "dentist"), ("healthcare", "dentist")],
    "clinica": [("amenity", "clinic"), ("healthcare", "clinic")],
    "hospital": [("amenity", "hospital")],
    "farmacia": [("amenity", "pharmacy")],
    "veterinar": [("amenity", "veterinary")],
    "medic": [("amenity", "doctors"), ("amenity", "clinic")],
    "psicolog": [("healthcare", "psychotherapist")],
    "fisiotera": [("healthcare", "physiotherapist")],
    "laboratorio": [("healthcare", "laboratory")],
    "nutri": [("healthcare", "dietitian")],
    "restaurante": [("amenity", "restaurant")],
    "lanchonete": [("amenity", "fast_food")],
    "padaria": [("shop", "bakery")],
    "pizzaria": [("amenity", "restaurant")],
    "bar": [("amenity", "bar")],
    "cafe": [("amenity", "cafe")],
    "confeitaria": [("shop", "confectionery")],
    "acougue": [("shop", "butcher")],
    "sorveteria": [("amenity", "ice_cream")],
    "churrascaria": [("amenity", "restaurant")],
    "advogad": [("office", "lawyer")],
    "advocacia": [("office", "lawyer")],
    "contabil": [("office", "accountant")],
    "contador": [("office", "accountant")],
    "imobiliaria": [("office", "estate_agent")],
    "seguro": [("office", "insurance")],
    "arquitet": [("office", "architect")],
    "engenharia": [("office", "engineer")],
    "supermercado": [("shop", "supermarket")],
    "mercado": [("shop", "supermarket"), ("shop", "convenience")],
    "pet shop": [("shop", "pet")], "petshop": [("shop", "pet")],
    "roupa": [("shop", "clothes")], "moda": [("shop", "clothes")],
    "eletronico": [("shop", "electronics")],
    "moveis": [("shop", "furniture")],
    "livraria": [("shop", "books")],
    "otica": [("shop", "optician")],
    "joalheria": [("shop", "jewelry")],
    "floricultura": [("shop", "florist")],
    "papelaria": [("shop", "stationery")],
    "ferragem": [("shop", "hardware")],
    "cosmetico": [("shop", "cosmetics")],
    "escola": [("amenity", "school")],
    "universidade": [("amenity", "university")],
    "faculdade": [("amenity", "college")],
    "creche": [("amenity", "kindergarten")],
    "autoescola": [("amenity", "driving_school")],
    "curso": [("amenity", "language_school"), ("amenity", "school")],
    "oficina": [("shop", "car_repair")],
    "mecanica": [("shop", "car_repair")],
    "lava jato": [("amenity", "car_wash")],
    "posto": [("amenity", "fuel")],
    "concessionaria": [("shop", "car")],
    "pneu": [("shop", "tyres")],
    "salao": [("shop", "beauty"), ("shop", "hairdresser")],
    "beleza": [("shop", "beauty")],
    "barbearia": [("shop", "hairdresser")],
    "cabeleireiro": [("shop", "hairdresser")],
    "estetica": [("shop", "beauty")],
    "academia": [("leisure", "fitness_centre")],
    "spa": [("leisure", "spa")],
    "hotel": [("tourism", "hotel")],
    "pousada": [("tourism", "guest_house")],
    "hostel": [("tourism", "hostel")],
    "lavanderia": [("shop", "laundry")],
    "coworking": [("amenity", "coworking_space")],
    "grafica": [("shop", "copyshop")],
    "informatica": [("shop", "computer")],
    "igreja": [("amenity", "place_of_worship")],
    "banco": [("amenity", "bank")],
}


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 4. UTILITÁRIOS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

STOP_WORDS = {"de","do","da","dos","das","e","em","no","na","nos","nas","o","a","os","as","um","uma","para","por","com"}
ACCENT_MAP = {"a":"[aáàâã]","e":"[eéèê]","i":"[iíìî]","o":"[oóòôõ]","u":"[uúùû]","c":"[cç]"}
API_HEADERS = {"User-Agent": "LeadsFinderPro/3.0"}

def remover_acentos(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", t) if not unicodedata.combining(c))

def keyword_to_regex(p: str) -> str:
    return "".join(ACCENT_MAP.get(c, re.escape(c)) for c in remover_acentos(p.lower()))

def extrair_keywords(nicho: str) -> list[str]:
    t = remover_acentos(nicho.lower().strip())
    return [p for p in re.split(r"\s+", t) if p not in STOP_WORDS and len(p) >= 3]

def encontrar_tags(nicho: str) -> list[tuple[str, str]]:
    n = remover_acentos(nicho.lower())
    tags = []
    for k, v in NICHE_TAGS.items():
        if k in n:
            tags.extend(v)
    return list(dict.fromkeys(tags))


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 5. BACKEND — APIs GRATUITAS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

ESTADOS_BR = {
    "AC": "Acre", "AL": "Alagoas", "AM": "Amazonas", "AP": "Amapá",
    "BA": "Bahia", "CE": "Ceará", "DF": "Distrito Federal", "ES": "Espírito Santo",
    "GO": "Goiás", "MA": "Maranhão", "MG": "Minas Gerais", "MS": "Mato Grosso do Sul",
    "MT": "Mato Grosso", "PA": "Pará", "PB": "Paraíba", "PE": "Pernambuco",
    "PI": "Piauí", "PR": "Paraná", "RJ": "Rio de Janeiro", "RN": "Rio Grande do Norte",
    "RO": "Rondônia", "RR": "Roraima", "RS": "Rio Grande do Sul", "SC": "Santa Catarina",
    "SE": "Sergipe", "SP": "São Paulo", "TO": "Tocantins",
}

PAISES = [
    "Brasil", "Argentina", "Chile", "Colômbia", "México",
    "Peru", "Uruguai", "Paraguai", "Portugal", "Espanha",
    "Estados Unidos", "Canadá", "Alemanha", "França", "Itália", "Reino Unido",
]


@st.cache_data(ttl=3600)
def descobrir_estado(cidade: str) -> str:
    if not cidade or len(cidade.strip()) < 3:
        return ""
    try:
        r = requests.get("https://nominatim.openstreetmap.org/search",
            params={"city": cidade.strip(), "country": "Brazil", "format": "json", "limit": 1, "addressdetails": 1},
            headers=API_HEADERS, timeout=8)
        if r.status_code == 200 and r.json():
            addr = r.json()[0].get("address", {})
            uf = addr.get("state", "")
            if uf:
                return uf
            partes = r.json()[0].get("display_name", "").split(",")
            return partes[-2].strip() if len(partes) >= 2 else ""
    except Exception:
        pass
    return ""


@st.cache_data(ttl=3600)
def geocode_local(cidade: str = "", estado: str = "", pais: str = "Brazil") -> dict | None:
    """Geocodifica qualquer nível: cidade, estado ou país."""
    params = {"format": "json", "limit": 1, "country": pais}
    if cidade:
        params["city"] = cidade
    if estado:
        params["state"] = estado
    try:
        r = requests.get("https://nominatim.openstreetmap.org/search",
            params=params, headers=API_HEADERS, timeout=10)
        if r.status_code == 200 and r.json():
            d = r.json()[0]
            bb = d.get("boundingbox", [])
            if len(bb) == 4:
                return {"south": bb[0], "north": bb[1], "west": bb[2], "east": bb[3]}
    except Exception:
        pass
    return None

def buscar_overpass(geo: dict, keywords: list[str], tags: list[tuple[str, str]]) -> list[dict]:
    bbox = f'{geo["south"]},{geo["west"]},{geo["north"]},{geo["east"]}'
    partes = []
    for key, val in tags:
        partes.append(f'node["{key}"="{val}"]({bbox});way["{key}"="{val}"]({bbox});')
    if keywords:
        regex = "|".join(keyword_to_regex(k) for k in keywords)
        partes.append(f'node["name"~"{regex}",i]({bbox});way["name"~"{regex}",i]({bbox});')
    if not partes:
        return []
    query = "[out:json][timeout:90];(" + "".join(partes) + ");out center body;"
    for url in ["https://overpass-api.de/api/interpreter", "https://lz4.overpass-api.de/api/interpreter"]:
        try:
            r = requests.post(url, data={"data": query}, headers=API_HEADERS, timeout=90)
            if r.status_code == 200:
                return r.json().get("elements", [])
        except Exception:
            continue
    return []

def buscar_overpass_nome(geo: dict, nicho: str) -> list[dict]:
    bbox = f'{geo["south"]},{geo["west"]},{geo["north"]},{geo["east"]}'
    regex = keyword_to_regex(remover_acentos(nicho.strip()))
    query = f'[out:json][timeout:60];(node["name"~"{regex}",i]({bbox});way["name"~"{regex}",i]({bbox}););out center body;'
    try:
        r = requests.post("https://overpass-api.de/api/interpreter", data={"data": query}, headers=API_HEADERS, timeout=60)
        if r.status_code == 200:
            return r.json().get("elements", [])
    except Exception:
        pass
    return []

def montar_endereco(tags: dict) -> str:
    rua = tags.get("addr:street", "")
    num = tags.get("addr:housenumber", "")
    bairro = tags.get("addr:suburb", "") or tags.get("addr:neighbourhood", "")
    cidade = tags.get("addr:city", "")
    uf = tags.get("addr:state", "")
    cep = tags.get("addr:postcode", "")
    p = []
    if rua:
        p.append(f"{rua}, {num}".rstrip(", ") if num else rua)
    if bairro:
        p.append(bairro)
    if cidade:
        p.append(f"{cidade} - {uf}" if uf else cidade)
    if cep:
        p.append(f"CEP {cep}")
    return " — ".join(p) if p else ""

def processar_elementos(elementos: list[dict], leads: dict, qtd: int):
    for el in elementos:
        if len(leads) >= qtd:
            break
        t = el.get("tags", {})
        nome = t.get("name")
        if not nome:
            continue
        chave = remover_acentos(nome.lower().strip())
        if chave in leads:
            continue
        lat = el.get("lat") or (el.get("center", {}).get("lat"))
        lon = el.get("lon") or (el.get("center", {}).get("lon"))
        leads[chave] = {
            "Empresa": nome,
            "Telefone": t.get("phone") or t.get("contact:phone") or "",
            "E-mail": t.get("email") or t.get("contact:email") or "",
            "Site": t.get("website") or t.get("contact:website") or "",
            "Endereço": montar_endereco(t),
            "Horário": t.get("opening_hours") or "",
            "Ver no Mapa": f"https://www.google.com/maps?q={lat},{lon}" if lat and lon else "",
        }


def _msg(container, texto: str):
    container.markdown(f"<p style='text-align:center;color:#6b7280;font-size:.85rem;'>{texto}</p>", unsafe_allow_html=True)


def extrair_leads(nicho: str, cidade: str, estado: str, pais: str, qtd: int, escopo: str) -> pd.DataFrame:
    bar = st.progress(0)
    msg = st.empty()

    _msg(msg, "Localizando a região no mapa…")
    geo = geocode_local(
        cidade=cidade if escopo == "Cidade" else "",
        estado=estado if escopo in ("Cidade", "Estado") else "",
        pais=pais,
    )
    if not geo:
        bar.empty(); msg.empty()
        label = cidade if escopo == "Cidade" else (estado if escopo == "Estado" else pais)
        st.error(f'Não foi possível localizar **"{label}"**. Verifique a grafia e tente novamente.')
        return pd.DataFrame()
    bar.progress(10)

    _msg(msg, "Preparando os filtros de busca…")
    keywords = extrair_keywords(nicho)
    tags = encontrar_tags(nicho)
    if not keywords and not tags:
        bar.empty(); msg.empty()
        st.error("Segmento não reconhecido. Tente um termo mais simples, como **Restaurante** ou **Dentista**.")
        return pd.DataFrame()
    bar.progress(20)

    _msg(msg, "Varrendo empresas na região…")
    el1 = buscar_overpass(geo, keywords, tags)
    bar.progress(55)

    leads: dict[str, dict] = {}
    _msg(msg, "Coletando dados de contato…")
    processar_elementos(el1, leads, qtd)
    bar.progress(65)

    if len(leads) < qtd:
        _msg(msg, "Ampliando a busca para mais resultados…")
        time.sleep(2)
        el2 = buscar_overpass_nome(geo, nicho)
        processar_elementos(el2, leads, qtd)
    bar.progress(85)

    _msg(msg, "Organizando sua base de leads…")

    if not leads:
        bar.empty(); msg.empty()
        return pd.DataFrame()

    df = pd.DataFrame(list(leads.values())[:qtd])
    bar.progress(100)
    time.sleep(0.3)
    bar.empty(); msg.empty()
    return df


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 6. EXPORTAÇÕES ESTILIZADAS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def gerar_excel(df: pd.DataFrame, nicho: str, cidade: str) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_export = df.drop(columns=["Ver no Mapa"], errors="ignore")
        df_export.to_excel(writer, index=False, sheet_name="Leads", startrow=2)
        ws = writer.sheets["Leads"]

        # Título
        ws.merge_cells("A1:F1")
        cell_title = ws["A1"]
        cell_title.value = f"Leads Finder Pro — {nicho} em {cidade}"
        cell_title.font = Font(name="Calibri", size=14, bold=True, color="4F46E5")
        cell_title.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 32

        # Subtítulo
        ws.merge_cells("A2:F2")
        cell_sub = ws["A2"]
        cell_sub.value = f"Gerado em {time.strftime('%d/%m/%Y às %H:%M')} — {len(df)} leads encontrados"
        cell_sub.font = Font(name="Calibri", size=9, color="999999")
        ws.row_dimensions[2].height = 18

        # Cabeçalho
        header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        thin_border = Border(
            bottom=Side(style="thin", color="E5E7EB"),
        )

        for col_idx, col_name in enumerate(df_export.columns, 1):
            cell = ws.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
        ws.row_dimensions[3].height = 28

        # Dados
        data_font = Font(name="Calibri", size=9.5, color="374151")
        data_align = Alignment(vertical="center", wrap_text=True)
        alt_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

        for row_idx in range(4, 4 + len(df_export)):
            for col_idx in range(1, len(df_export.columns) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = data_font
                cell.alignment = data_align
                cell.border = thin_border
                if (row_idx - 4) % 2 == 1:
                    cell.fill = alt_fill

        # Largura automática
        col_widths = {"Empresa": 30, "Telefone": 18, "E-mail": 28, "Site": 30, "Endereço": 40, "Horário": 20}
        for col_idx, col_name in enumerate(df_export.columns, 1):
            ws.column_dimensions[ws.cell(row=3, column=col_idx).column_letter].width = col_widths.get(col_name, 20)

        # Congelar painel
        ws.freeze_panes = "A4"

    return buf.getvalue()


def _pdf_safe(texto: str) -> str:
    """Converte texto para caracteres compatíveis com fontes PDF padrão (latin-1)."""
    replacements = {
        "\u2026": "...", "\u2014": "-", "\u2013": "-", "\u200b": "",
        "\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'",
        "á": "a", "à": "a", "â": "a", "ã": "a",
        "é": "e", "ê": "e", "è": "e",
        "í": "i", "î": "i", "ì": "i",
        "ó": "o", "ô": "o", "õ": "o", "ò": "o",
        "ú": "u", "û": "u", "ù": "u",
        "ç": "c",
        "Á": "A", "À": "A", "Â": "A", "Ã": "A",
        "É": "E", "Ê": "E",
        "Í": "I",
        "Ó": "O", "Ô": "O", "Õ": "O",
        "Ú": "U",
        "Ç": "C",
    }
    for old, new in replacements.items():
        texto = texto.replace(old, new)
    return texto.encode("latin-1", errors="replace").decode("latin-1")


def gerar_pdf(df: pd.DataFrame, nicho: str, cidade: str) -> bytes:
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=18)
    pdf.add_page()

    # Banner superior
    pdf.set_fill_color(79, 70, 229)
    pdf.rect(0, 0, 297, 26, "F")

    pdf.set_font("Helvetica", "B", 14)
    pdf.set_text_color(255, 255, 255)
    pdf.set_xy(12, 5)
    pdf.cell(0, 7, "Leads Finder Pro")

    pdf.set_font("Helvetica", "", 8)
    pdf.set_xy(12, 14)
    pdf.cell(0, 5, _pdf_safe(f"{nicho} em {cidade}  |  {len(df)} leads  |  {time.strftime('%d/%m/%Y %H:%M')}"))

    pdf.set_font("Helvetica", "", 6)
    pdf.set_text_color(200, 200, 230)
    pdf.set_xy(230, 5)
    pdf.cell(55, 7, "por Lucas Caua Sousa", align="R")

    pdf.set_y(32)

    df_export = df.drop(columns=["Ver no Mapa"], errors="ignore")
    colunas = list(df_export.columns)
    safe_colunas = [_pdf_safe(c) for c in colunas]
    w_map = {"Empresa": 52, "Telefone": 35, "E-mail": 50, "Site": 50, "Endereco": 65, "Horario": 25}
    widths = [w_map.get(_pdf_safe(c), 40) for c in colunas]

    # Cabecalho da tabela
    pdf.set_font("Helvetica", "B", 7)
    pdf.set_fill_color(79, 70, 229)
    pdf.set_text_color(255, 255, 255)
    for i, col in enumerate(safe_colunas):
        pdf.cell(widths[i], 7, col, border=0, fill=True, align="C")
    pdf.ln()

    # Dados
    pdf.set_draw_color(240, 240, 245)
    pdf.set_font("Helvetica", "", 6.5)
    for row_idx, (_, row) in enumerate(df_export.iterrows()):
        if row_idx % 2 == 1:
            pdf.set_fill_color(249, 250, 251)
        else:
            pdf.set_fill_color(255, 255, 255)
        pdf.set_text_color(55, 65, 81)

        for i, col in enumerate(colunas):
            valor = _pdf_safe(str(row[col]) if pd.notna(row[col]) else "")
            max_chars = int(widths[i] / 1.6)
            texto = valor[:max_chars] + "..." if len(valor) > max_chars else valor
            pdf.cell(widths[i], 6.5, texto, border=0, fill=True)
        pdf.ln()
        pdf.line(12, pdf.get_y(), 285, pdf.get_y())

    # Rodape
    pdf.set_y(-14)
    pdf.set_font("Helvetica", "I", 6)
    pdf.set_text_color(180, 180, 190)
    pdf.cell(0, 4, f"Leads Finder Pro  |  Gerado em {time.strftime('%d/%m/%Y %H:%M')}  |  Lucas Caua Sousa", align="C")

    return bytes(pdf.output())


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 7. INTERFACE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

st.markdown("""
<div class="hero">
    <h1>Leads <span>Finder</span> Pro</h1>
    <p class="subtitle">Encontre empresas por segmento e localização. Exporte leads prontos para seu CRM em segundos.</p>
    <p style="font-size:.68rem;color:#b0b5bf;margin:.8rem 0 0;letter-spacing:.3px;">criado por <strong style="color:#6b7280;">Lucas Cauã Sousa</strong></p>
</div>
""", unsafe_allow_html=True)

# Session state para auto-preencher estado
if "estado_auto" not in st.session_state:
    st.session_state.estado_auto = ""
if "cidade_anterior" not in st.session_state:
    st.session_state.cidade_anterior = ""

_, col_form, _ = st.columns([1, 2.5, 1])

with col_form:
    # Segmento
    st.markdown('<p class="form-label">Segmento de mercado</p>', unsafe_allow_html=True)
    st.markdown('<p class="form-hint">Qual tipo de empresa você quer encontrar?</p>', unsafe_allow_html=True)
    nicho = st.text_input("Nicho", placeholder="Ex: Restaurante, Clínica Odontológica, Pet Shop…", label_visibility="collapsed")

    st.write("")

    # Abrangência
    st.markdown('<p class="form-label">Abrangência da busca</p>', unsafe_allow_html=True)
    st.markdown('<p class="form-hint">Defina o nível geográfico da prospecção.</p>', unsafe_allow_html=True)
    escopo = st.radio(
        "Escopo",
        options=["Cidade", "Estado", "País"],
        horizontal=True,
        label_visibility="collapsed",
    )

    st.write("")

    # Campos condicionais
    cidade = ""
    estado = ""
    pais = "Brazil"

    if escopo == "Cidade":
        st.markdown('<p class="form-label">Localização</p>', unsafe_allow_html=True)
        st.markdown('<p class="form-hint">Digite a cidade — o estado é preenchido automaticamente.</p>', unsafe_allow_html=True)

        c1, c2 = st.columns([3, 1])
        with c1:
            cidade = st.text_input("Cidade", placeholder="Ex: São Paulo, Curitiba, Belo Horizonte…", label_visibility="collapsed", key="input_cidade")

        # Auto-preencher estado ao digitar cidade
        if cidade and cidade != st.session_state.cidade_anterior:
            st.session_state.estado_auto = descobrir_estado(cidade)
            st.session_state.cidade_anterior = cidade

        with c2:
            estado = st.text_input("Estado", value=st.session_state.estado_auto, placeholder="Ex: SP", label_visibility="collapsed", key="input_estado")

    elif escopo == "Estado":
        st.markdown('<p class="form-label">Estado</p>', unsafe_allow_html=True)
        st.markdown('<p class="form-hint">Selecione o estado para buscar em toda a sua extensão.</p>', unsafe_allow_html=True)
        opcoes_uf = [f"{sigla} — {nome}" for sigla, nome in ESTADOS_BR.items()]
        uf_selecionada = st.selectbox("Estado", options=opcoes_uf, index=25, label_visibility="collapsed")
        estado = uf_selecionada.split(" — ")[1]

    elif escopo == "País":
        st.markdown('<p class="form-label">País</p>', unsafe_allow_html=True)
        st.markdown('<p class="form-hint">Buscas em países inteiros podem trazer muitos resultados.</p>', unsafe_allow_html=True)
        pais = st.selectbox("País", options=PAISES, index=0, label_visibility="collapsed")

    st.write("")

    # Quantidade
    st.markdown('<p class="form-label">Quantidade de leads</p>', unsafe_allow_html=True)
    qtd_leads = st.select_slider("Qtd", options=[10, 20, 40, 60, 100, 200], value=20, label_visibility="collapsed")

    if escopo in ("Estado", "País"):
        st.caption("Buscas em áreas maiores podem demorar um pouco mais e depender da cobertura de dados da região.")

    st.write("")
    buscar = st.button("Extrair Leads", use_container_width=True, type="primary")

st.divider()


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 8. RESULTADOS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

if buscar:
    if not nicho:
        st.warning("Informe o segmento de mercado para iniciar.")
        st.stop()
    if escopo == "Cidade" and not cidade:
        st.warning("Informe a cidade alvo.")
        st.stop()

    # Label da localização para exibição
    if escopo == "Cidade":
        local_label = f"{cidade}, {estado}" if estado else cidade
    elif escopo == "Estado":
        local_label = estado
    else:
        local_label = pais

    t0 = time.time()
    df = extrair_leads(nicho, cidade, estado, pais, qtd_leads, escopo)
    t_total = time.time() - t0

    if df.empty:
        st.info(
            f'Nenhuma empresa encontrada para **"{nicho}"** em **{local_label}**.\n\n'
            "Tente um segmento mais genérico ou verifique a localização."
        )
        st.stop()

    # Métricas
    total = len(df)
    com_tel = int((df["Telefone"] != "").sum())
    com_site = int((df["Site"] != "").sum())
    com_email = int((df["E-mail"] != "").sum())
    com_end = int((df["Endereço"] != "").sum())

    st.markdown(f"""
    <div class="metrics">
        <div class="mc"><span class="mc-v">{total}</span><span class="mc-l">Leads</span></div>
        <div class="mc"><span class="mc-v">{com_tel}</span><span class="mc-l">Telefone</span></div>
        <div class="mc"><span class="mc-v">{com_site}</span><span class="mc-l">Site</span></div>
        <div class="mc"><span class="mc-v">{com_email}</span><span class="mc-l">E-mail</span></div>
        <div class="mc"><span class="mc-v">{com_end}</span><span class="mc-l">Endereço</span></div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown(f"""
    <div class="rbar">
        <p><span>{total}</span> empresas encontradas para "{nicho}" em {local_label}</p>
        <span class="rsub">{t_total:.1f}s</span>
    </div>
    """, unsafe_allow_html=True)

    st.dataframe(
        df, use_container_width=True, hide_index=True,
        column_config={
            "Ver no Mapa": st.column_config.LinkColumn("Mapa", display_text="Abrir"),
            "Site": st.column_config.LinkColumn("Site", display_text="Visitar"),
        },
    )

    # Downloads
    st.write("")
    safe_local = local_label.replace(" ", "_").replace(",", "")
    nome_base = f"leads_{nicho.replace(' ', '_')}_{safe_local}_{time.strftime('%Y%m%d')}"

    col_csv, col_xlsx, col_pdf = st.columns(3)

    with col_csv:
        csv = df.to_csv(index=False, sep=";").encode("utf-8-sig")
        st.download_button("Baixar CSV", data=csv, file_name=f"{nome_base}.csv", mime="text/csv", use_container_width=True)

    with col_xlsx:
        xlsx = gerar_excel(df, nicho, local_label)
        st.download_button("Baixar Excel", data=xlsx, file_name=f"{nome_base}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    with col_pdf:
        pdf_data = gerar_pdf(df, nicho, local_label)
        st.download_button("Baixar PDF", data=pdf_data, file_name=f"{nome_base}.pdf", mime="application/pdf", use_container_width=True)

    st.caption("Todos os arquivos são formatados e prontos para importação em CRMs como HubSpot, RD Station e Salesforce.")
