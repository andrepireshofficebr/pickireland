# -*- coding: utf-8 -*-
"""
PickIreland site generator v2 (Trust & Authority design system).
Usage:  python build.py
Reads:  data/*.json  +  affiliate_links.xlsx
Writes: ../site/

Spreadsheet columns used: id, price_eur, affiliate_link, image_url.
Fill them, run this script, the whole site updates.
"""
import json, os, re, html, datetime, csv, hashlib

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
OUT  = os.environ.get("PICKIRELAND_OUT") or os.path.join(BASE, "..", "docs")
SITE_NAME = "PickIreland"
DOMAIN = "https://pickireland.best"   # change when you buy the domain
YEAR = datetime.date.today().year
TODAY = datetime.date.today().strftime("%d %B %Y")
TODAY_ISO = datetime.date.today().strftime("%Y-%m-%d")
OG_IMAGE = DOMAIN + "/assets/og-default.png"   # imagem padrao de compartilhamento (1200x630)
GA_ID = "G-CEPZNGM1FZ"   # Google Analytics 4 (deixe "" para desativar)
GTAG = ("" if not GA_ID else
        "<!-- Google tag (gtag.js) -->\n"
        f'<script async src="https://www.googletagmanager.com/gtag/js?id={GA_ID}"></script>\n'
        "<script>window.dataLayer=window.dataLayer||[];function gtag(){dataLayer.push(arguments);}"
        f"gtag('js',new Date());gtag('config','{GA_ID}');"
        "document.addEventListener('click',function(e){var a=e.target.closest&&e.target.closest('a[href*=\"amazon.\"]');"
        "if(!a||!window.gtag)return;var c=a.closest('[id],section,article');"
        "gtag('event','affiliate_click',{link_url:a.href,link_text:(a.textContent||'').trim().slice(0,100),"
        "product_block:c&&c.id?c.id:'',outbound:true,transport_type:'beacon'});},true);</script>")
# Banner de cookies discreto e nao-bloqueante (consentimento implicito; permite recusar)
COOKIE_BANNER = """<div id="ckb" style="display:none;position:fixed;left:16px;right:16px;bottom:16px;max-width:560px;margin:0 auto;background:#0E1B26;color:#C4D2DE;border:1px solid #25394a;border-radius:12px;padding:12px 16px;font:14px/1.5 Inter,system-ui,sans-serif;box-shadow:0 12px 32px -12px rgba(0,0,0,.55);z-index:120;gap:12px;align-items:center;flex-wrap:wrap">
<span style="flex:1;min-width:210px">We use cookies to measure site traffic (Google Analytics). <a href="/privacy.html" style="color:#7FD4A8">Learn more</a>.</span>
<button id="ckb-no" style="background:transparent;border:1px solid #3a4f60;color:#C4D2DE;padding:7px 14px;border-radius:8px;cursor:pointer;font-weight:600">Decline</button>
<button id="ckb-ok" style="background:#F0A41C;border:0;color:#2A1A00;padding:7px 16px;border-radius:8px;cursor:pointer;font-weight:700">Accept</button>
</div>
<script>(function(){try{var k='ck_consent',c=localStorage.getItem(k);function ap(v){if(window.gtag){gtag('consent','update',{analytics_storage:v==='granted'?'granted':'denied',ad_storage:'denied'});}}if(c){ap(c);return;}var b=document.getElementById('ckb');if(!b)return;b.style.display='flex';document.getElementById('ckb-ok').onclick=function(){localStorage.setItem(k,'granted');ap('granted');b.style.display='none';};document.getElementById('ckb-no').onclick=function(){localStorage.setItem(k,'denied');ap('denied');b.style.display='none';};}catch(e){}})();</script>"""
# Autor dos guias (E-E-A-T). Edite a bio/url quando quiser; deixe url vazio se nao tiver LinkedIn.
AUTHOR = {
    "name": "André Pires",
    "role": "Founder & Editor",
    "bio": "André Pires founded PickIreland to cut through the noise of online shopping for Irish homes. "
           "Every guide compares products on Irish prices, running costs on Irish electricity, local weather and Irish rules — "
           "so readers can pick the right product without opening 40 tabs.",
    "url": "",          # ex: "https://www.linkedin.com/in/seu-perfil"
    "image": "",         # ex: DOMAIN + "/assets/author.jpg"
}

# ---------------------------------------------------------------- affiliate links
def load_links():
    links = {}
    xlsx = os.path.join(BASE, "affiliate_links.xlsx")
    csvf = os.path.join(BASE, "affiliate_links.csv")
    if os.path.exists(xlsx):
        try:
            from openpyxl import load_workbook
            wb = load_workbook(xlsx, read_only=True)
            ws = wb["Affiliate Links"] if "Affiliate Links" in wb.sheetnames else wb.active
            headers = [str(c.value).strip().lower() if c.value else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]
            def col(name):
                return headers.index(name) if name in headers else None
            id_i, link_i = col("id"), col("affiliate_link")
            price_i, img_i, asin_i = col("price_eur"), col("image_url"), col("asin")
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or id_i is None or not row[id_i]:
                    continue
                pid = str(row[id_i]).strip()
                def val(i):
                    if i is None or row[i] is None: return ""
                    return str(row[i]).strip()
                links[pid] = {"link": val(link_i), "price": row[price_i] if price_i is not None else None, "image": val(img_i),
                              "asin": val(asin_i)}
            return links
        except Exception as e:
            print("! Could not read affiliate_links.xlsx:", e)
    if os.path.exists(csvf):
        with open(csvf, newline="", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                links[row["id"].strip()] = {"link": row.get("affiliate_link", "").strip(),
                                            "price": row.get("price_eur"), "image": row.get("image_url", "").strip()}
    return links

LINKS = load_links()

# Overlay de links exatos preenchidos manualmente (id -> link de afiliado), sem mexer no xlsx.
_extra = os.path.join(BASE, "extra_links.json")
if os.path.exists(_extra):
    for _id, _lnk in json.load(open(_extra, encoding="utf-8")).items():
        if _lnk:
            _d = LINKS.get(_id, {})
            _d["link"] = _lnk
            LINKS[_id] = _d

# ---------------------------------------------------------------- interlinking cruzado entre silos
# Categorias que resolvem problemas adjacentes. Quebra os silos estanques (antes: 0 links
# contextuais cruzando categorias) e espalha link equity para fora do proprio silo.
CROSS_LINKS = {
    "dehumidifiers":     [("heated-airers", "drying laundry indoors without a tumble dryer"),
                          ("air-purifiers", "damp and mould also mean airborne spores"),
                          ("electric-heaters", "warm air holds moisture better")],
    "air-purifiers":     [("dehumidifiers", "high humidity feeds mould spores"),
                          ("robot-vacuums", "less settled dust means less to filter")],
    "electric-heaters":  [("electric-blankets", "3–5 cent an hour to warm a bed instead of a room"),
                          ("dehumidifiers", "drier air is cheaper to heat"),
                          ("home-office", "heating one room while you work")],
    "electric-bikes":    [("electric-scooters", "the shorter-commute alternative")],
    "electric-scooters": [("electric-bikes", "when the commute is longer or hillier")],
    "robot-vacuums":     [("robot-lawn-mowers", "the same hands-off logic, outdoors"),
                          ("air-purifiers", "dust you vacuum is dust you don't breathe")],
    "robot-lawn-mowers": [("robot-vacuums", "the indoor equivalent")],
    "air-fryers":        [("coffee-machines", "the other counter-top running-cost question")],
    "coffee-machines":   [("air-fryers", "the other appliance that pays for itself"),
                          ("home-office", "if the kitchen is also the office")],
    "electric-blankets": [("electric-heaters", "when you need the whole room warm"),
                          ("dehumidifiers", "cold bedrooms are damp bedrooms")],
    "heated-airers":     [("dehumidifiers", "the water from your laundry has to go somewhere"),
                          ("electric-blankets", "the other low-watt winter buy")],
    "home-office":       [("electric-heaters", "heating a home office without heating the house"),
                          ("coffee-machines", "the desk-side coffee question")],
}

def cross_links_html(cat_slug, cats_by_slug):
    """Links contextuais para o guia-cabeca de categorias adjacentes."""
    pairs = CROSS_LINKS.get(cat_slug, [])
    out = []
    for target, why in pairs:
        tc = cats_by_slug.get(target)
        if not tc or not tc["pages"]:
            continue
        head = tc["pages"][0]
        out.append(f'<a href="../{target}/{head["slug"]}.html">'
                   f'<span>{esc(head["h1"])} <i style="font-weight:400;opacity:.72">— {esc(why)}</i></span> {ARROW}</a>')
    if not out:
        return ""
    return ('<div class="related"><h2>Related guides in other categories</h2>'
            + "".join(out) + '</div>')

# ---------------------------------------------------------------- custo de operacao (€/hora)
# Por que existe: em 15/08/2026 a resposta de IA do Bing para "best dehumidifier ireland"
# citava um concorrente (eirehub.ie) pela frase "cost €0.04-0.06 per hour to run" — o custo
# de operacao e o nosso diferencial, e estava perdido dentro da prosa em vez de ser um campo.
# Motor generativo levanta CAMPO ROTULADO, nao paragrafo. Entao viramos campo.
#
# Honestidade: so calculamos onde existe potencia REAL na spec do produto. Sem potencia,
# nao inventamos numero — a linha simplesmente nao aparece.
KWH_RATE = 0.38          # €/kWh, day rate domestico irlandes (SEAI, julho 2026)

# Categorias onde watt = consumo da tomada e "custo por hora" e uma pergunta que o comprador
# realmente faz. Bicicleta, patinete, robo aspirador e cortador sao a bateria: o watt do motor
# nao e consumo continuo, e €/hora ali seria numero sem significado.
MAINS_CATEGORIES = {"dehumidifiers", "electric-heaters", "air-fryers",
                    "air-purifiers", "coffee-machines", "electric-blankets", "heated-airers"}

_POWER_KEYS = ("power", "wattage", "consumption", "rated power", "input")

def _watts(specs):
    """Extrai a potencia em watts das specs. Devolve float ou None. Nunca chuta.

    01/09: a regex exigia 2+ digitos, entao "7 W" (Levoit Core Mini) e "2.5 W" (purificador
    USB de mesa) eram silenciosamente descartados — e purificador e justamente a categoria
    onde o numero baixo E o argumento. Agora aceita 1 digito e decimal. O filtro de chave
    (_POWER_KEYS) e que evita falso positivo, nao a contagem de digitos."""
    for k, v in (specs or {}).items():
        if not any(t in k.lower() for t in _POWER_KEYS):
            continue
        txt = str(v).replace(",", "")
        # pega o MAIOR numero seguido de W (ex: "600-2000 W" -> 2000, que e o consumo maximo)
        nums = [float(m) for m in re.findall(r"(\d{1,5}(?:\.\d+)?)\s*(?:W\b|watt)", txt, re.I)]
        if nums:
            return max(nums)
    return None

def w_txt(w):
    """1450.0 -> '1450', 2.5 -> '2.5'. _watts agora devolve float."""
    return f"{w:g}"

def rc_eur(x):
    """€/hora com casas suficientes para o numero nao sumir. Um purificador de 7 W custa
    €0.003/hora; arredondado para €0.00 ele lê como campo vazio — o oposto do que queremos,
    ja que 'praticamente nada' e justamente o argumento da categoria."""
    if x <= 0:
        return "€0.00"
    if x < 0.001:
        return "&lt;€0.001"      # 2.5 W a noite da €0.00045: um teto, nao um zero
    if x < 0.01:
        return f"€{x:.3f}"
    return f"€{x:.2f}"

def running_cost_line(specs, category):
    """'€0.08' por hora, ou None. Campo curto e extraivel de proposito."""
    if category not in MAINS_CATEGORIES:
        return None
    w = _watts(specs)
    if not w:
        return None
    return f"{rc_eur(w / 1000 * KWH_RATE)}/hour at €{KWH_RATE:.2f}/kWh"

# ------------------------------------------------------- custo por carga (categorias a bateria)
# Por que existe: bicicleta, patinete, robo aspirador e cortador nao tem "custo por hora" com
# significado — o watt do motor nao e consumo continuo. A pergunta que o comprador irlandes faz
# nessas categorias e "quanto custa carregar", e ninguem publica esse numero para a Irlanda.
# A conta e direta: capacidade da bateria em Wh x €0,38/kWh (SEAI, tarifa dia).
#
# Mesma regra dura do "Running cost", nao afrouxar: so entra produto com capacidade REAL na
# spec. Nunca estimar, e nunca ler do nome do produto — o nome e texto de anuncio, a spec e
# campo declarado. Duas formas aceitas:
#   - Wh direto:  "1440 Wh", "48V 624Wh", "873 Wh"
#   - V x Ah:     "48V 15Ah", "36V 13Ah removable", "52V 24Ah"
# "Removable", "Solid commuter range", "20.3Ah — long days" (Ah sem tensao) e "18V Power4All"
# (tensao sem Ah) NAO produzem numero. Ficam sem o campo, de proposito.
#
# Cobertura medida em 06/09/2026: bicicletas 19 de 25 entradas; patinetes 8 de 25 (2 modelos
# distintos); robos aspiradores 0 e cortadores 0 — as specs deles nao trazem capacidade. Por
# isso as duas categorias de robo NAO entram aqui. Entram no dia em que o dado existir.
BATTERY_CATEGORIES = {"electric-bikes", "electric-scooters"}

_BATTERY_KEYS = ("battery", "capacity", "pack", "cell")

def _battery_wh(specs):
    """Capacidade da bateria em Wh a partir das specs. float ou None. Nunca chuta.

    Wh explicito ganha de V x Ah: quando a spec traz "48V 624Wh" o fabricante ja fez a conta
    (e as vezes a tensao nominal nao e a que ele usou), entao o numero publicado vale mais."""
    for k, v in (specs or {}).items():
        if not any(t in k.lower() for t in _BATTERY_KEYS):
            continue
        txt = str(v).replace(",", "")
        wh = re.findall(r"(\d{2,5}(?:\.\d+)?)\s*Wh\b", txt, re.I)
        if wh:
            return max(float(x) for x in wh)
        volts = re.findall(r"(\d{2,3}(?:\.\d+)?)\s*V\b", txt, re.I)
        amps  = re.findall(r"(\d{1,3}(?:\.\d+)?)\s*Ah\b", txt, re.I)
        if volts and amps:
            return float(volts[0]) * float(amps[0])
    return None

def cc_eur(x):
    """Custo de uma carga. Nunca cai abaixo de 2 casas: a menor bateria do catalogo (280 Wh)
    da €0.11, entao nao ha o problema de sumir em zero que rc_eur() tem de tratar."""
    return f"€{x:.2f}"

def charge_cost_line(specs, category):
    """'€0.27 per full charge at €0.38/kWh', ou None. Campo curto e extraivel de proposito."""
    if category not in BATTERY_CATEGORIES:
        return None
    wh = _battery_wh(specs)
    if not wh:
        return None
    return f"{cc_eur(wh / 1000 * KWH_RATE)} per full charge at €{KWH_RATE:.2f}/kWh"

# O qualificador aqui e o OPOSTO do das categorias de tomada, e isso importa: la o numero e um
# TETO (o termostato desliga o elemento, entao gasta-se menos). Aqui e um PISO — o carregador
# perde alguns por cento em calor, entao a tomada entrega um pouco mais do que a bateria guarda.
# Escrever "na pratica gasta menos" numa pagina de bicicleta seria falso. Em 22/08 um texto
# unico para todas as categorias ja produziu erro factual; nao repetir.
CC_QUALIFIER = ("this is the energy the battery stores, so the wall socket delivers a few "
                "percent more — charger losses are heat, not capacity")

# ---------------------------------------------------------------- grafico de custo de operacao
# Por que existe: o site tem ZERO imagem de produto (a Amazon so autoriza imagem via API, e a
# API exige 10 vendas/30 dias). Grafico gerado por codigo a partir das nossas proprias specs e
# o unico ativo visual possivel hoje — e resolve dois problemas de uma vez: a pagina deixa de
# ser um muro de texto, e o motor generativo ganha um numero comparativo com fonte declarada.
#
# Regras (mesmas do campo "Running cost", nao afrouxar):
#  - so entra produto com potencia REAL na spec. Sem watt, fica de fora. Nunca estimar.
#  - se sobrarem menos de RC_CHART_MIN produtos, nao desenha nada — 2 barras nao e comparacao.
#  - o SVG e inline e usa <text> de verdade (nao imagem), entao o numero e extraivel.
#  - a legenda declara quantos dos N produtos da pagina publicam potencia. Honestidade visivel.
RC_CHART_MIN = 3        # minimo de produtos com potencia para o grafico existir
RC_NOUN = {"dehumidifiers": "dehumidifier", "electric-heaters": "heater",
           "air-fryers": "air fryer", "air-purifiers": "air purifier",
           "coffee-machines": "coffee machine", "electric-blankets": "blanket",
           "heated-airers": "airer"}
# Por que a conta de cima e um TETO, e nao a conta real — a razao muda por categoria.
# Escrever "o humidostato desliga o compressor" numa pagina de air fryer seria falso, e foi
# o que a primeira versao deste bloco fez em 22/08 (o texto era unico para todas). Cada
# categoria tem de dizer a verdade da sua.
RC_QUALIFIER = {
 "dehumidifiers": "a humidistat cycles the compressor off once the room reaches the target "
                  "humidity, so the unit is not drawing full power the whole time",
 "electric-heaters": "a thermostat cycles the element off once the room is up to temperature, "
                     "so few heaters draw their rated wattage continuously",
 "air-fryers": "an air fryer only draws full power while the element is heating, and most "
               "recipes run for 15\u201325 minutes rather than a full hour",
 "air-purifiers": "the rated figure is the top fan speed, and most people run a purifier "
                  "well below it",
 "coffee-machines": "the element draws full power only while it heats up, which is a fraction "
                    "of the time the machine is switched on",
 # 28/09: blanket e airer tem verdades opostas. Nao unificar.
 "electric-blankets": "most people pre-warm the bed on the top setting and then drop to the lowest "
                      "setting or switch off, so a night costs a fraction of eight full-power hours",
 "heated-airers": "the saving comes only from switching it off sooner — most heated airers have no "
                  "thermostat, so while one is on it draws close to this figure",
}

def _rc_rows(products, category):
    """[(nome, watts, euros_por_hora)] ordenado do mais barato ao mais caro."""
    if category not in MAINS_CATEGORIES:
        return []
    rows = []
    for p in products:
        w = _watts(p.get("specs") or {})
        if w:
            rows.append((p["name"], w, w / 1000 * KWH_RATE))
    rows.sort(key=lambda r: r[1])
    return rows

def _short(name, n=38):
    return name if len(name) <= n else name[:n - 1].rstrip(" ,-&") + "\u2026"

def running_cost_chart(products, category, unit_noun="unit", more_href=None, more_text=""):
    """Bloco <h2> + <figure> com as barras de custo/hora. '' se nao houver dado suficiente.

    Barras em HTML/CSS, nao SVG: um SVG com viewBox fixo encolhe a fonte junto com a
    largura e no telemovel fica ilegivel — e o telemovel e a maior parte do trafego.
    Em HTML o texto e texto de verdade em qualquer largura, reflui, e o motor generativo
    levanta o numero sem depender de saber ler <text> dentro de <svg>."""
    rows = _rc_rows(products, category)
    if len(rows) < RC_CHART_MIN:
        return ""
    hi = max(r[2] for r in rows)
    items = []
    for i, (name, w, eur) in enumerate(rows):
        pct = max(4.0, round(100.0 * eur / hi, 1))
        cheap = ' rc-best' if i == 0 else ''
        tag = ' <b class="rc-tag">cheapest to run</b>' if i == 0 else ''
        items.append(
            f'<li><span class="rcn">{esc(name)}</span>'
            f'<span class="rcb"><span class="rcf{cheap}" style="width:{pct}%"></span></span>'
            f'<span class="rcv">{rc_eur(eur)}/hour<i> \u00b7 {w_txt(w)}\u2009W</i>{tag}</span></li>')
    lo_name, lo_w, lo_e = rows[0]
    hi_name, hi_w, hi_e = rows[-1]
    ratio = hi_w / lo_w
    spread = f" \u2014 a {ratio:.1f}\u00d7 difference between them" if ratio >= 1.5 else ""
    have, total = len(rows), len(products)
    gap = total - have
    missing = ("" if gap == 0 else
               f" {have} of the {total} {unit_noun}s on this page have a manufacturer-published "
               + ("power figure; the other one is left out rather than estimated." if gap == 1
                  else f"power figure; the other {gap} are left out rather than estimated."))
    cap = (f"At Ireland\u2019s day rate of \u20ac{KWH_RATE:.2f}/kWh, the cheapest "
           f"{unit_noun} here is the {esc(lo_name)} at \u20ac{lo_e:.2f} per hour "
           f"({lo_w}\u2009W) and the most expensive is the {esc(hi_name)} at "
           f"\u20ac{hi_e:.2f} per hour ({hi_w}\u2009W){spread}."
           f"{missing} These are ceilings, not bills: the figure is the manufacturer\u2019s "
           f"rated draw at full power multiplied by the tariff, and in practice "
           f"{RC_QUALIFIER.get(category, 'the appliance rarely runs at its rated maximum')}. "
           f'Tariff source: <a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" '
           f'rel="nofollow noopener" target="_blank">SEAI</a>, July 2026.')
    # Ponte para a tabela de referencia da categoria (o ativo linkavel). So aparece quando
    # a pagina de referencia existe — sem link morto se a categoria ainda nao tiver uma.
    if more_href:
        cap += f' <a href="{more_href}">{esc(more_text)}</a>'
    return (f'<h2>What each one costs to run</h2>\n'
            f'<figure class="rcfig">'
            f'<p class="rcax">Cost per hour at full power, at \u20ac{KWH_RATE:.2f}/kWh '
            f'\u2014 cheapest first</p>'
            f'<ol class="rcbars">{"".join(items)}</ol>'
            f'<figcaption>{cap}</figcaption></figure>')

# ---------------------------------------------------------------- pagina de referencia de custo (ativo linkavel)
# Por que existe (semana 2 do plano de crescimento, 29/08/2026): o site tem zero backlinks.
# Ninguem linka para "os 5 melhores desumidificadores" — todo mundo tem essa lista. Linka-se
# para um NUMERO com metodologia aberta: "quanto custa, em euros por hora, rodar cada
# desumidificador na Irlanda". Esta pagina e esse numero, numa tabela unica, com a conta a
# vista e a tarifa citada. Serve tres publicos de uma vez: quem procura o custo, quem escreve
# um artigo e precisa de fonte, e o motor generativo que precisa de campo rotulado.
#
# Honestidade que NAO se afrouxa aqui:
#  - so entra modelo com potencia publicada pelo fabricante. Sem watt, vai para a segunda
#    tabela, declarado como "not published". Nunca estimado.
#  - o modelo repetido em varias guias entra UMA vez (dedupe por nome). Contar deh-001 e
#    deh-010 como dois produtos inflaria a tabela com o mesmo aparelho.
#  - €/litro usa a extracao NOMINAL, que e medida em laboratorio a 30 °C / 80% HR. Casa
#    irlandesa no inverno esta muito abaixo disso, logo o €/litro real e PIOR. Dito na pagina.
KWH_RATE_NIGHT = 0.18    # €/kWh, ponto medio da faixa €0.17-0.19 de smart meter (julho 2026)
RC_REF_HOURS_DAY = 8     # horas/dia da estimativa mensal — declarado, nao escondido

def _extraction_lpd(specs):
    """Extracao nominal em litros/dia. Devolve float ou None. Nunca chuta.
    Aceita 'L/day' e converte 'ml/day'; ignora qualquer outra unidade."""
    for k, v in (specs or {}).items():
        if "extraction" not in k.lower():
            continue
        txt = str(v).replace(",", "")
        m = re.search(r"(\d+(?:\.\d+)?)\s*ml\s*/?\s*day", txt, re.I)
        if m:
            return float(m.group(1)) / 1000.0
        m = re.search(r"(\d+(?:\.\d+)?)\s*L\s*/?\s*day", txt, re.I)
        if m:
            return float(m.group(1))
    return None

def _unique_products(cat):
    """Todos os produtos da categoria, um por modelo. Chave = nome normalizado,
    porque o mesmo aparelho aparece com ids diferentes em guias diferentes."""
    seen, out = {}, []
    for pg in cat["pages"]:
        for p in pg["products"]:
            key = re.sub(r"\s+", " ", p["name"]).strip().lower()
            if key in seen:
                continue
            seen[key] = True
            out.append(p)
    return out

# Uma pagina de referencia por categoria de tomada. Hoje so dehumidifiers (o item da semana 2
# do plano); heaters e air-fryers entram na semana 4 acrescentando a entrada aqui.
RC_REF_PAGES = {
    "dehumidifiers": {
        "slug": "dehumidifier-running-costs-ireland",
        "title": "What Dehumidifiers Cost to Run in Ireland (2026)",
        "h1": "What a dehumidifier actually costs to run in Ireland",
        "desc": "Rated power, cost per hour at Irish day and night rates, cost per month "
                "and cost per litre of water removed, for every dehumidifier we track.",
        "noun": "dehumidifier",
        "noun_pl": "dehumidifiers",
        "unit": "litre of water removed",
        "hours_day": 8,
        "hours_text": "8 hours a day",
        "amount_spec": "Extraction",
        "amount_head": "Rated extraction",
        "unit_note_label": "extraction",
        "ceiling_short": "the humidistat switches the compressor off once the room reaches "
                         "its target humidity, so a real bill lands below them.",
        "link_text": "See the full running-cost table for every dehumidifier we track →",
        # Por que a conta e um TETO — a razao e FISICA DA CATEGORIA e muda de uma para outra.
        # Em 22/08 um texto unico para todas as categorias afirmou "o humidostato desliga o
        # compressor" numa pagina de air fryer. Nao repetir: cada categoria escreve o seu.
        "ceiling_note":
            "A compressor dehumidifier with a humidistat switches the compressor off once the "
            "room hits the target humidity, so it spends a good part of every hour drawing "
            "almost nothing. Desiccant models are the exception worth knowing about: they heat "
            "a rotor rather than run a compressor, so they sit much closer to their rated draw "
            "the whole time they are on — the Meaco DD8L in the table above is one of these, "
            "and its figure is nearer to a real hourly cost than the others.",
        # A ressalva da unidade de comparacao (€/litro). Tambem especifica da categoria.
        "unit_note":
            "Manufacturers rate extraction at around 30&nbsp;°C and 80% relative humidity. An "
            "Irish bedroom in November is nowhere near that, so a unit rated at 12&nbsp;L/day "
            "will pull out considerably less, and the real cost per litre will be higher than "
            "the column above. We show the rated figure because it is the one the manufacturer "
            "publishes and the one you can verify — not because we think you will get it.",
    },
    # As tres abaixo entraram em 01/09, depois de a pesquisa de potencia fechar a lacuna de
    # dados (74 cards ganharam watts). Cada uma tem horas/dia e ressalva PROPRIAS: um aquecedor
    # nao roda 8 h/dia como um desumidificador, e um air fryer nao roda nem meia hora.
    # Coffee machines ficam DE FORA de proposito: uma maquina de cafe fica ligada por minutos,
    # entao custo/mes por horas/dia seria um numero certo respondendo a pergunta errada.
    "electric-heaters": {
        "link_text": "See what every heater we track costs per hour →",
        "slug": "electric-heater-running-costs-ireland",
        "title": "What Electric Heaters Cost to Run in Ireland (2026)",
        "h1": "What an electric heater actually costs to run in Ireland",
        "desc": "Rated power and cost per hour at Irish day and night rates, plus cost per "
                "month over a winter evening, for every electric heater we track.",
        "noun": "heater",
        "noun_pl": "heaters",
        "unit": None,
        "hours_day": 5,
        "hours_text": "5 hours a day",
        "amount_spec": "Type",
        "amount_head": "Heater type",
        "ceiling_short": "a thermostat switches the element off once the room is up to "
                         "temperature, so few heaters draw their rated wattage for a full "
                         "hour and a real bill lands below them.",
        "ceiling_note":
            "Every heater here converts essentially all the electricity it draws into heat, "
            "so at full power a 2 kW heater costs the same to run whatever the badge on it "
            "says. What separates them is how much of the hour they spend at full power: a "
            "heater with a decent thermostat reaches the set temperature and then idles, "
            "while a cheap two-setting fan heater with no thermostat runs flat out until you "
            "switch it off. That is where the difference in a real bill comes from, not from "
            "one heater being more efficient than another.",
    },
    "air-fryers": {
        "link_text": "See what every air fryer we track costs to run →",
        "slug": "air-fryer-running-costs-ireland",
        "title": "What Air Fryers Cost to Run in Ireland (2026)",
        "h1": "What an air fryer actually costs to run in Ireland",
        "desc": "Rated power and cost per hour at Irish day and night rates for every air "
                "fryer we track, plus what a typical cook actually costs.",
        "noun": "air fryer",
        "noun_pl": "air fryers",
        "unit": None,
        "hours_day": 0.5,
        "hours_text": "30 minutes a day",
        "amount_spec": "Capacity",
        "amount_head": "Capacity",
        "ceiling_short": "the element only draws full power while it is heating, and most "
                         "recipes run for 15 to 25 minutes rather than a full hour, so a "
                         "real bill lands well below them.",
        "ceiling_note":
            "An air fryer is a fan and a heating element in a small insulated box. The element "
            "pulls its rated wattage while it is bringing the box up to temperature and then "
            "cycles, so a 2,400 W machine is not pulling 2,400 W for the whole cook. The "
            "comparison that matters for most households is not against another air fryer but "
            "against the oven: a fan oven drawing around 2 kW has a far larger cavity to heat "
            "and a longer preheat, which is where the running-cost saving actually comes from.",
    },
    "air-purifiers": {
        "link_text": "See what every air purifier we track costs to run →",
        "slug": "air-purifier-running-costs-ireland",
        "title": "What Air Purifiers Cost to Run in Ireland (2026)",
        "h1": "What an air purifier actually costs to run in Ireland",
        "desc": "Rated power and cost per hour at Irish day and night rates for every air "
                "purifier we track — the appliance people most often assume is expensive.",
        "noun": "air purifier",
        "noun_pl": "air purifiers",
        "unit": None,
        "hours_day": 12,
        "hours_text": "12 hours a day",
        "amount_spec": "Coverage",
        "amount_head": "Rated coverage",
        "ceiling_short": "the rated figure is the top fan speed, and almost nobody runs a "
                         "purifier flat out, so a real bill lands well below them.",
        "ceiling_note":
            "The rated wattage of an air purifier is its draw on the highest fan speed. On "
            "auto or sleep mode — how most of these actually get used — a unit rated at "
            "40 W is often pulling under 10. This is the appliance people most often assume "
            "is expensive to leave on, and the table above is the argument that it is not: "
            "even at the ceiling figure, running the most power-hungry purifier here costs "
            "less per month than the cheapest heater on this site costs in a single evening. "
            "Filters, not electricity, are what an air purifier costs you.",
    },
}

# Artigos informacionais de custo (semana 3 da fila, 05/09/2026). Um por categoria, no
# maximo. Fica aqui em cima, junto de RC_REF_PAGES, porque o hub e a propria pagina de
# referencia precisam saber que o artigo existe para linkar para ele.
RC_ARTICLES = {
    "dehumidifiers": {
        "slug": "how-much-does-a-dehumidifier-cost-to-run-ireland",
        "title": "How Much Does a Dehumidifier Cost to Run in Ireland?",
        "h1": "How much does a dehumidifier cost to run in Ireland?",
        "desc": "What a dehumidifier costs per hour, per night and per month at Irish "
                "electricity rates, with the arithmetic shown and the assumptions named.",
        "crumb": "Running cost explained",
        "hub_text": "How much does a dehumidifier cost to run in Ireland?",
    },
}

# ---------------------------------------------------------------- grupo de aquecedores (04/11/2026)
# Plano "€1.000/mes": aquecedor e a unica categoria que ja ranqueia no Google. Este bloco cria
# paginas informativas do mesmo assunto, todas ligando para os 5 guias de compra, e melhora a
# tabela de custo de aquecedores (que JA cobre "quanto custa rodar um aquecedor na Irlanda" —
# por isso nao ha artigo separado com essa pergunta: seria canibalizacao da propria tabela).
#
# Regras (mesmas do resto do site, nao afrouxar):
#  - todo euro vem de watts publicados x KWH_RATE / KWH_RATE_NIGHT. Nada digitado a mao.
#  - o TIPO do aquecedor vem do campo Type da spec ou do nome do anuncio. Onde nenhum dos dois
#    diz, entra no override abaixo com a razao. Aquecedor sem tipo derruba o build (assert).
#  - nunca afirmar que um tipo "gasta menos" por hora: a mesma potencia custa o mesmo. A
#    diferenca real vem de potencia e de termostato. Dito na pagina.
HEATER_TYPE_OVERRIDE = {
    # o nome do anuncio nao diz o tipo; a linha Dragon 4 (TRD4/TRDX4) da De'Longhi e de
    # radiadores a oleo — mesma familia do TRDX40820E, que o anuncio chama de Oil-Filled.
    "De'Longhi Dragon 4 Pro TRDX41025E (Digital)": "oil",
}
HEATER_TYPE_ORDER = ("oil", "panel", "fan")
HEATER_TYPE_LABEL = {"oil": "Oil-filled radiator", "panel": "Panel or wall heater",
                     "fan": "Fan or ceramic heater"}
HEATER_TYPE_TXT = {
    "oil": {"speed": "Slowest to get going: the oil has to warm up first, then it keeps giving "
                     "off heat for a while after it switches off",
            "best": "Long, steady heat: a living room for the evening or a bedroom overnight",
            "watch": "The fins get hot to the touch; heavy to move; poor for a 20-minute warm-up"},
    "panel": {"speed": "Medium: warms the room by convection, with little stored heat",
              "best": "Wall-mounting, timers and smart control; bathrooms only if the model is IP-rated",
              "watch": "A slim 1 kW panel will struggle in a large or draughty room"},
    "fan": {"speed": "Fastest: blows warm air at you within minutes",
            "best": "Short bursts: a cold room before you dress, a home office for an hour",
            "watch": "Noisy; a model without a thermostat runs flat out until you switch it off; "
                     "keep it clear of bedding and curtains"},
}
HEATER_LOAD = 0.60   # fracao do tempo em potencia plena com termostato — MESMA suposicao do
                     # calculador (CALC_DEF load 60). Declarada como suposicao na pagina.
HEATER_EVENING_H = 5 # mesma janela da tabela de referencia (hours_day 5)

def _heater_type(p):
    if p["name"] in HEATER_TYPE_OVERRIDE:
        return HEATER_TYPE_OVERRIDE[p["name"]]
    t = str((p.get("specs") or {}).get("Type", "")).lower()
    n = p["name"].lower()
    if "oil" in t or "oil" in n:
        return "oil"
    if "panel" in t or "panel" in n or "electric radiator" in n:
        return "panel"
    if any(k in t or k in n for k in ("fan", "ceramic", "ptc", "tower")):
        return "fan"
    return None

def _heater_models():
    """Um registro por modelo de aquecedor com potencia publicada, do menor ao maior watt."""
    cat = next(c for c in CATS if c["category"] == "electric-heaters")
    seen, out = set(), []
    for pg in cat["pages"]:
        for p in pg["products"]:
            key = re.sub(r"\s+", " ", p["name"]).strip().lower()
            if key in seen:
                continue
            seen.add(key)
            w = _watts(p.get("specs") or {})
            if not w:
                continue
            t = _heater_type(p)
            assert t, f"aquecedor sem tipo (acrescente ao HEATER_TYPE_OVERRIDE): {p['name']}"
            out.append({"p": p, "w": w, "t": t, "price": product_price(p),
                        "href": f'{pg["slug"]}.html#{p["id"]}'})
    out.sort(key=lambda r: (r["w"], r["p"]["name"]))
    return out

def _kw(w):
    return f"{w / 1000:g} kW" if w >= 1000 else f"{w:g} W"

def _e2(x):
    return f"€{x:,.2f}"

def _hlink(r):
    return f'<a href="{r["href"]}">{esc(r["p"]["name"])}</a>'

def _by_id(models, pid):
    r = next((m for m in models if m["p"]["id"] == pid), None)
    assert r, f"produto {pid} sumiu dos dados de aquecedor — revisar a pagina do quarto"
    return r

def heater_type_table(models, price_col=False):
    rows = ""
    for t in HEATER_TYPE_ORDER:
        ms = [m for m in models if m["t"] == t]
        if not ms:
            continue
        lo, hi = ms[0]["w"], ms[-1]["w"]
        wr = _kw(lo) if lo == hi else f"{_kw(lo)}–{_kw(hi)}"
        cr = (rc_eur(lo / 1000 * KWH_RATE) if lo == hi else
              f"{rc_eur(lo / 1000 * KWH_RATE)}–{rc_eur(hi / 1000 * KWH_RATE)}")
        prices = sorted(m["price"] for m in ms if m["price"])
        pc = ""
        if price_col:
            pc = (f"<td>€{prices[0]:g}–€{prices[-1]:g}</td>" if prices else "<td>—</td>")
        tx = HEATER_TYPE_TXT[t]
        rows += (f"<tr><td><b>{HEATER_TYPE_LABEL[t]}</b><br><small>{len(ms)} models we track</small></td>"
                 f"<td>{wr}</td><td>{cr}</td>{pc}<td>{esc(tx['speed'])}</td>"
                 f"<td>{esc(tx['best'])}</td><td>{esc(tx['watch'])}</td></tr>")
    head = ("<tr><th>Type</th><th>Power range</th><th>Cost per hour at full power (day rate)</th>"
            + ("<th>Price in our guides</th>" if price_col else "")
            + "<th>How fast it heats</th><th>Best for</th><th>Watch out for</th></tr>")
    return f'<div class="tbl-scroll"><table class="cmp">{head}{rows}</table></div>'

def heater_power_table(models):
    by_w = {}
    for m in models:
        by_w.setdefault(m["w"], []).append(m)
    rows = ""
    for w in sorted(by_w):
        ms = by_w[w]
        names = ", ".join(_hlink(m) for m in ms[:3]) + (f" and {len(ms) - 3} more" if len(ms) > 3 else "")
        rows += (f"<tr><td><b>{_kw(w)}</b></td><td>{rc_eur(w / 1000 * KWH_RATE)}</td>"
                 f"<td>{rc_eur(w / 1000 * KWH_RATE_NIGHT)}</td>"
                 f"<td>{_e2(w / 1000 * KWH_RATE * HEATER_EVENING_H)}</td><td>{names}</td></tr>")
    head = ("<tr><th>Heater power</th><th>Per hour (day)</th><th>Per hour (night)</th>"
            f"<th>{HEATER_EVENING_H}-hour evening, flat out (day)</th><th>Models in our guides</th></tr>")
    return f'<div class="tbl-scroll"><table class="cmp">{head}{rows}</table></div>'

def _mode_watts(models):
    cnt = {}
    for m in models:
        cnt[m["w"]] = cnt.get(m["w"], 0) + 1
    return max(cnt, key=lambda w: (cnt[w], w))

def heater_ref_extras():
    """Acrescimos da tabela de custo de aquecedores: resposta direta, tabela por potencia, por
    tipo, FAQ e links para o grupo. So para electric-heaters; as outras categorias nao mudam."""
    ms = _heater_models()
    mode = _mode_watts(ms)
    assert any(m["w"] == 2000 for m in ms), "FAQ de 2 kW sem nenhum aquecedor de 2 kW"
    lead = (f"A {_kw(mode)} electric heater, the most common size in our guides, costs "
            f"{rc_eur(mode / 1000 * KWH_RATE)} an hour at full power in Ireland. ")
    lo2 = ms[:2]
    links = "".join(f'<a href="{t["slug"]}.html">{esc(t["hub_text"])} {ARROW}</a>' for t in HEATER_TOPICS)
    html_ = f"""
<h2>Cost per hour by heater power</h2>
<p>What you pay depends on the wattage, not the shape of the heater. Every row below is the
rated power times the unit rate; the last column shows which heaters in our guides draw that
much. Heaters with two or three settings are listed at their highest one.</p>
{heater_power_table(ms)}
<h2>Cost per hour by type of heater</h2>
<p>Oil-filled radiators, panel heaters and fan heaters all turn the electricity they use into
heat, so at the same wattage they cost the same per hour. They differ in power range, in how
quickly they warm a room and in what they are good for.
<a href="{HEATER_TOPICS[0]['slug']}.html">Which type is cheapest to run, compared side by side</a>.</p>
{heater_type_table(ms)}
"""
    faqs = [
        {"q": "How much does a 2 kW heater cost per hour in Ireland?",
         "a": (f"{rc_eur(2 * KWH_RATE)} an hour at full power on a day rate of {_e2(KWH_RATE)}/kWh, "
               f"and {rc_eur(2 * KWH_RATE_NIGHT)} on a smart-meter night rate of {_e2(KWH_RATE_NIGHT)}/kWh. "
               f"With a thermostat it spends part of each hour switched off, so the real cost is lower.")},
        {"q": "Is an oil-filled radiator cheaper to run than a fan heater?",
         "a": (f"Not per hour at the same wattage: a 2 kW oil radiator and a 2 kW fan heater both cost "
               f"{rc_eur(2 * KWH_RATE)} an hour at full power. The oil radiator usually works out cheaper "
               f"over a long evening because its thermostat cycles and the oil keeps releasing heat. A fan "
               f"heater is cheaper for a short burst.")},
        {"q": "How much does it cost to run an electric heater all night?",
         "a": (f"Eight hours at full power costs {_e2(2 * 8 * KWH_RATE)} for a 2 kW heater and "
               f"{_e2(1 * 8 * KWH_RATE)} for a 1 kW heater at the day rate, or {_e2(2 * 8 * KWH_RATE_NIGHT)} "
               f"and {_e2(1 * 8 * KWH_RATE_NIGHT)} on a night rate. A thermostat and a timer bring that down.")},
        {"q": "What is the cheapest electric heater to run?",
         "a": (f"The one with the lowest wattage that still heats your room. The lowest-power heaters in our "
               f"guides are the {lo2[0]['p']['name']} ({_kw(lo2[0]['w'])}, {rc_eur(lo2[0]['w'] / 1000 * KWH_RATE)} an hour) "
               f"and the {lo2[1]['p']['name']} ({_kw(lo2[1]['w'])}, {rc_eur(lo2[1]['w'] / 1000 * KWH_RATE)} an hour). "
               f"Both suit a small room only.")},
    ]
    hsh = (json.dumps([[m["p"]["name"], m["w"], m["t"]] for m in ms], ensure_ascii=False)
           + lead + html_ + json.dumps(faqs, ensure_ascii=False))
    return {"lead": lead, "html": html_, "faqs": faqs, "links": links, "hash": hsh}

# ---------------------------------------------------------------- comparacoes "X vs Y" (02/12/2026)
# Escolhidas pelo GA4 (paginas com mais sessoes/eventos em nov/2026: cadeiras ergonomicas,
# aquecedores, desumidificadores). Precos, notas, specs e custo/hora vem SEMPRE dos cards
# (mesmo id) no momento do build; o texto fixo abaixo nao cita preco nem nota.
VS_PAGES = [
    {"cat": "home-office", "slug": "sihoo-m18-vs-sihoo-m57-ireland", "a": "ofc-003", "b": "ofc-026",
     "guide": "best-ergonomic-office-chairs-ireland",
     "title": "SIHOO M18 vs M57: Which Ergonomic Chair? (Ireland 2026)",
     "h1": "SIHOO M18 vs SIHOO M57: which ergonomic chair should you buy?",
     "crumb": "SIHOO M18 vs M57",
     "desc": "SIHOO M18 vs SIHOO M57 for Irish home offices: arms, lumbar, recline, load rating, owner ratings and Amazon.ie prices side by side.",
     "lead": "Both are mesh chairs from SIHOO, sold by SIHOO on Amazon.ie, rated for 150 kg and holding the same owner rating. The difference is in the arms: the M57 has 3D adjustable armrests and a stated 90° to 126° recline, while the M18 has 2D arms and adds an adjustable headrest.",
     "pick_a": ["You want an adjustable headrest", "You want the lower price of the two", "2D arms (up/down) are enough for your desk"],
     "pick_b": ["You want armrests that also move in and out or pivot (3D)", "You want a stated recline range (90° to 126°)", "You want lumbar support that adjusts in height as well as depth"],
     "faqs": [
        ("Is the SIHOO M57 better than the M18?", "Not across the board. The M57 has more adjustable arms and lumbar support that moves in height and depth; the M18 has an adjustable headrest. Both are rated for 150 kg and owners rate them the same on Amazon.ie, so choose by the adjustment you will actually use."),
        ("Which SIHOO chair is better for a small home office?", "Neither is small, so measure the space. If the chair goes under a desk with low arms, the M57's 3D arms are easier to move out of the way; if you lean back and want head support, the M18's headrest is the feature to have."),
        ("Who sells these chairs on Amazon.ie?", "When we last checked, both were sold by SIHOO's own store on Amazon.ie. Delivery dates and returns terms are shown on each product page for your Eircode."),
     ]},
    {"cat": "dehumidifiers", "slug": "meaco-arete-one-10l-vs-pro-breeze-20l-ireland", "a": "deh-001", "b": "deh-002",
     "guide": "best-dehumidifiers-ireland",
     "title": "Meaco Arete One 10L vs Pro Breeze 20L: Which? (Ireland)",
     "h1": "Meaco Arete One 10L vs Pro Breeze 20L OmniDry: which dehumidifier?",
     "crumb": "Meaco Arete One 10L vs Pro Breeze 20L",
     "desc": "Meaco Arete One 10L vs Pro Breeze 20L OmniDry for Irish homes: extraction, noise, HEPA filter, running cost per hour at Irish rates and prices.",
     "lead": "These are the top two dehumidifiers in our guides and they solve different problems. The Meaco Arete One 10L is the quieter machine, rated at 151 W, with an H13 HEPA filter built in; the Pro Breeze 20L OmniDry removes twice as much water a day and has a drain hose for continuous running, but no HEPA filter.",
     "pick_a": ["It will run in a bedroom or living room and noise matters", "You also want air cleaning (H13 HEPA) for dust, pollen or spores", "The damp is in one or two rooms rather than the whole house"],
     "pick_b": ["The whole house is damp, or you dry laundry indoors every week", "You want to run it continuously into a drain", "Extraction per day matters more than a HEPA filter"],
     "faqs": [
        ("Is 10 litres a day enough for an Irish house?", "For one or two damp rooms, usually yes. For a whole house, persistent condensation or drying a family's washing indoors, a 20-litre machine such as the Pro Breeze clears the air faster."),
        ("Which costs less to run?", "The Meaco is rated at 151 W, and its running cost per hour at Irish rates is in the table above. The rated power of the Pro Breeze is not in the specifications we hold, so we do not estimate its cost; check the wattage on its Amazon.ie page and multiply by your unit rate."),
        ("Do both work in a cold room?", "Both are compressor dehumidifiers, which lose output in cold, unheated rooms (below about 15°C). In a cold garage or shed, a desiccant model suits better."),
     ]},
    {"cat": "electric-heaters", "slug": "dreo-1500w-vs-russell-hobbs-tower-heater-ireland", "a": "eht-001", "b": "eht-004",
     "guide": "best-electric-heaters-ireland",
     "title": "Dreo 1500W vs Russell Hobbs Tower Heater (Ireland 2026)",
     "h1": "Dreo 1500W ceramic heater vs Russell Hobbs 1500W tower heater",
     "crumb": "Dreo 1500W vs Russell Hobbs tower",
     "desc": "Dreo 1500W ceramic heater vs Russell Hobbs 1500W oscillating tower: thermostat, oscillation, safety, running cost per hour in Ireland and prices.",
     "lead": "Both are 1,500 W portable electric heaters, so at full power they cost exactly the same per hour on Irish electricity. The Dreo is a ceramic heater with an accurate digital thermostat and tip-over and overheat protection; the Russell Hobbs is an oscillating tower that spreads warm air across a room and has tip-over protection.",
     "pick_a": ["You want a digital thermostat that holds a set temperature", "It is for a bedroom or home office where quiet matters", "You want overheat as well as tip-over protection listed"],
     "pick_b": ["You want warm air swept across a wider room (oscillation)", "You prefer a tall tower that sits on the floor", "You want the lower price of the two"],
     "faqs": [
        ("Which costs less to run, the Dreo or the Russell Hobbs?", "Neither: both are rated at 1,500 W, so at full power each costs the same per hour at Irish electricity prices (shown in the table above). A thermostat that cycles the heater off once the room is warm is what lowers the real bill."),
        ("Is a 1,500 W heater enough for a bedroom?", "For a typical Irish bedroom, yes. For a large or draughty living room, look at a 2 kW oil-filled radiator or panel heater in our heater guides."),
        ("Are these heaters safe to leave on?", "Both have tip-over protection, and the Dreo also lists overheat protection. No portable heater should be left running unattended or overnight near bedding or curtains."),
     ]},
]
VS_BY_GUIDE = {}
for _v in VS_PAGES:
    VS_BY_GUIDE.setdefault((_v["cat"], _v["guide"]), []).append(_v)

HEATER_TOPICS = [
    {"slug": "oil-filled-radiator-vs-panel-heater-vs-fan-heater-ireland", "kind": "types",
     "title": "Oil vs Panel vs Fan Heater: Cheapest to Run in Ireland?",
     "h1": "Oil-filled radiator vs panel heater vs fan heater: which is cheapest to run in Ireland?",
     "desc": "Oil-filled radiator, panel heater or fan heater? Cost per hour at Irish electricity "
             "rates, how fast each heats, where it fits and how safe it is.",
     "crumb": "Oil vs panel vs fan heater",
     "hub_text": "Oil-filled radiator vs panel heater vs fan heater: which is cheapest to run?"},
    {"slug": "cheapest-way-to-heat-a-bedroom-ireland", "kind": "bedroom",
     "title": "Cheapest Way to Heat a Bedroom in Ireland (2026)",
     "h1": "The cheapest way to heat a bedroom in Ireland",
     "desc": "What heating a bedroom costs per hour at Irish electricity rates, how big a heater "
             "you need, and when an electric blanket beats a heater.",
     "crumb": "Heating a bedroom",
     "hub_text": "The cheapest way to heat a bedroom in Ireland"},
    {"slug": "safest-electric-heaters-children-pets-ireland", "kind": "safety",
     "title": "Safest Electric Heaters for Children and Pets (Ireland)",
     "h1": "The safest electric heaters for homes with children and pets in Ireland",
     "desc": "Which electric heaters list tip-over and overheat cut-outs, thermostats, a child "
             "mode or a bathroom IP rating, with prices and running costs at Irish rates.",
     "crumb": "Heater safety: children and pets",
     "hub_text": "The safest electric heaters for homes with children and pets"},
    {"slug": "cheapest-way-to-heat-a-home-office-ireland", "kind": "office",
     "title": "Cheapest Way to Heat a Home Office in Ireland",
     "h1": "The cheapest way to heat a home office in Ireland",
     "desc": "What a heater costs for a working day at Irish electricity rates, how big it needs "
             "to be for a box room, and the Remote Working Relief you can claim.",
     "crumb": "Heating a home office",
     "hub_text": "The cheapest way to heat a home office in Ireland"},
]
# ---------------------------------------------------------------- secar roupa dentro de casa (17/12/2026)
# Backlog de janeiro adiantado (GA4: o guia de desumidificador para roupa e o que mais converte por
# visita). Consumo de secadora: Comissao Europeia (pagina tumble dryers), por ciclo. Watts dos
# desumidificadores: os cards do guia. O airer de 230 W e um exemplo declarado, nao um produto.
DRYING = {"cat": "dehumidifiers", "slug": "cheapest-way-to-dry-clothes-indoors-ireland",
          "title": "Cheapest Way to Dry Clothes Indoors in Ireland (2026)",
          "h1": "The cheapest way to dry clothes indoors in Ireland",
          "desc": "Dehumidifier, heated airer or tumble dryer? Cost per load at Irish electricity rates, which "
                  "one keeps the damp out of the house, and how to set the room up.",
          "crumb": "Drying clothes indoors",
          "hub_text": "The cheapest way to dry clothes indoors: cost per load compared"}
DRYER_OLD_KWH, DRYER_HP_KWH = 2.7, 1.0   # kWh por ciclo, vented/resistencia vs bomba de calor (CE, dados de 2020)
DRYER_SRC = "https://energy-efficient-products.ec.europa.eu/product-list/tumble-dryers_en"
DRY_HOURS, AIRER_W = 8, 230              # suposicoes declaradas na pagina
MOULD = {"cat": "dehumidifiers", "slug": "how-to-stop-condensation-and-mould-ireland",
         "title": "How to Stop Condensation and Mould in an Irish Home (2026)",
         "h1": "How to stop condensation and mould in an Irish home",
         "desc": "Why winter condensation turns into mould, what SEAI says helps, and what a dehumidifier costs to "
                 "run a month at Irish electricity rates.",
         "crumb": "Condensation and mould",
         "hub_text": "How to stop condensation and mould: steps and running costs"}
MOULD_SRC = "https://seai.ie/documents/Energy_Efficiency_in_Traditional_Buildings.pdf"
MOULD_HOURS, MOULD_DAYS = 8, 30          # suposicoes declaradas na pagina


# ---- 06/11/2026: seguranca (criancas e animais), home office e resposta direta das 5 guias.
# REGRA: recurso de seguranca so aparece se estiver nas specs ou nos pros do produto (o que a
# ficha do fabricante/anuncio confirma). O veredito NAO conta: ele as vezes diz "confira o IP".
def _heater_safety(p):
    sp = p.get("specs") or {}
    blob = (" ".join(f"{k} {v}" for k, v in sp.items()) + " " + " ".join(p.get("pros") or [])).lower()
    f = {}
    f["tip"] = bool(re.search(r"tip[- ]?over", blob))
    f["overheat"] = "overheat" in blob
    f["thermostat"] = "thermostat" in blob
    f["child"] = bool(re.search(r"child[- ]?safety", blob))
    ip = re.search(r"\bip(\d{2})\b", blob + " " + p["name"].lower())
    f["ip"] = f"IP{ip.group(1)}" if ip else ""
    f["window"] = "open-window" in blob
    f["timer"] = "timer" in blob
    f["wall"] = "wall" in str(sp.get("Mount", "")).lower()
    f["cool"] = bool(re.search(r"cool[- ]to[- ]the[- ]touch|cool[- ]touch", blob))
    return f

def _safety_score(m):
    f = _heater_safety(m["p"])
    core = f["tip"] + f["overheat"] + f["thermostat"]
    extra = f["child"] + bool(f["ip"]) + f["window"] + f["wall"]
    return (core, extra, m["p"]["rating"])

def _safety_extras_txt(f):
    out = []
    if f["child"]:
        out.append("child-safety mode that lowers the surface temperature")
    if f["ip"]:
        out.append(f"{f['ip']} splash-proof rating")
    if f["window"]:
        out.append("open-window detection")
    if f["wall"]:
        out.append("wall-mountable")
    if f["timer"]:
        out.append("timer")
    return out

def _heater_safety_body(ms, cat, ref):
    rows_m = [m for m in ms if any(_heater_safety(m["p"])[k] for k in ("tip", "overheat", "child", "ip", "window"))]
    assert len(rows_m) >= 4, "poucos aquecedores com recurso de seguranca listado"
    instock = [m for m in rows_m if not stock_state(m["p"])]
    top = max(instock or rows_m, key=_safety_score)
    tf = _heater_safety(top["p"])
    core_txt = [t for k, t in (("tip", "a tip-over cut-out"), ("overheat", "overheat protection"),
                               ("thermostat", "a thermostat")) if tf[k]]
    assert len(core_txt) >= 2
    child = [m for m in rows_m if _heater_safety(m["p"])["child"]]
    ipm = [m for m in rows_m if _heater_safety(m["p"])["ip"]]
    n_tip = sum(1 for m in ms if _heater_safety(m["p"])["tip"])
    n_cool = sum(1 for m in ms if _heater_safety(m["p"])["cool"])
    def _join(xs):
        return xs[0] if len(xs) == 1 else ", ".join(xs[:-1]) + " and " + xs[-1]
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> With children or '
          f'pets in the house, choose a heater that switches itself off if it is knocked over or '
          f'overheats, has a thermostat, and sits where it cannot be pulled or touched. Of the '
          f'{len(ms)} heaters in our guides, the {esc(top["p"]["name"])} (about €{top["price"]:g}) lists '
          f'{_join(core_txt)}, and costs {rc_eur(top["w"] / 1000 * KWH_RATE)} an hour at full power. '
          + (f'The {esc(child[0]["p"]["name"])} adds a child-safety mode that lowers its surface '
             f'temperature. ' if child else "")
          + (f'For a bathroom, only use an IP-rated heater such as the {esc(ipm[0]["p"]["name"])}'
             + ("" if _heater_safety(ipm[0]["p"])["ip"] in ipm[0]["p"]["name"] else f' ({_heater_safety(ipm[0]["p"])["ip"]})') + '.' if ipm else "") + '</p>')
    yes = "✓"
    rows = ""
    for m in sorted(rows_m, key=_safety_score, reverse=True):
        f = _heater_safety(m["p"])
        ex = _safety_extras_txt(f)
        rows += (f"<tr><td><b>{_hlink(m)}</b><br><small>{HEATER_TYPE_LABEL[m['t']]}</small></td>"
                 f"<td>{_kw(m['w'])}</td>"
                 f"<td>{yes if f['tip'] else 'not listed'}</td><td>{yes if f['overheat'] else 'not listed'}</td>"
                 f"<td>{yes if f['thermostat'] else 'not listed'}</td>"
                 f"<td>{esc(', '.join(ex)) if ex else '—'}</td>"
                 f"<td>{'€' + format(m['price'], 'g') if m['price'] else '—'}</td></tr>")
    tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Heater</th><th>Power</th>'
           '<th>Tip-over cut-out</th><th>Overheat protection</th><th>Thermostat</th><th>Other safety features</th>'
           f'<th>Price in our guides</th></tr>{rows}</table></div>')
    wall = [m for m in ms if _heater_safety(m["p"])["wall"]]
    wall_txt = (" Wall-mountable models in our guides: " + ", ".join(_hlink(m) for m in wall) + "."
                if wall else "")
    cool_txt = ("None of the heaters in our guides lists a cool-to-the-touch casing in its specifications, "
                "so assume every one of them gets hot." if n_cool == 0 else
                f"{n_cool} of the heaters in our guides list a cool-to-the-touch casing.")
    faqs = [
        {"q": "What is the safest type of electric heater for children?",
         "a": ("No type is safe to leave where a child can touch it: oil-filled radiators and panel heaters "
               "get hot on the surface and fan heaters have a hot grille and blow hot air. The safer choice is "
               "a heater with a tip-over cut-out, overheat protection and a thermostat, placed out of reach or "
               "fixed to the wall, and switched off when nobody is in the room.")},
        {"q": "Are oil-filled radiators safe around pets?",
         "a": ("They have no exposed element and no fan, and a model with a tip-over cut-out switches off if a "
               "dog knocks it over. The fins still get hot, so keep pets from sleeping against them and never "
               "dry blankets or bedding on them.")},
        {"q": "What does tip-over protection do?",
         "a": (f"A switch in the base cuts the power if the heater is knocked over. It matters most on a "
               f"heater that stands on the floor where children or pets play. {n_tip} of the {len(ms)} heaters "
               f"in our guides list it in their specifications; for the rest, check the listing before buying.")},
        {"q": "Can I use a normal heater in a bathroom?",
         "a": ("No. In a bathroom use only a heater made for it, with an IP rating such as IP24 against "
               "splashes, installed where it cannot be reached from the bath or shower. A portable fan heater "
               "plugged in near water is dangerous.")},
    ]
    body = f"""
{qa}
<p class="intro">Every electric heater gets hot, so no heater is child-proof or pet-proof on its
own. What separates the safer ones is what happens when something goes wrong: a dog knocks it over,
a toddler drapes a blanket on it, it is left on in an empty room. Below are the safety features each
heater in our guides lists, then where to put it and what to avoid.</p>
<h2>Safety features, heater by heater</h2>
<p>A tick means the feature is in the manufacturer’s specifications or the listing as we recorded
them. “Not listed” does not mean the heater lacks it, only that we could not confirm it, so check
the listing before you buy.</p>
{tbl}
<p class="sources"><strong>Where these come from:</strong> manufacturer specifications and
Amazon.ie listings for each model, as recorded in our buying guides. Running costs are rated power
&times; {_e2(KWH_RATE)} per kWh (day rate, cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a>, July 2026).</p>
<h2>The four features that matter</h2>
<ol class="method">
<li><strong>Tip-over cut-out.</strong> Switches the heater off if it falls. Essential on any heater
that stands on the floor where children or pets move about.</li>
<li><strong>Overheat protection.</strong> Cuts the power if the heater gets too hot, for example
because something has been thrown over it.</li>
<li><strong>Thermostat.</strong> Switches the heating off once the room is warm instead of
running flat out for hours, which is safer when nobody is watching it and costs less.</li>
<li><strong>Surface temperature.</strong> {cool_txt}{(" The " + _hlink(child[0]) + " has a child-safety mode that lowers its surface temperature.") if child else ""}</li>
</ol>
<h2>Where to put a heater in a home with children or pets</h2>
<ul>
<li>Out of reach, or fixed to the wall.{wall_txt}</li>
<li>Well clear of curtains, bedding, sofas, clothes and pet beds, and never covered.</li>
<li>Plugged straight into a wall socket, not an extension lead, with the cable where it cannot be
pulled or chewed.</li>
<li>Off when you leave the room; a timer helps if you forget.</li>
<li>In a bathroom, only an IP-rated heater{(", like the " + _hlink(ipm[0])) if ipm else ""}.</li>
</ul>
<h2>Which type suits a family home</h2>
<p>For long, steady heating, an <strong>oil-filled radiator</strong> or a <strong>panel
heater</strong> on a thermostat is the usual choice: no fan, no exposed element, and a panel can go
on the wall. A <strong>fan or ceramic heater</strong> heats fastest but is best for short,
supervised use. Running costs per type are compared in <a href="{HEATER_TOPICS[0]['slug']}.html">oil-filled
radiator vs panel heater vs fan heater</a>.</p>
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>Which heater to buy</h2>{_heater_guides_html(cat)}</div>
"""
    return body, faqs

OFFICE_H = 8       # horas de um dia de trabalho — suposicao declarada na pagina
OFFICE_DAYS = 5    # dias por semana — idem
OFFICE_ROOM = 9    # m2 do exemplo (um "box room"); so entrada de exemplo, nao estatistica

def _heater_office_body(ms, cat, ref):
    wpm2 = {k: v for k, _lbl, v in CALC_INSUL}
    need = OFFICE_ROOM * wpm2["average"]
    fit = next((m for m in ms if m["w"] >= need), None)
    assert fit, "nenhum aquecedor cobre o escritorio padrao"
    hr = fit["w"] / 1000 * KWH_RATE
    day_flat = hr * OFFICE_H
    day_stat = day_flat * HEATER_LOAD
    opts = [m for m in ms if m["w"] <= 1000]
    big = next((m for m in ms if m["w"] == 1500 and _heater_safety(m["p"])["thermostat"]), None)
    if big:
        opts.append(big)
    # 07/11/2026: com Warmlite 650W e MYLEK 1kW fora de estoque sobrou 1 modelo de ate 1 kW;
    # completa a tabela com os proximos menores modelos (ms ja vem do menor ao maior watt).
    for m in ms:
        if len(opts) >= 3:
            break
        if m not in opts:
            opts.append(m)
    opts.sort(key=lambda m: m["w"])
    assert len(opts) >= 3
    rows = ""
    for m in opts:
        h = m["w"] / 1000 * KWH_RATE
        rows += (f"<tr><td><b>{_hlink(m)}</b><br><small>{HEATER_TYPE_LABEL[m['t']]}</small></td>"
                 f"<td>{_kw(m['w'])}</td><td>{rc_eur(h)}</td><td>{_e2(h * OFFICE_H)}</td>"
                 f"<td>{_e2(h * OFFICE_H * HEATER_LOAD)}</td><td>{_e2(h * OFFICE_H * HEATER_LOAD * OFFICE_DAYS)}</td></tr>")
    tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Heater</th><th>Power</th><th>Per hour</th>'
           f'<th>{OFFICE_H}-hour day, flat out</th><th>{OFFICE_H}-hour day on a thermostat ({HEATER_LOAD:.0%})</th>'
           f'<th>{OFFICE_DAYS}-day week on a thermostat</th></tr>{rows}</table></div>')
    srows = ""
    for rm in (6, 9, 12):
        cells = ""
        for _k, _lbl, v in CALC_INSUL:
            n = rm * v
            f = next((m for m in ms if m["w"] >= n), None)
            cells += (f"<td>{n:g}&nbsp;W<br><small>{_kw(f['w'])} heater: {_e2(f['w'] / 1000 * KWH_RATE * OFFICE_H * HEATER_LOAD)}/day</small></td>"
                      if f else f"<td>{n:g}&nbsp;W</td>")
        srows += f"<tr><td><b>{rm}&nbsp;m²</b></td>{cells}</tr>"
    size_tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Office</th>'
                + "".join(f"<th>{esc(lbl)}</th>" for _k, lbl, _v in CALC_INSUL)
                + f"</tr>{srows}</table></div>")
    rev = ('<a href="https://www.revenue.ie/en/jobs-and-pensions/eworking/what-costs-can-you-claim-for.aspx" '
           'rel="nofollow noopener" target="_blank">Revenue</a>')
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> Heat the room you work '
          f'in, not the house, with a small heater on a thermostat. A {OFFICE_ROOM}&nbsp;m² box room in an '
          f'averagely insulated house needs about {need:g}&nbsp;W, so a {_kw(fit["w"])} heater such as the '
          f'{esc(fit["p"]["name"])} costs at most {rc_eur(hr)} an hour at the day rate of {_e2(KWH_RATE)}/kWh: '
          f'{_e2(day_flat)} for an {OFFICE_H}-hour working day flat out, or about {_e2(day_stat)} if the '
          f'thermostat keeps it at full power {HEATER_LOAD:.0%} of the time. Remote Working Relief lets you '
          f'claim 30% of your electricity and heating costs, apportioned by the days you work from home.</p>')
    faqs = [
        {"q": "How much does it cost to heat a home office for a day?",
         "a": (f"A {_kw(fit['w'])} heater costs {rc_eur(hr)} an hour at {_e2(KWH_RATE)}/kWh, so an {OFFICE_H}-hour "
               f"working day costs at most {_e2(day_flat)}, and about {_e2(day_stat)} if a thermostat keeps it at "
               f"full power {HEATER_LOAD:.0%} of the time. A 2 kW heater left on flat out all day costs "
               f"{_e2(2 * KWH_RATE * OFFICE_H)}.")},
        {"q": "Can I claim tax relief on heating when working from home in Ireland?",
         "a": ("Yes. Revenue's Remote Working Relief lets you attribute 30% of the cost of electricity, heating "
               "and broadband to remote working, apportioned by the number of days you worked from home in "
               "the year. Any remote working allowance your employer pays you is deducted first.")},
        {"q": "What size heater do I need for a home office?",
         "a": (f"Roughly {wpm2['average']} W per square metre in an averagely insulated house, {wpm2['poor']} W "
               f"in a draughty one and {wpm2['good']} W in a well-insulated one. A {OFFICE_ROOM} m² box room "
               f"needs about {OFFICE_ROOM * wpm2['good']:g}–{OFFICE_ROOM * wpm2['poor']:g} W.")},
        {"q": "Is a fan heater or an oil radiator better for a home office?",
         "a": ("For a full working day, an oil-filled radiator or a panel heater on a thermostat: it is quiet "
               "on video calls and gives steady heat. A fan heater warms the room fastest in the morning but "
               "makes noise, so it suits a short blast before you sit down.")},
    ]
    body = f"""
{qa}
<p class="intro">Working from home in an Irish winter usually means one cold box room and the
choice between heating the whole house all day or heating just that room. Heating one room with a
small electric heater is almost always cheaper. Below is what it costs per hour, per working day and
per week at Irish electricity prices, how big a heater the room needs, and the tax relief you can
claim back.</p>
<h2>What a working day costs</h2>
<p>All figures use the day rate of {_e2(KWH_RATE)}/kWh, since office hours fall in the day. The
thermostat columns assume the heater runs at full power {HEATER_LOAD:.0%} of the time, the same
assumption our <a href="../{CALC_SLUG}">running cost calculator</a> uses; a well-insulated room
needs less, a draughty one more.</p>
{tbl}
<p class="sources"><strong>How the cost is worked out:</strong> rated power in kW &times;
{_e2(KWH_RATE)} per kWh &times; hours, cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a>, July 2026. Power figures are the manufacturers’
published ratings.</p>
<h2>How big a heater does a home office need?</h2>
<p>Watts per square metre of floor, depending on how well the house holds heat. Under each figure
is the smallest heater in our guides that covers it and what it costs for an {OFFICE_H}-hour day
on a thermostat.</p>
{size_tbl}
<h2>Claim some of it back: Remote Working Relief</h2>
<p>If you work from home, {rev} lets you attribute 30% of the cost of electricity, heating and
broadband to remote working, apportioned by the number of days you worked from home in the year.
Weekends, public holidays and annual leave do not count. If your employer pays you a remote working
allowance, that is deducted first; you can claim the relief if your employer pays less than €3.20
a day. The relief is given at your highest rate of tax, so keep your electricity bills.</p>
<h2>Four habits that cut the cost</h2>
<ol class="method">
<li><strong>Close the door.</strong> A small heater only keeps up with a small space.</li>
<li><strong>Let the thermostat work.</strong> Warm the room before you sit down, then let the
thermostat hold it instead of running flat out.</li>
<li><strong>Use a timer.</strong> Have it switch on half an hour before you start and off at lunch
and at the end of the day.</li>
<li><strong>Heat yourself first.</strong> A low-wattage heater pointed at your desk does more for you
than a big one heating the far corner.</li>
</ol>
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>Which heater to buy</h2>{_heater_guides_html(cat)}</div>
"""
    return body, faqs

HEATER_GUIDE_JOB = {
    "best-electric-heaters-ireland": "For most Irish homes",
    "cheapest-electric-heaters-to-run-ireland": "For the lowest running cost",
    "best-oil-filled-radiators-ireland": "For steady all-evening heat",
    "best-panel-heaters-ireland": "For a slim heater you can fix to the wall",
    "best-bathroom-small-room-heaters-ireland": "For a bathroom",
}

def heater_guide_answer(page):
    """Resposta direta das 5 guias de aquecedor (06/11/2026): produto recomendado, motivo e
    preco, tudo tirado dos dados (nome, preco, specs, pros, nota). Nenhum numero digitado."""
    prods = page["products"]
    job = HEATER_GUIDE_JOB.get(page["slug"])
    if not prods or not job or stock_state(prods[0]):
        return None
    top = prods[0]
    w = _watts(top.get("specs") or {})
    t = _heater_type(top)
    if not w or not t:
        return None
    f = _heater_safety(top)
    feats = []
    if f["ip"]:
        feats.append(f"an {f['ip']} splash-proof rating")
    if f["tip"] and f["overheat"]:
        feats.append("tip-over and overheat cut-outs")
    elif f["tip"]:
        feats.append("a tip-over cut-out")
    elif f["overheat"]:
        feats.append("overheat protection")
    if f["thermostat"]:
        feats.append("a thermostat")
    ctl = str((top.get("specs") or {}).get("Control", ""))
    if "wifi" in ctl.lower().replace("-", ""):
        feats.append("Wi-Fi app control")
    if f["timer"] and len(feats) < 2:
        feats.append("a timer")
    feats = feats[:2]
    kind = HEATER_TYPE_LABEL[t].lower()
    if t == "fan" and "ceramic" in (str((top.get("specs") or {}).get("Type", "")) + top["name"]).lower():
        kind = "ceramic heater"
    elif t == "panel":
        kind = "panel heater" if "panel" in top["name"].lower() else "electric radiator"
    txt = f"{job}, our pick is the {top['name']} at about €{product_price(top)}. "
    if page["slug"].startswith("cheapest-"):
        txt += ("Every plug-in electric heater turns practically all the electricity it uses into heat, "
                "so the most energy-efficient choice is the lowest-wattage heater that still warms your space. ")
    txt += (f"It is a {_kw(w)} {kind}" + (f" with {' and '.join(feats)}" if feats else "")
            + f", rated {top['rating']}/5 by owners, and costs {rc_eur(w / 1000 * KWH_RATE)} an hour at "
            f"full power on Ireland's day rate of {_e2(KWH_RATE)}/kWh.")
    # alternativa mais barata so do MESMO tipo e porte (nada de termoventilador na pagina de
    # banheiro, nem 2 kW na pagina de menor custo de uso, nem mini de 650 W na de oleo 2 kW)
    hi = w if page["slug"].startswith("cheapest-") else 1.5 * w
    alt = [p for p in prods[1:] if not stock_state(p) and product_price(p) < product_price(top)
           and _heater_type(p) == t and _watts(p.get("specs") or {})
           and 0.6 * w <= _watts(p.get("specs") or {}) <= hi
           and (not f["ip"] or _heater_safety(p)["ip"])]
    if alt:
        c = min(alt, key=lambda p: product_price(p))
        txt += (f" On a tighter budget, the {c['name']} costs about €{product_price(c)} "
                f"({_kw(_watts(c.get('specs') or {}))}).")
    html_out = f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> {esc(txt)}</p>'
    return html_out, txt



# Artigos de regulamentacao (semana 5 da fila, 19/09/2026). Um por categoria, no maximo.
# Por que existem separados de RC_ARTICLES: a fonte nao e o nosso proprio dado de produto,
# e o texto da lei. Logo a regra de honestidade e outra — cada numero tem de vir de uma
# fonte primaria nomeada e datada, e o que foi so anunciado fica separado do que esta em
# vigor. Motivo direto desta pagina: em 04/09/2026 capacete e alta-visibilidade passaram a
# ser obrigatorios (S.I. 455/2026) e o site continuava dizendo que nao estavam em vigor.
LAW_ARTICLES = {
    "electric-scooters": {
        "slug": "e-scooter-law-ireland-2026",
        "title": "E-Scooter Law in Ireland 2026: The Rules That Apply",
        "h1": "E-scooter law in Ireland 2026",
        "desc": "Helmets and high-vis became compulsory on 4 September 2026. The full Irish "
                "e-scooter rules \u2014 20 km/h, 400 W, 25 kg \u2014 with the statute cited for each.",
        "crumb": "E-scooter law",
        "hub_text": "E-scooter law in Ireland 2026: the rules that apply",
        "checked": "19 September 2026",
    },
}

AFF_TAG = "elevaonline-21"   # Amazon Associates StoreID
def amazon_search_url(p):
    q = re.sub(r"[^A-Za-z0-9 ]", "", p["name"]).replace(" ", "+")
    # mesmo sem o link exato do produto, mantém a tag -> clique monetizado (seta o cookie de afiliado)
    return f"https://www.amazon.ie/s?k={q}&tag={AFF_TAG}"

# Auditoria de links de 28/09/2026 (fetch de cada /dp/ no amazon.ie): estes ASINs deram 404
# ou "Currently unavailable". Link morto = clique perdido e venda perdida sem aviso. Enquanto
# nao houver substituto escolhido, caem para a busca pelo nome (com tag: o clique continua
# monetizado). Remover daqui quando o produto voltar ou for trocado. Refazer a auditoria mensal.
DEAD_ASINS = {"B09ZL5Z8WQ", "B0H24Z4NPD", "B07VTMQLY1", "B0CLLLY2Q8", "B0D6BYW8HK"}

def _base_product_url(p):
    """URL do produto EXATO que o guia analisa, sem olhar estoque nem DEAD_ASINS.
    E dela que sai o ASIN consultado na API (manifest) — assim um produto que esgotou
    continua sendo consultado e volta sozinho ao site quando o estoque voltar."""
    info = LINKS.get(p["id"], {})
    if info.get("link"):
        return info["link"], True
    asin = (p.get("asin") or "").strip().upper()
    if re.fullmatch(r"[A-Z0-9]{10}", asin):
        return f"https://www.amazon.ie/dp/{asin}?tag={AFF_TAG}", True
    return amazon_search_url(p), False

def _static_product_url(p):
    """Comportamento SEM dados da API (build local / build-sombra): DEAD_ASINS -> busca."""
    info = LINKS.get(p["id"], {})
    _m = re.search(r"/dp/([A-Z0-9]{10})", info.get("link") or "")
    if (_m and _m.group(1) in DEAD_ASINS) or (p.get("asin") or "").strip().upper() in DEAD_ASINS:
        return amazon_search_url(p), False
    if info.get("link"):
        return info["link"], True
    # fallback 1: usa o ASIN do proprio JSON de dados (evita link de busca quando o
    # produto tem ASIN conhecido mas ficou de fora do xlsx/extra_links.json)
    asin = (p.get("asin") or "").strip().upper()
    if re.fullmatch(r"[A-Z0-9]{10}", asin):
        return f"https://www.amazon.ie/dp/{asin}?tag={AFF_TAG}", True
    # fallback 2: busca com tag (clique ainda monetizado)
    return amazon_search_url(p), False

# ---------------------------------------------------------------- Creators API (dados vivos)
# amazon_live.json e gravado pelo amazon_sync.py. Regra da Amazon: dado da API (imagem,
# preco) so pode ser usado com ate 24h. Arquivo ausente, velho ou com erro -> LIVE fica vazio
# e o site sai exatamente como antes (sem imagem, preco "typical").
LIVE_FILE = os.path.join(BASE, "amazon_live.json")
LIVE_MAX_AGE_H = 24
LIVE, LIVE_AT = {}, None
try:
    if os.path.exists(LIVE_FILE) and not os.environ.get("PICKIRELAND_NO_LIVE"):
        _lv = json.load(open(LIVE_FILE, encoding="utf-8"))
        _at = datetime.datetime.fromisoformat(_lv["fetched_at"])
        _age = (datetime.datetime.now(datetime.timezone.utc) - _at).total_seconds() / 3600
        if 0 <= _age <= LIVE_MAX_AGE_H:
            LIVE, LIVE_AT = _lv.get("items") or {}, _at
        else:
            print(f"! amazon_live.json tem {_age:.0f}h (limite {LIVE_MAX_AGE_H}h): IGNORADO, site sai sem dados da API")
except Exception as _e:
    print("! amazon_live.json ilegivel, ignorado:", _e)
# dateModified NAO pode andar por causa de preco/imagem da API (mudam todo dia; nao e mudanca
# editorial). Com dados vivos, as datas sao calculadas por um build-sombra SEM dados vivos
# (numa copia temporaria do docs/) e este build so as le. Resultado: as datas sao identicas
# as de um build sem API, e o site publicado recebe imagem e preco atuais.
DATES_READONLY = False
if LIVE:
    import subprocess, tempfile, shutil, sys as _sys
    _tmp = tempfile.mkdtemp(prefix="pi_shadow_")
    try:
        _sh_out = os.path.join(_tmp, "docs")
        if os.path.isdir(OUT):
            shutil.copytree(OUT, _sh_out)
        _r = subprocess.run([_sys.executable, os.path.abspath(__file__)], cwd=BASE,
                            env=dict(os.environ, PICKIRELAND_NO_LIVE="1", PICKIRELAND_OUT=_sh_out),
                            capture_output=True, text=True)
        if _r.returncode != 0:
            print(_r.stdout[-2000:], _r.stderr[-2000:])
            raise SystemExit("! build-sombra (datas sem API) falhou — abortando para nao publicar datas erradas")
        for _l in _r.stdout.splitlines():
            if _l.startswith("page dates:"):
                print("datas (build-sombra sem API) ->", _l)
        DATES_READONLY = True
    finally:
        shutil.rmtree(_tmp, ignore_errors=True)
LIVE_AT_TXT = (f"{LIVE_AT.day} " + LIVE_AT.strftime("%B %Y, %H:%M UTC")) if LIVE_AT else ""
AMAZON_PRICE_DISCLAIMER = ("Product prices and availability are accurate as of the date/time indicated and are "
                           "subject to change. Any price and availability information displayed on Amazon.ie at "
                           "the time of purchase will apply to the purchase of this product.")

def product_asin(p):
    """ASIN do produto exato analisado (resolucao base); None se nao ha ASIN."""
    url, _ = _base_product_url(p)
    m = re.search(r"/dp/([A-Z0-9]{10})", url or "")
    return m.group(1) if m else None

def live_info(p):
    a = product_asin(p)
    return LIVE.get(a, {}) if a else {}

def product_price(p):
    _lp = live_info(p).get("price")
    if _lp is not None:
        return int(round(_lp))
    # 07/11/2026: sem API, o preco exibido e o do JSON (p["price"]), o mesmo que os textos usam.
    # Antes vinha da coluna price_eur do xlsx, que nunca foi atualizada nas trocas: 43 cards
    # mostravam o preco do produto ANTIGO (ex.: Philips 5500 a €521, preco do Magnifica Evo).
    return p["price"]

def product_image(p):
    return live_info(p).get("image") or LINKS.get(p["id"], {}).get("image", "")

# ---------------------------------------------------------------- estoque automatico (09/10/2026)
# Por que existe: os produtos mais clicados estavam "Currently unavailable" na Amazon e o site
# seguia mandando o leitor para la, com preco "tipico" e schema InStock. Agora, a cada execucao
# do robo (amazon_sync.py, 2x/dia):
#   - indisponivel + variante compravel no mesmo anuncio -> botao vai para a variante, com aviso
#   - indisponivel sem variante -> aviso + botao "See alternatives" (busca com tag: o clique
#     continua valendo comissao por 24h sobre qualquer compra)
#   - o produto desce para o fim do guia e o "#1 pick" passa para o melhor disponivel
#   - schema Offer passa a dizer OutOfStock
# Tudo deriva de LIVE: sem dados da API (build local, build-sombra) nada disso existe, entao as
# datas das paginas NAO se movem por causa de estoque. Voltou o estoque -> volta tudo sozinho.
LIVE_REQUESTED = set()
try:
    if LIVE:
        LIVE_REQUESTED = set(_lv.get("requested") or [])
except NameError:
    pass
STOCK_ON = bool(LIVE and LIVE_REQUESTED)
# Guarda contra resposta anomala da API: se "metade do catalogo" sumir de uma vez, e defeito
# da consulta, nao realidade. Nesse caso o site ignora o estoque nesta execucao.
STOCK_GUARD = 0.35
# Indisponivel ha mais que isto (e sem variante) -> entra na fila de troca de produto.
# 48h = 4 execucoes seguidas do robo: filtra a falta de estoque de 1 dia, que e comum,
# sem deixar um produto morto parado no guia por uma semana.
REPLACE_AFTER_H = 48

def _asin_unavailable(a):
    if not STOCK_ON or not a or a not in LIVE_REQUESTED:
        return False
    v = LIVE.get(a)
    if not v:
        return True
    if "unavailable" in v:
        return bool(v["unavailable"])
    return v.get("price") is None or v.get("availability") in ("OUT_OF_STOCK", "UNAVAILABLE")

if STOCK_ON:
    _n_un = sum(1 for _a in LIVE_REQUESTED if _asin_unavailable(_a))
    if _n_un > STOCK_GUARD * len(LIVE_REQUESTED):
        print(f"! estoque: {_n_un}/{len(LIVE_REQUESTED)} indisponiveis (> {STOCK_GUARD:.0%}) — "
              "parece falha da API; estoque IGNORADO nesta execucao")
        STOCK_ON = False

def stock_state(p):
    """None (compravel / sem dado) | {"alt": {...}} | {"alt": None}"""
    a = product_asin(p)
    if not _asin_unavailable(a):
        return None
    alt = (LIVE.get(a) or {}).get("alt")
    return {"alt": alt if alt and alt.get("asin") else None,
            "since": (LIVE.get(a) or {}).get("oos_since")}

def product_url(p):
    """URL que o LEITOR recebe. Com dados da API, segue o estoque; sem eles, o comportamento
    estatico de sempre."""
    if STOCK_ON and product_asin(p) in LIVE_REQUESTED:
        st = stock_state(p)
        if st is None:
            return _base_product_url(p)
        if st["alt"]:
            return f"https://www.amazon.ie/dp/{st['alt']['asin']}?tag={AFF_TAG}", True
        return amazon_search_url(p), True     # busca com tag: clique monetizado
    return _static_product_url(p)

def esc(s): return html.escape(str(s), quote=True)

# ---------------------------------------------------------------- svg icons (lucide-style, 24x24)
ICONS = {
"electric-scooters": '<path d="M13 2 3 14h9l-1 8 10-12h-9l1-8z"/>',
"electric-bikes": '<circle cx="5.5" cy="17.5" r="3.5"/><circle cx="18.5" cy="17.5" r="3.5"/><path d="M15 6a1 1 0 1 0 0-2 1 1 0 0 0 0 2zm-3 11.5V14l-3-3 4-3 2 3h2"/>',
"dehumidifiers": '<path d="M12 22a7 7 0 0 0 7-7c0-2-1-3.9-3-5.5s-3.5-4-4-6.5c-.5 2.5-2 4.9-4 6.5C6 11.1 5 13 5 15a7 7 0 0 0 7 7z"/>',
"air-fryers": '<path d="M3 8h18v9a4 4 0 0 1-4 4H7a4 4 0 0 1-4-4z"/><path d="M7 4v2m5-2v2m5-2v2"/>',
"electric-heaters": '<path d="M8.5 14.5A2.5 2.5 0 0 0 11 12c0-1.38-.5-2-1-3-1.072-2.143-.224-4.054 2-6 .5 2.5 2 4.9 4 6.5 2 1.6 3 3.5 3 5.5a7 7 0 1 1-14 0c0-1.153.433-2.294 1-3a2.5 2.5 0 0 0 2.5 2.5z"/>',
"air-purifiers": '<path d="M17.7 7.7a2.5 2.5 0 1 1 1.8 4.3H2"/><path d="M9.6 4.6A2 2 0 1 1 11 8H2"/><path d="M12.6 19.4A2 2 0 1 0 14 16H2"/>',
"robot-vacuums": '<circle cx="12" cy="12" r="9"/><path d="M8 12h8m-4-4v.01"/>',
"robot-lawn-mowers": '<path d="M11 20A7 7 0 0 1 9.8 6.1C15.5 5 17 4.48 19 2c1 2 2 4.18 2 8 0 5.5-4.78 10-10 10z"/><path d="M2 21c0-3 1.85-5.36 5.08-6C9.5 14.52 12 13 13 12"/>',
"home-office": '<rect x="2" y="3" width="20" height="14" rx="2"/><path d="M8 21h8m-4-4v4"/>',
"electric-blankets": '<rect x="3" y="6" width="18" height="12" rx="2"/><path d="M7 10h10M7 14h6"/>',
"heated-airers": '<path d="M4 20V8m16 12V8M4 8h16M4 12h16M4 16h16"/><path d="M9 4c0 1 1 1 1 2m4-2c0 1 1 1 1 2"/>',
"coffee-machines": '<path d="M17 8h1a4 4 0 1 1 0 8h-1"/><path d="M3 8h14v9a4 4 0 0 1-4 4H7a4 4 0 0 1-4-4z"/><path d="M7 2v3m4-3v3m4-3v3"/>',
}
def icon(cat_key, size=24, cls="ic"):
    path = ICONS.get(cat_key, '<circle cx="12" cy="12" r="9"/>')
    return f'<svg class="{cls}" width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{path}</svg>'

CHECK = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 6 9 17l-5-5"/></svg>'
CROSS = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>'
STAR  = '<svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor" stroke="none" aria-hidden="true"><path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01z"/></svg>'
STAR_H = '<svg width="16" height="16" viewBox="0 0 24 24" aria-hidden="true"><defs><linearGradient id="hg"><stop offset="50%" stop-color="currentColor"/><stop offset="50%" stop-color="#D8DEE6"/></linearGradient></defs><path fill="url(#hg)" d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01z"/></svg>'
ARROW = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12h14m-6-6 6 6-6 6"/></svg>'
SHIELD = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></svg>'

# ---------------------------------------------------------------- css
# Fonte carregada por <link> no head, NAO por @import dentro do CSS inline.
# @import dentro de <style> serializa o download (o browser so descobre a fonte depois de
# parsear o CSS) e bloqueia o render -> penaliza LCP/FCP. Com o padrao
# media="print" + onload trocando para all, o CSS da fonte vira nao-bloqueante.
FONT_URL = ("https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:opsz,wght@12..96,600;12..96,700;12..96,800"
            "&family=Inter:wght@400;500;600;700&display=swap")
CSS = """
:root{--green:#0B5B40;--green-d:#073F2C;--green-l:#12805C;--green-t:#E9F4EE;--gold:#F0A41C;--gold-l:#FFC65C;--ink:#11202D;--mut:#54657A;--bg:#F7F8F6;--card:#fff;--line:#E4E9E4;--rad:18px;
--sh-sm:0 1px 3px rgba(13,27,42,.07);--sh-md:0 10px 30px -10px rgba(13,27,42,.16);--sh-lg:0 24px 60px -20px rgba(13,27,42,.25)}
*{margin:0;padding:0;box-sizing:border-box}
html{scroll-behavior:smooth}
body{font-family:'Inter',-apple-system,'Segoe UI',sans-serif;color:var(--ink);background:var(--bg);line-height:1.7;font-size:16.5px;-webkit-font-smoothing:antialiased}
h1,h2,h3,.logo,.price,.hero-stats b,.rank{font-family:'Bricolage Grotesque','Inter',sans-serif}
a{color:var(--green);text-decoration:none}
a:hover{text-decoration:underline}
a:focus-visible,button:focus-visible,summary:focus-visible{outline:3px solid var(--gold);outline-offset:2px;border-radius:4px}
.wrap{max-width:1140px;margin:0 auto;padding:0 22px}
.ic{flex:none}
::selection{background:var(--gold-l);color:var(--ink)}
/* Reveal animations REMOVIDAS em 2026-09-06.
   Por que: o JS adicionava .rv (opacity:0) a todo card, tabela e secao de guia e so devolvia a
   visibilidade quando o IntersectionObserver disparava. Medido ao vivo em 06/09: 72% da altura
   da pagina ficava em opacity:0 EM REPOUSO, depois do load completo — 13 de 14 elementos na
   pagina de bicicletas, 16 de 16 na de air fryers budget. Quem chega pelo ChatGPT para conferir
   um produto ve titulo, quick answer e espaco em branco, e sai: 2s de permanencia em bicicletas
   e 5s em air fryers contra 2min28s da mesma pagina de bicicletas vinda do organico (GA4, 90d).
   A classe fica definida como no-op para o caso de algum HTML antigo em cache ainda cita-la. */
.rv,.rv.vis{opacity:1;transform:none}
@media(prefers-reduced-motion:reduce){html{scroll-behavior:auto}*,*::before,*::after{animation:none!important;transition:none!important}}
/* header */
header{background:rgba(255,255,255,.85);backdrop-filter:blur(12px) saturate(1.4);border-bottom:1px solid var(--line);position:sticky;top:0;z-index:50}
.nav{display:flex;align-items:center;justify-content:space-between;height:68px;gap:16px}
.logo{font-size:1.45rem;font-weight:800;color:var(--ink);letter-spacing:-.6px;display:flex;align-items:center;gap:10px}
.logo:hover{text-decoration:none}
.logo .mark{width:36px;height:36px;border-radius:11px;background:linear-gradient(140deg,var(--green) 20%,var(--green-l));color:#fff;display:flex;align-items:center;justify-content:center;font-size:1.05rem;font-weight:800;box-shadow:0 4px 12px -4px rgba(11,91,64,.5)}
.logo span{color:var(--green)}
.nav-links{display:flex;gap:2px;flex-wrap:wrap}
.nav-links a{font-size:.86rem;font-weight:600;color:var(--mut);padding:8px 13px;border-radius:99px;transition:background .2s,color .2s}
.nav-links a:hover{color:var(--green);background:var(--green-t);text-decoration:none}
.nav-links a.extra{display:none}
.menu-btn{display:none;background:none;border:0;cursor:pointer;padding:9px;color:var(--ink);border-radius:10px}
.menu-btn:hover{background:var(--green-t)}
@media(max-width:880px){
.menu-btn{display:flex;align-items:center}
.nav-links{display:none;position:absolute;top:68px;left:0;right:0;background:#fff;border-bottom:1px solid var(--line);flex-direction:column;padding:8px 22px 14px;gap:0;box-shadow:var(--sh-md);max-height:calc(100vh - 72px);overflow-y:auto}
body.nav-open .nav-links{display:flex;animation:slideDown .25s ease}
@keyframes slideDown{from{opacity:0;transform:translateY(-8px)}to{opacity:1;transform:none}}
.nav-links a{display:block!important;width:100%;padding:13px 10px;font-size:1.02rem;border-bottom:1px solid var(--line);border-radius:0}
.nav-links a:last-child{border-bottom:none}}
.disclosure{background:linear-gradient(90deg,var(--green-t),#F2F7EE);font-size:.76rem;color:#3E5C50;padding:7px 0;text-align:center;letter-spacing:.1px}
.disclosure a{font-weight:700}
/* page head */
.crumbs{font-size:.78rem;color:var(--mut);margin:24px 0 4px;display:flex;gap:7px;flex-wrap:wrap;text-transform:uppercase;letter-spacing:.6px;font-weight:600}
.crumbs a{color:var(--mut)}
h1{font-size:2.6rem;line-height:1.08;letter-spacing:-1.2px;margin:12px 0 14px;font-weight:800}
.updated{display:flex;align-items:center;gap:9px;font-size:.83rem;color:var(--mut);margin-bottom:18px;flex-wrap:wrap}
.updated .dot{width:4px;height:4px;border-radius:50%;background:#C3CDC6}
.trust-chip{display:inline-flex;align-items:center;gap:6px;background:var(--green-t);color:var(--green-d);font-weight:700;font-size:.76rem;padding:4px 12px;border-radius:99px;border:1px solid #D2E6DA}
.intro{font-size:1.12rem;color:#3A4B5C;max-width:850px;margin-bottom:30px;line-height:1.75}
/* quick answer (AEO): resposta direta, autocontida, logo abaixo do H1 */
.quick-answer{background:linear-gradient(135deg,var(--green-t),#F4FAF6);border:1px solid #CFE4D8;border-left:5px solid var(--green);border-radius:0 14px 14px 0;padding:16px 22px;margin:0 0 26px;font-size:1.03rem;line-height:1.7;color:#22323F;max-width:850px}
.quick-answer strong{color:var(--green-d);font-weight:800}
/* citação de fonte primária (GEO/E-E-A-T) */
.rcfig{margin:0 0 26px;background:var(--card);border:1px solid var(--line);border-radius:var(--rad);box-shadow:var(--sh-sm);padding:16px 20px 14px;max-width:850px}
.rcfig .rcax{font-size:.74rem;text-transform:uppercase;letter-spacing:.7px;font-weight:700;color:var(--mut);margin:0 0 12px}
.rcbars{list-style:none;margin:0;padding:0;display:grid;gap:10px}
.rcbars li{display:grid;grid-template-columns:minmax(150px,34%) 1fr minmax(132px,auto);align-items:center;gap:10px}
.rcbars .rcn{font-size:.88rem;line-height:1.35;color:var(--ink)}
.rcbars .rcb{background:#EDF1EE;border-radius:5px;height:14px;overflow:hidden}
.rcbars .rcf{display:block;height:100%;background:var(--green-l);border-radius:5px}
.rcbars .rcf.rc-best{background:var(--green)}
.rcbars .rcv{font-size:.88rem;font-weight:800;color:var(--green-d);white-space:nowrap}
.rcbars .rcv i{font-style:normal;font-weight:500;color:var(--mut)}
.rcbars .rc-tag{display:block;font-size:.66rem;text-transform:uppercase;letter-spacing:.6px;font-weight:800;color:var(--green)}
.rcfig figcaption{font-size:.86rem;color:var(--mut);line-height:1.65;margin-top:14px;border-top:1px solid var(--line);padding-top:11px}
.rcfig figcaption a{color:var(--green-l)}
@media(max-width:640px){.rcbars li{grid-template-columns:1fr auto;gap:4px 10px}
.rcbars .rcn{grid-column:1/-1}
.rcbars .rc-tag{display:inline;margin-left:6px}}
.sources{font-size:.86rem;color:var(--mut);background:#F6F8F6;border:1px solid var(--line);border-radius:12px;padding:13px 18px;margin:18px 0 0;line-height:1.65}
.sources strong{color:var(--ink)}
.sources a{font-weight:600}
h2{font-size:1.7rem;margin:50px 0 18px;letter-spacing:-.7px;font-weight:800;position:relative;padding-left:16px}
h2::before{content:'';position:absolute;left:0;top:.32em;bottom:.22em;width:5px;border-radius:3px;background:linear-gradient(180deg,var(--gold),var(--green-l))}
h3{font-size:1.13rem;margin:20px 0 8px;font-weight:700}
/* toc */
.toc{background:linear-gradient(135deg,#fff, #FBFDFB);border:1px solid var(--line);border-radius:var(--rad);padding:22px 26px;margin-bottom:34px;box-shadow:var(--sh-sm)}
.toc b{display:flex;align-items:center;gap:9px;margin-bottom:12px;font-size:.98rem}
.toc ol{margin-left:22px;font-size:.95rem;counter-reset:n;list-style:none}
.toc li{margin:7px 0;counter-increment:n;position:relative;padding-left:8px}
.toc li::before{content:counter(n);position:absolute;left:-24px;top:2px;width:20px;height:20px;border-radius:50%;background:var(--green-t);color:var(--green-d);font-size:.7rem;font-weight:800;display:flex;align-items:center;justify-content:center}
.toc li i{color:var(--mut);font-style:normal;font-size:.84rem}
ol.method{max-width:850px;margin:0 0 22px;padding-left:22px;color:var(--ink);line-height:1.75}
ol.method li{margin:0 0 10px;font-size:.97rem}
ol.method strong{color:var(--green-d)}
/* table */
.tbl-scroll{overflow-x:auto;margin-bottom:8px;border-radius:var(--rad);box-shadow:var(--sh-sm);border:1px solid var(--line)}
table.cmp{width:100%;border-collapse:collapse;background:var(--card);font-size:.88rem;min-width:660px}
table.cmp th{background:linear-gradient(135deg,var(--green-d),var(--green));color:#fff;padding:13px 15px;text-align:left;font-size:.74rem;text-transform:uppercase;letter-spacing:.8px;font-weight:700;position:sticky;top:0}
table.cmp td{padding:13px 15px;border-top:1px solid var(--line);vertical-align:top}
table.cmp tr:first-child td{background:#FFFBEF}
table.cmp tr:nth-child(even):not(:first-child) td{background:#FAFCFA}
table.cmp tr:hover td{background:var(--green-t)}
/* product card */
.card{position:relative;background:var(--card);border:1px solid var(--line);border-radius:var(--rad);padding:30px 26px 24px;margin:24px 0;box-shadow:var(--sh-sm);transition:box-shadow .3s,border-color .3s;overflow:hidden}
.card::before{content:'';position:absolute;left:0;top:0;bottom:0;width:4px;background:linear-gradient(180deg,var(--green-l),transparent 70%)}
.card:hover{box-shadow:var(--sh-md);border-color:#CFE0D4}
.card.top-pick{border:2px solid var(--gold);box-shadow:0 16px 44px -16px rgba(240,164,28,.35)}
.card.top-pick::before{background:linear-gradient(180deg,var(--gold),var(--gold-l))}
.card.top-pick::after{content:'OUR #1 PICK';position:absolute;top:18px;right:-34px;transform:rotate(40deg);background:linear-gradient(90deg,var(--gold),var(--gold-l));color:#3A2700;font-size:.62rem;font-weight:800;letter-spacing:1px;padding:5px 40px}
.rank{position:absolute;top:0;left:0;width:46px;height:40px;border-radius:16px 0 16px 0;background:var(--ink);color:#fff;font-weight:800;font-size:1.05rem;display:flex;align-items:center;justify-content:center;box-shadow:var(--sh-sm)}
.card.top-pick .rank{background:linear-gradient(140deg,var(--gold),var(--gold-l));color:#3A2700}
.badge{display:inline-flex;align-items:center;gap:6px;background:linear-gradient(90deg,#FFF4DA,#FFEBC2);color:#8A5B00;font-size:.68rem;font-weight:800;text-transform:uppercase;letter-spacing:.7px;padding:5px 12px;border-radius:99px;margin-bottom:14px;border:1px solid #F5DEA8}
/* Cabecalho em 3 colunas: imagem | info | CTA.
   Antes o botao ficava depois de specs + pros/cons + verdict, o que a 100% de zoom
   empurrava o unico elemento que gera receita para fora da dobra. */
.card-head{display:grid;grid-template-columns:auto minmax(0,1fr) auto;gap:22px;align-items:center}
.card-info{min-width:0}
.card-cta{display:flex;flex-direction:column;align-items:stretch;gap:7px;width:264px}
.card-cta .btn{width:100%;justify-content:center;padding:14px 18px;font-size:.94rem;white-space:nowrap}
.card-cta .btn-sub{font-size:.7rem;color:var(--mut);text-align:center;margin:0;line-height:1.4}
.pimg{width:112px;height:112px;flex:none;border-radius:14px;border:1px solid var(--line);background:radial-gradient(circle at 30% 25%,#fff, #F2F6F2);display:flex;align-items:center;justify-content:center;overflow:hidden}
.pimg img{max-width:100%;max-height:100%;object-fit:contain;mix-blend-mode:multiply}
.pimg-btn{all:unset;box-sizing:border-box;position:relative;width:100%;height:100%;display:flex;align-items:center;justify-content:center;cursor:zoom-in;border-radius:13px}
.pimg-btn:focus-visible{outline:3px solid var(--gold);outline-offset:2px}
.pimg-n{position:absolute;right:5px;bottom:5px;background:rgba(17,32,45,.78);color:#fff;font-size:.62rem;font-weight:700;line-height:1;padding:4px 6px;border-radius:7px}
dialog.gal{margin:auto;border:0;padding:0;border-radius:20px;width:min(92vw,620px);max-height:92vh;background:#fff;color:var(--ink);box-shadow:0 30px 80px -20px rgba(7,63,44,.45)}
dialog.gal::backdrop{background:rgba(17,32,45,.72)}
.gal-top{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:14px 16px 0 20px}
.gal-top h2{font-size:1rem;line-height:1.35;margin:0;padding:0;border:0}
.gal-top h2::before,.gal-top h2::after{content:none;display:none}
.gal-x{all:unset;cursor:pointer;width:36px;height:36px;flex:none;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:1.5rem;color:var(--mut)}
.gal-x:hover,.gal-x:focus-visible{background:var(--green-t);color:var(--green)}
.gal-stage{position:relative;display:flex;align-items:center;justify-content:center;height:min(62vh,500px);padding:10px 56px}
.gal-stage img{max-width:100%;max-height:100%;object-fit:contain}
.gal-nav{all:unset;cursor:pointer;position:absolute;top:50%;transform:translateY(-50%);width:42px;height:42px;border-radius:50%;background:var(--green-t);color:var(--green);display:flex;align-items:center;justify-content:center;font-size:1.4rem;font-weight:700}
.gal-nav:hover,.gal-nav:focus-visible{background:var(--green);color:#fff}
.gal-prev{left:10px}.gal-next{right:10px}
.gal-thumbs{display:flex;gap:8px;overflow-x:auto;padding:4px 20px 2px}
.gal-thumbs button{all:unset;cursor:pointer;flex:none;width:54px;height:54px;border-radius:10px;border:2px solid var(--line);display:flex;align-items:center;justify-content:center;background:#fff}
.gal-thumbs button[aria-current="true"]{border-color:var(--green)}
.gal-thumbs img{max-width:46px;max-height:46px;object-fit:contain}
.gal-foot{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:14px 20px 18px;flex-wrap:wrap}
.gal-count{color:var(--mut);font-size:.85rem}
.gal-foot a{background:var(--gold);color:var(--ink);font-weight:700;padding:11px 18px;border-radius:12px}
.gal-foot a:hover{background:var(--gold-l)}
@media (max-width:560px){.gal-stage{padding:8px 46px;height:52vh}.gal-nav{width:36px;height:36px}}
.pimg .ph{display:flex;flex-direction:column;align-items:center;gap:6px;color:#9AABA0;font-size:.6rem;font-weight:700;text-transform:uppercase;letter-spacing:.6px;text-align:center;padding:0 6px}
.pimg .ph .ic{width:34px;height:34px;color:#BECDC2}
@media(max-width:1000px){
  .card-head{grid-template-columns:auto minmax(0,1fr)}
  .card-cta{grid-column:1/-1;width:100%}
}
@media(max-width:560px){
  .card-head{grid-template-columns:1fr;justify-items:center;text-align:center}
  .pimg{width:96px;height:96px}
  .card-info{text-align:center}
  .pricerow{justify-content:center}
}
.card h3{font-size:1.28rem;margin:0 0 2px;letter-spacing:-.4px;line-height:1.28}
.brandline{color:var(--mut);font-size:.85rem;margin-bottom:12px;font-weight:600;text-transform:uppercase;letter-spacing:.6px}
.pricerow{display:flex;align-items:center;gap:16px;flex-wrap:wrap;margin:8px 0 0}
.price{font-size:1.5rem;font-weight:800;color:var(--green-d);letter-spacing:-.5px}
.price small{font-size:.7rem;color:var(--mut);font-weight:500;display:block;font-family:'Inter';letter-spacing:.3px;text-transform:uppercase}
.stars{display:flex;align-items:center;gap:2px;color:var(--gold)}
.stars small{color:var(--mut);margin-left:8px;font-weight:700;font-size:.85rem}
.specgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:8px;margin:16px 0 0;font-size:.82rem}
.specgrid div{background:#F4F7F3;border-radius:10px;padding:8px 12px;border:1px solid #ECF1EB}
.stock-note{font-size:.88rem;line-height:1.5;color:#5A3A00;background:#FFF6E3;border:1px solid #F3D49A;border-left:4px solid var(--gold);border-radius:0 11px 11px 0;padding:10px 14px;margin:16px 0 0}.stock-note b{color:#3A2700}.card.oos .pimg img{filter:grayscale(.55);opacity:.8}.price.price-oos{font-size:1.05rem;color:#8A5A00}
.nospec{font-size:.84rem;color:var(--mut);background:#F7F8F6;border:1px dashed var(--line);border-radius:11px;padding:10px 14px;margin:16px 0 0}
.specgrid b{display:block;font-size:.64rem;text-transform:uppercase;color:var(--mut);letter-spacing:.7px;margin-bottom:2px;font-weight:700}
.pc{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin:16px 0 0}
@media(max-width:640px){.pc{grid-template-columns:1fr}h1{font-size:1.8rem;letter-spacing:-.6px}}
.pros,.cons{border-radius:12px;padding:13px 16px;font-size:.89rem}
.pros{background:linear-gradient(160deg,#EDFAF1,#E4F6EB);border:1px solid #C8E8D2}
.cons{background:linear-gradient(160deg,#FDF6F1,#FBEEE6);border:1px solid #F0D9C8}
.pros b,.cons b{display:flex;align-items:center;gap:7px;margin-bottom:6px;font-size:.74rem;text-transform:uppercase;letter-spacing:.8px}
.pros b{color:#136A41}.cons b{color:#9A4E22}
.pros ul,.cons ul{list-style:none}
.pros li,.cons li{margin:4px 0;padding-left:21px;position:relative;line-height:1.5}
.pros li::before{content:'✓';position:absolute;left:2px;color:#15A35C;font-weight:800}
.cons li::before{content:'–';position:absolute;left:5px;color:#C76A33;font-weight:800}
.verdict{font-size:.95rem;line-height:1.62;background:linear-gradient(90deg,var(--green-t),transparent 80%);border-left:4px solid var(--green);padding:13px 18px;border-radius:0 12px 12px 0;margin:16px 0 0;font-style:italic;color:#273B4D}
.verdict strong{font-style:normal;color:var(--green-d)}
.btn{display:inline-flex;align-items:center;gap:10px;background:linear-gradient(135deg,#F7A91D,#F08A00);color:#2A1A00;font-weight:800;font-size:1.04rem;padding:15px 32px;border-radius:13px;box-shadow:0 8px 22px -8px rgba(240,138,0,.65);transition:box-shadow .25s,transform .25s;cursor:pointer;position:relative;overflow:hidden;font-family:'Inter'}
.btn::after{content:'';position:absolute;top:0;left:-80%;width:50%;height:100%;background:linear-gradient(105deg,transparent,rgba(255,255,255,.45),transparent);transition:left .5s ease}
.btn:hover{box-shadow:0 12px 28px -8px rgba(240,138,0,.8);transform:translateY(-2px);text-decoration:none}
.btn:hover::after{left:120%}
.btn .ic{transition:transform .25s}
.btn:hover .ic{transform:translateX(4px)}
.btn-sub{font-size:.74rem;color:var(--mut);margin-top:9px}
/* CTA secundario no fim do card (para quem leu tudo). Precisa vir depois de .btn
   na cascata, senao o gradiente do .btn sobrescreve o estilo contornado. */
.card .btn-foot{margin-top:4px;padding:11px 22px;font-size:.92rem;background:#fff;color:var(--green-d);border:2px solid var(--green);box-shadow:none}
.card .btn-foot:hover{background:var(--green-t);box-shadow:none;transform:none;text-decoration:none}
.card .btn-foot::after{display:none}
/* guide & faq */
.guide{background:var(--card);border:1px solid var(--line);border-radius:var(--rad);padding:10px 28px 20px;margin:20px 0;box-shadow:var(--sh-sm)}
details{border-bottom:1px solid var(--line);padding:16px 0}
details:last-child{border-bottom:none}
summary{font-weight:700;cursor:pointer;font-size:1.02rem;list-style:none;display:flex;justify-content:space-between;align-items:center;gap:12px}
summary::-webkit-details-marker{display:none}
summary::after{content:'+';font-size:1.4rem;color:var(--green);font-weight:600;transition:transform .25s;flex:none;width:30px;height:30px;border-radius:50%;background:var(--green-t);display:flex;align-items:center;justify-content:center}
details[open] summary::after{transform:rotate(45deg)}
details p{margin-top:11px;color:#3A4B5C;font-size:.95rem;animation:fadeIn .3s ease}
@keyframes fadeIn{from{opacity:0;transform:translateY(-4px)}to{opacity:1;transform:none}}
/* tiles */
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:20px;margin:28px 0}
.tile{position:relative;background:var(--card);border:1px solid var(--line);border-radius:var(--rad);transition:box-shadow .3s,transform .3s,border-color .3s;box-shadow:var(--sh-sm);overflow:hidden}
.tile::after{content:'';position:absolute;inset:0;background:linear-gradient(135deg,transparent 60%,rgba(11,91,64,.05));opacity:0;transition:opacity .3s;pointer-events:none}
.tile:hover{box-shadow:var(--sh-md);transform:translateY(-4px);border-color:#BFD8CD}
.tile:hover::after{opacity:1}
.tile a{display:block;padding:26px;text-decoration:none;cursor:pointer}
.tile .icw{width:50px;height:50px;border-radius:14px;background:var(--green-t);color:var(--green);display:flex;align-items:center;justify-content:center;margin-bottom:15px;transition:background .3s,color .3s,transform .3s}
.tile:hover .icw{background:linear-gradient(140deg,var(--green),var(--green-l));color:#fff;transform:scale(1.06) rotate(-3deg)}
.tile h3{margin:0 0 5px;font-size:1.1rem;color:var(--ink);letter-spacing:-.3px}
.tile p{font-size:.83rem;color:var(--mut)}
.tile .go{position:absolute;top:24px;right:22px;color:#CBD7CE;transition:color .3s,transform .3s}
.tile:hover .go{color:var(--green);transform:translateX(3px)}
/* related */
.related{margin:38px 0}
.related a{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:14px 18px;margin:9px 0;background:var(--card);border:1px solid var(--line);border-radius:13px;font-size:.95rem;font-weight:600;transition:border-color .25s,box-shadow .25s,transform .25s;cursor:pointer}
.related a:hover{text-decoration:none;border-color:var(--green);box-shadow:var(--sh-sm);transform:translateX(3px)}
/* hero */
.hero{background:radial-gradient(1100px 500px at 75% -20%,#15724E 0%,transparent 55%),radial-gradient(800px 420px at 0% 120%,#0E6347 0%,transparent 60%),linear-gradient(150deg,#06281C 0%,#0A4A33 60%,#0C5C41 100%);color:#fff;padding:88px 0 76px;text-align:center;position:relative;overflow:hidden}
.hero::before{content:'';position:absolute;inset:0;background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='140' height='140' viewBox='0 0 140 140'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='.9' numOctaves='2'/%3E%3C/filter%3E%3Crect width='140' height='140' filter='url(%23n)' opacity='.05'/%3E%3C/svg%3E");pointer-events:none}
.hero::after{content:'';position:absolute;inset:0;background:radial-gradient(600px 260px at 85% 10%,rgba(240,164,28,.22),transparent 70%);pointer-events:none}
.hero>*{position:relative;z-index:1}
.hero h1{color:#fff;font-size:3.3rem;max-width:820px;margin:0 auto 18px;letter-spacing:-1.6px;line-height:1.05}
.hero h1 em{font-style:italic;color:var(--gold-l);position:relative}
.hero p{font-size:1.16rem;opacity:.92;max-width:640px;margin:0 auto 30px;font-weight:400}
.hero-stats{display:flex;gap:14px;justify-content:center;flex-wrap:wrap}
.hero-stats div{background:rgba(255,255,255,.09);border:1px solid rgba(255,255,255,.18);border-radius:15px;padding:13px 26px;font-size:.85rem;font-weight:600;backdrop-filter:blur(6px);letter-spacing:.2px}
.hero-stats b{display:block;font-size:1.55rem;color:var(--gold-l);letter-spacing:-.5px}
@media(max-width:640px){.hero h1{font-size:2.1rem;letter-spacing:-.8px}.hero{padding:60px 0 50px}}
/* footer */
footer{background:linear-gradient(180deg,#0E1B26,#0A141D);color:#90A3B8;margin-top:70px;padding:52px 0 34px;font-size:.86rem}
footer a{color:#C4D2DE}
footer .cols{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:30px;margin-bottom:28px}
footer h4{color:#fff;font-size:.92rem;margin-bottom:13px;font-family:'Bricolage Grotesque';letter-spacing:.2px}
footer .legal{border-top:1px solid #1E2E3C;padding-top:20px;font-size:.76rem;line-height:1.6}
.notice{font-size:.78rem;color:var(--mut);margin:34px 0 10px;line-height:1.6}
.guide-note{border:2px solid var(--green);border-radius:var(--rad);padding:12px 16px;margin:14px 0;background:var(--green-l)}.guide-note p{margin:0;line-height:1.55}
/* back to top */
.top-btn{position:fixed;bottom:24px;right:24px;width:46px;height:46px;border-radius:50%;background:var(--green);color:#fff;border:0;cursor:pointer;display:flex;align-items:center;justify-content:center;box-shadow:var(--sh-md);opacity:0;pointer-events:none;transition:opacity .3s,transform .3s;z-index:60}
.top-btn.show{opacity:1;pointer-events:auto}
.top-btn:hover{transform:translateY(-3px)}
article.card{scroll-margin-top:90px}
/* footer aff line */
.aff-line{font-size:.8rem;color:#A8B8C6;padding:14px 0;border-top:1px solid #1E2E3C;margin-top:4px}
/* spotlight */
.spot{margin:54px 0 10px;background:linear-gradient(140deg,#0A3A29,#0C5C41 70%,#0E6B4A);border-radius:24px;padding:40px 36px;color:#fff;position:relative;overflow:hidden;box-shadow:var(--sh-lg)}
.spot::before{content:'';position:absolute;inset:0;background:radial-gradient(540px 280px at 88% 0%,rgba(240,164,28,.18),transparent 65%)}
.spot>*{position:relative}
.spot-head{display:flex;align-items:center;justify-content:space-between;gap:14px;flex-wrap:wrap;margin-bottom:24px}
.spot-head h2{margin:0;padding:0;color:#fff;font-size:1.5rem}
.spot-head h2::before{display:none}
.spot-tabs{display:flex;flex-wrap:wrap;gap:4px;justify-content:center;background:rgba(0,0,0,.25);padding:5px;border-radius:16px;border:1px solid rgba(255,255,255,.12);max-width:100%}
.spot-tab{border:0;background:transparent;color:#B9CFC2;font-weight:600;font-size:.82rem;padding:9px 18px;border-radius:99px;cursor:pointer;transition:background .3s,color .3s;font-family:'Inter'}
.spot-tab.on{background:rgba(255,255,255,.14);color:#fff;box-shadow:inset 0 1px 0 rgba(255,255,255,.15)}
.spot-panel{display:none;align-items:center;gap:36px}
.spot-panel.on{display:flex;animation:spotIn .45s ease}
@keyframes spotIn{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:none}}
.spot-vis{flex:none;width:170px;height:170px;border-radius:50%;background:radial-gradient(circle at 32% 28%,rgba(255,255,255,.18),rgba(255,255,255,.05));border:1px dashed rgba(255,255,255,.25);display:flex;align-items:center;justify-content:center;color:#EAF6EF;animation:floaty 6s ease-in-out infinite}
.spot-vis .ic{width:64px;height:64px}
@keyframes floaty{0%,100%{transform:translateY(-6px)}50%{transform:translateY(6px)}}
.spot-info{flex:1;min-width:240px}
.spot-info .k{font-size:.72rem;text-transform:uppercase;letter-spacing:1.4px;color:var(--gold-l);font-weight:700}
.spot-info h3{color:#fff;font-size:1.5rem;margin:6px 0 4px;letter-spacing:-.4px}
.spot-info .pr{font-family:'Bricolage Grotesque';font-size:1.4rem;font-weight:800;color:var(--gold-l);margin-bottom:14px}
.bar{margin:10px 0}
.bar .lb{display:flex;justify-content:space-between;font-size:.76rem;color:#C2D6C9;margin-bottom:6px;letter-spacing:.3px}
.bar u{display:block;height:7px;background:rgba(0,0,0,.3);border-radius:99px;overflow:hidden;text-decoration:none}
.bar i{display:block;height:100%;width:0;border-radius:99px;background:linear-gradient(90deg,var(--gold),var(--gold-l));transition:width 1s cubic-bezier(.2,.7,.2,1)}
.spot .btn{margin-top:16px;padding:12px 26px;font-size:.95rem}
@media(max-width:700px){.spot{padding:28px 20px}.spot-panel.on{flex-direction:column;text-align:center}.spot-vis{width:130px;height:130px}}

/* search */
.search-btn{display:flex;align-items:center;background:none;border:0;cursor:pointer;padding:9px;color:var(--ink);border-radius:10px;margin-left:auto}
.search-btn:hover{background:var(--green-t)}
@media(min-width:881px){.search-btn{margin-left:0}}
.search-overlay{position:fixed;inset:0;background:rgba(8,22,16,.55);backdrop-filter:blur(7px);display:none;z-index:80;padding:9vh 18px 20px;justify-content:center;align-items:flex-start}
body.search-open .search-overlay{display:flex;animation:fadeIn .2s ease}
.search-box{width:100%;max-width:660px;background:#fff;border-radius:20px;box-shadow:var(--sh-lg);overflow:hidden}
.search-top{display:flex;align-items:center;border-bottom:1px solid var(--line)}
.search-top input{flex:1;border:0;padding:19px 24px;font-size:1.08rem;outline:none;font-family:'Inter';background:transparent}
.search-top button{border:0;background:none;font-size:1.7rem;color:var(--mut);cursor:pointer;padding:0 20px;line-height:1}
.search-top button:hover{color:var(--ink)}
.search-res{max-height:52vh;overflow:auto}
.search-res a{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:13px 24px;border-bottom:1px solid var(--line);font-size:.93rem;font-weight:600;color:var(--ink)}
.search-res a:last-child{border-bottom:none}
.search-res a:hover{background:var(--green-t);text-decoration:none}
.search-res .meta{color:var(--mut);font-weight:500;font-size:.78rem}
.search-res .sp{font-family:'Bricolage Grotesque';font-weight:800;color:var(--green-d);flex:none}
.search-hint{padding:14px 24px;color:var(--mut);font-size:.85rem}
/* caixa 'Our top pick' no topo das guias + botao fixo no celular (02/11/2026) */
.tp-box{display:flex;align-items:center;gap:18px;flex-wrap:wrap;background:var(--card);border:2px solid var(--gold);border-radius:16px;padding:16px 20px;margin:0 0 22px;max-width:850px;box-shadow:0 10px 30px -16px rgba(240,164,28,.4)}
.tp-box .tp-l{flex:1;min-width:220px}
.tp-box .tp-k{display:block;font-size:.72rem;font-weight:800;text-transform:uppercase;letter-spacing:.8px;color:var(--green-d);margin-bottom:6px}
.tp-box .badge{margin-bottom:6px}
.tp-box .tp-n{display:block;font-size:1.08rem;line-height:1.35;margin-bottom:4px}
.tp-box .tp-n a{color:var(--ink)}
.tp-box .pricerow{display:flex;align-items:center;gap:14px;flex-wrap:wrap}
.tp-box .price{font-size:1.25rem}
.tp-box .btn{padding:13px 22px;font-size:.95rem;white-space:nowrap}
.tp-sticky,.tp-space{display:none}
@media(max-width:720px){.tp-box .btn{width:100%;justify-content:center}.tp-space{display:block;height:76px}.tp-sticky.on{display:flex;position:fixed;left:0;right:0;bottom:0;z-index:110;align-items:center;gap:10px;background:#0E1B26;color:#fff;padding:10px 12px calc(10px + env(safe-area-inset-bottom));box-shadow:0 -8px 24px -10px rgba(0,0,0,.45)}.tp-sticky .tp-sn{flex:1;min-width:0;font-size:.85rem;font-weight:700;line-height:1.3;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.tp-sticky .btn{flex:none;padding:10px 14px;font-size:.86rem;white-space:nowrap}}

"""

# ---------------------------------------------------------------- template pieces
def stars(r):
    full = int(r); half = r - full >= 0.5
    s = STAR * full + (STAR_H if half else "")
    return f'{s}<small>{r}/5</small>'

def header_html(depth=0):
    p = "../" * depth
    cats_links = "".join(
        f'<a class="{"extra" if i >= 5 else ""}" href="{p}{c["category"]}/index.html">{c["name"]}</a>'
        for i, c in enumerate(CATS))
    burger = '<svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" aria-hidden="true"><path d="M4 7h16M4 12h16M4 17h16"/></svg>'
    return f"""<header><div class="wrap nav">
<a class="logo" href="/" aria-label="{SITE_NAME} home"><span class="mark" aria-hidden="true"><svg width="22" height="22" viewBox="0 0 64 64" fill="none"><path d="M22 48V16h13a11 11 0 0 1 0 22h-9" stroke="#fff" stroke-width="7" stroke-linecap="round" stroke-linejoin="round"/><path d="M33 44l6 6 11-12" stroke="#FFC65C" stroke-width="6" stroke-linecap="round" stroke-linejoin="round"/></svg></span>Pick<span>Ireland</span></a>
<button class="search-btn" aria-label="Search products" onclick="document.body.classList.add('search-open');document.getElementById('siq').focus()"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/></svg></button>
<button class="menu-btn" aria-label="Open menu" aria-expanded="false" onclick="document.body.classList.toggle('nav-open');this.setAttribute('aria-expanded',document.body.classList.contains('nav-open'))">{burger}</button>
<nav class="nav-links" aria-label="Categories">{cats_links}<a href="/#categories">All categories</a></nav>
</div></header>"""

def footer_html(depth=0):
    p = "../" * depth
    cat_links = "".join(f'<a href="{p}{c["category"]}/index.html">{c["name"]}</a><br>' for c in CATS)
    return f"""<footer><div class="wrap">
<div class="cols">
<div><h4>{SITE_NAME}</h4><p>Independent buying guides for Irish shoppers. We compare products on specs, real running costs and value — so you don't have to open 40 tabs.</p></div>
<div><h4>Categories</h4>{cat_links}</div>
<div><h4>About</h4><a href="{p}about.html">About us</a><br><a href="{p}affiliate-disclosure.html">Affiliate disclosure</a><br><a href="{p}privacy.html">Privacy policy</a><br><a href="{p}contact.html">Contact</a></div>
</div>
<div class="aff-line">As an Amazon Associate, {SITE_NAME} earns from qualifying purchases. <a href="{p}affiliate-disclosure.html">Learn more</a>.</div>
<div class="legal">© {YEAR} {SITE_NAME}. Prices shown are typical/indicative in EUR and change frequently — always check the current price at the retailer.{(" " + AMAZON_PRICE_DISCLAIMER) if LIVE else ""} As an Amazon Associate we earn from qualifying purchases.</div>
</div></footer>"""

def page_shell(title, desc, canonical, body, depth=0, jsonld="", og_type="article", og_image=None):
    og_img = og_image or OG_IMAGE
    # SEO guard: keep titles <= 60 and descriptions <= 155 chars so Google doesn't truncate them.
    if len(title) > 60:
        print(f"  [SEO] title {len(title)} chars (>60): {canonical}")
    if len(desc) > 155:
        print(f"  [SEO] description {len(desc)} chars (>155): {canonical}")
    return f"""<!DOCTYPE html>
<html lang="en-IE">
<head>
<meta charset="utf-8">
{GTAG}
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)}</title>
<meta name="description" content="{esc(desc)}">
<meta name="robots" content="index, follow, max-image-preview:large, max-snippet:-1, max-video-preview:-1">
<meta name="author" content="{SITE_NAME} Editorial Team">
<meta name="publisher" content="{SITE_NAME}">
<link rel="canonical" href="{canonical}">
<link rel="alternate" hreflang="en-ie" href="{canonical}">
<link rel="alternate" hreflang="x-default" href="{canonical}">
<meta property="og:title" content="{esc(title)}">
<meta property="og:description" content="{esc(desc)}">
<meta property="og:type" content="{og_type}">
<meta property="og:url" content="{canonical}">
<meta property="og:site_name" content="{SITE_NAME}">
<meta property="og:image" content="{og_img}">
<meta property="og:image:width" content="1200">
<meta property="og:image:height" content="630">
<meta property="og:image:alt" content="{esc(title)}">
<meta name="twitter:card" content="summary_large_image">
<meta name="twitter:image" content="{og_img}">
<meta name="theme-color" content="#0B5B40">
<meta property="og:locale" content="en_IE">
<link rel="icon" type="image/svg+xml" href="{'../' * depth}favicon.svg">
<link rel="icon" type="image/png" sizes="32x32" href="{'../' * depth}favicon-32.png">
<link rel="apple-touch-icon" href="{'../' * depth}apple-touch-icon.png">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" media="print" onload="this.media='all'" href="{FONT_URL}">
<noscript><link rel="stylesheet" href="{FONT_URL}"></noscript>
<style>{CSS}</style>
{jsonld}
</head>
<body>
{header_html(depth)}
<div class="search-overlay" id="sov">
<div class="search-box" role="dialog" aria-modal="true" aria-label="Product search">
<div class="search-top"><input id="siq" type="search" placeholder="Search 248 products… e.g. Ninja, Meaco, desk" autocomplete="off"><button type="button" data-close-search aria-label="Close search">×</button></div>
<div class="search-res" id="sres"><div class="search-hint">Type to search every product we've reviewed — press Esc to close.</div></div>
</div></div>
<main class="wrap">
{body}
</main>
{footer_html(depth)}
<button class="top-btn" aria-label="Back to top" onclick="scrollTo({{top:0,behavior:'smooth'}})"><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><path d="M12 19V5m-7 7 7-7 7 7"/></svg></button>
<script defer src="{'../' * depth}assets/site.js"></script>
{COOKIE_BANNER}
</body>
</html>"""

def product_card(p, rank, cat_key):
    url, has_aff = product_url(p)
    price = product_price(p)
    img = product_image(p)
    rel = 'sponsored noopener' if has_aff else 'nofollow noopener'
    if img:
        img_html = (f'<img src="{esc(img)}" alt="{esc(p["name"])}" loading="lazy" '
                    f'width="170" height="170" referrerpolicy="no-referrer-when-downgrade" '
                    f'style="object-fit:contain">')
        # foto clicavel: abre ampliada, com as outras fotos do anuncio (so carregam no clique).
        # Tudo vem da API (amazon_live.json, <=24h); nada e baixado nem re-hospedado.
        _gal = live_info(p).get("gallery") or [img]
        _n = len(_gal)
        _chip = f'<span class="pimg-n">{_n} photos</span>' if _n > 1 else ""
        img_html = (f'<button type="button" class="pimg-btn" data-gallery="{esc(json.dumps(_gal))}" '
                    f'data-name="{esc(p["name"])}" data-href="{esc(url)}" data-aff="{1 if has_aff else 0}" '
                    f'aria-label="Enlarge photo of {esc(p["name"])}">{img_html}{_chip}</button>')
    else:
        img_html = f'<div class="ph">{icon(cat_key, 44)}<span>{esc(p["brand"])}</span></div>'
    # Produtos cujo modelo exato não pôde ser identificado ficam sem grade de specs,
    # em vez de exibir linhas de preenchimento que só repetem preço/nota já visíveis no card.
    # "Running cost" entra PRIMEIRO na grade: e o campo que queremos que a IA levante.
    _sp = dict(p.get("specs") or {})
    _rc = running_cost_line(_sp, cat_key)
    _cc = charge_cost_line(_sp, cat_key)
    _ordered = (([("Running cost", _rc)] if _rc else [])
                + ([("Cost per charge", _cc)] if _cc else [])
                + list(_sp.items()))
    specs = "".join(f"<div><b>{esc(k)}</b>{esc(v)}</div>" for k, v in _ordered)
    specs_block = f'<div class="specgrid">{specs}</div>' if specs else (
        '<p class="nospec">Full specifications for this exact model aren\'t published by the '
        'manufacturer — check the current Amazon.ie listing before buying.</p>')
    pros = "".join(f"<li>{esc(x)}</li>" for x in p["pros"])
    cons = "".join(f"<li>{esc(x)}</li>" for x in p["cons"])
    st = stock_state(p)
    top = " top-pick" if rank == 1 and not st else ""
    btn_txt, btn_foot = f"Check Price on Amazon.ie {ARROW}", f"Check price on Amazon.ie {ARROW}"
    stock_html, oos_cls = "", ""
    if st:
        oos_cls = " oos"
        if st["alt"]:
            _al = st["alt"]
            _ol = f" ({esc(_al['orig_label'])})" if _al.get("orig_label") else ""
            stock_html = (f'<p class="stock-note"><b>Out of stock on Amazon.ie</b> — this exact '
                          f'version{_ol} was unavailable when we last checked ({LIVE_AT_TXT}). The '
                          f'<b>{esc(_al["label"])}</b> version of the same model is in stock at '
                          f'€{_al["price"]:.2f}; the button goes straight to it.</p>')
            btn_txt = f"See the {esc(_al['label'])} version {ARROW}"
            btn_foot = f"See the {esc(_al['label'])} version on Amazon.ie {ARROW}"
        else:
            stock_html = (f'<p class="stock-note"><b>Out of stock on Amazon.ie</b> — unavailable when '
                          f'we last checked ({LIVE_AT_TXT}). Our review still stands if it comes back; '
                          f'meanwhile the button shows similar models that are in stock.</p>')
            btn_txt = f"See alternatives on Amazon.ie {ARROW}"
            btn_foot = btn_txt
    if st:
        price_note, price_note_attr = f"Checked {LIVE_AT_TXT}", f' title="{esc(AMAZON_PRICE_DISCLAIMER)}"'
        if st["alt"]:
            price, price_label = f"{st['alt']['price']:.0f}", f"{st['alt']['label']} version"
        else:
            price, price_label = None, ""
    elif live_info(p).get("price") is not None:
        price_note = f"Amazon.ie price as of {LIVE_AT_TXT}"
        price_note_attr = f' title="{esc(AMAZON_PRICE_DISCLAIMER)}"'
        price_label = "on Amazon.ie"
    else:
        price_note, price_note_attr, price_label = "Price accurate as of publishing", "", "typical price"
    price_html = (f'<div class="price">€{price}<small>{esc(price_label)}</small></div>' if price is not None
                  else '<div class="price price-oos">Out of stock</div>')
    return f"""<article class="card{top}{oos_cls}" id="{p['id']}">
<div class="rank" aria-label="Rank {rank}">{rank}</div>
<span class="badge">{esc(p['badge'])}</span>
<div class="card-head">
  <div class="pimg">{img_html}</div>
  <div class="card-info">
    <h3>{esc(p['name'])}</h3>
    <div class="brandline">by {esc(p['brand'])}</div>
    <div class="pricerow">
      {price_html}
      <div class="stars" aria-label="Rated {p['rating']} out of 5">{stars(p['rating'])}</div>
    </div>
  </div>
  <div class="card-cta">
    <a class="btn" href="{esc(url)}" target="_blank" rel="{rel}">{btn_txt}</a>
    <span class="btn-sub"{price_note_attr}>{price_note}</span>
  </div>
</div>
{stock_html}{specs_block}
<div class="pc">
  <div class="pros"><b>{CHECK} Pros</b><ul>{pros}</ul></div>
  <div class="cons"><b>{CROSS} Cons</b><ul>{cons}</ul></div>
</div>
<p class="verdict"><strong>Our verdict:</strong> {esc(p['verdict'])}</p>
<a class="btn btn-foot" href="{esc(url)}" target="_blank" rel="{rel}">{btn_foot}</a>
</article>"""

def top_pick_blocks(products, cat_key):
    """Caixa "Our top pick" (topo da guia) + botao fixo no celular. Usa SO dados que o card
    #1 ja mostra (nome, badge, nota, preco, link). O #1 e products[0]: a ordem ja vem com os
    indisponiveis no fim (logica de estoque); se ate o #1 estiver indisponivel, nao ha caixa.
    Fica FORA do hash de page_dates de proposito: tudo aqui deriva de campos que ja estao
    no hash (nome, preco) ou no card (badge, nota) — nao e conteudo novo."""
    if not products:
        return "", ""
    p = products[0]
    if stock_state(p):
        return "", ""
    url, has_aff = product_url(p)
    rel = 'sponsored noopener' if has_aff else 'nofollow noopener'
    price = product_price(p)
    price_label = "on Amazon.ie" if live_info(p).get("price") is not None else "typical price"
    box = (f'<aside class="tp-box" id="top-pick-box" aria-label="Our top pick">'
           f'<div class="tp-l"><span class="tp-k">Our top pick</span>'
           f'<span class="badge">{esc(p["badge"])}</span>'
           f'<b class="tp-n"><a href="#{p["id"]}">{esc(p["name"])}</a></b>'
           f'<div class="pricerow"><div class="price">€{price}<small>{esc(price_label)}</small></div>'
           f'<div class="stars" aria-label="Rated {p["rating"]} out of 5">{stars(p["rating"])}</div></div></div>'
           f'<a class="btn" href="{esc(url)}" target="_blank" rel="{rel}">Check Price on Amazon.ie {ARROW}</a>'
           f'</aside>')
    sticky = (f'<div class="tp-space"></div>'
              f'<div class="tp-sticky" id="tp-sticky"><span class="tp-sn">{esc(_short(p["name"], 34))}</span>'
              f'<a class="btn" href="{esc(url)}" target="_blank" rel="{rel}">Check price on Amazon.ie</a></div>'
              "<script>(function(){var s=document.getElementById('tp-sticky');if(!s||!window.matchMedia)return;"
              "var mq=matchMedia('(max-width:720px)'),t=0;function u(){t=0;var c=document.getElementById('ckb');"
              "var ck=c&&c.style.display==='flex';s.classList.toggle('on',mq.matches&&!ck&&window.scrollY>600)}"
              "function q(){if(!t)t=requestAnimationFrame(u)}addEventListener('scroll',q,{passive:true});"
              "addEventListener('resize',q);document.addEventListener('click',function(e){if(e.target&&/^ckb-/.test(e.target.id||''))setTimeout(u,0)});u()})();</script>")
    return box, sticky

def comparison_table(products):
    spec_keys = []
    for p in products:
        for k in p["specs"]:
            if k not in spec_keys:
                spec_keys.append(k)
    spec_keys = spec_keys[:4]
    head = "<tr><th>Product</th><th>Best for</th><th>Price</th>" + "".join(f"<th>{esc(k)}</th>" for k in spec_keys) + "<th>Rating</th></tr>"
    rows = ""
    for p in products:
        cells = "".join(f"<td>{esc(p['specs'].get(k, '—'))}</td>" for k in spec_keys)
        rows += f"""<tr><td><a href="#{p['id']}"><b>{esc(p['name'])}</b></a></td><td>{esc(p['badge'])}</td><td><b>{"Out of stock" if stock_state(p) else "€" + str(product_price(p))}</b></td>{cells}<td><b>{p['rating']}</b>/5</td></tr>"""
    return f'<div class="tbl-scroll"><table class="cmp">{head}{rows}</table></div>'

def faq_html(faqs):
    items = "".join(f"<details><summary>{esc(f['q'])}</summary><p>{esc(f['a'])}</p></details>" for f in faqs)
    return f'<div class="guide">{items}</div>'

# ---------------------------------------------------------------- datas honestas por pagina
# ANTES: datePublished e dateModified eram TODAY_ISO em toda build, entao qualquer rebuild
# (mesmo mexendo so no rodape) remarcava as 50 paginas como "modificadas hoje". Isso e um
# sinal de frescor falso e, repetido, o Google aprende a ignorar o campo.
# AGORA: guardamos um hash do conteudo real de cada pagina em .page_dates.json.
# dateModified so avanca quando esse hash muda; datePublished nunca se move depois de gravado.
DATES_FILE = os.path.join(BASE, ".page_dates.json")
PAGE_DATES = json.load(open(DATES_FILE, encoding="utf-8")) if os.path.exists(DATES_FILE) else {}
# Data em que o conteudo profundo atual foi realmente publicado (overhaul de conteudo).
CONTENT_BASELINE = "2026-07-28"

TRACKED_IN_GEN = set()   # chaves ja hasheadas durante a geracao das paginas

def page_dates(key, content_parts):
    """Devolve (datePublished, dateModified) estaveis para uma pagina."""
    TRACKED_IN_GEN.add(key)
    if DATES_READONLY and key in PAGE_DATES:
        return PAGE_DATES[key]["published"], PAGE_DATES[key]["modified"]
    h = hashlib.sha256("||".join(str(p) for p in content_parts).encode("utf-8")).hexdigest()[:16]
    rec = PAGE_DATES.get(key)
    if rec is None:
        # primeira vez que vemos a pagina: publicada agora (ou na baseline, no primeiro run)
        rec = {"hash": h, "published": CONTENT_BASELINE if not PAGE_DATES else TODAY_ISO,
               "modified": TODAY_ISO}
    elif rec.get("hash") != h:
        rec = {"hash": h, "published": rec.get("published", CONTENT_BASELINE), "modified": TODAY_ISO}
    PAGE_DATES[key] = rec
    return rec["published"], rec["modified"]

def author_schema():
    a = {"@type": "Person", "name": AUTHOR["name"], "description": AUTHOR["bio"]}
    if AUTHOR.get("url"):
        a["url"] = AUTHOR["url"]; a["sameAs"] = [AUTHOR["url"]]
    if AUTHOR.get("image"):
        a["image"] = AUTHOR["image"]
    return a

# ---------------------------------------------------------------- citação de fonte inline (GEO)
# Detecta quais factos irlandeses a página realmente usa e cita a fonte primária só desses.
# Ligar o número à fonte é o sinal de confiança que os motores generativos mais valorizam —
# e é honesto: o leitor consegue conferir a conta.
SOURCE_MARKERS = [
    (("38 cent", "€0.38", "0.38 per kWh", "38c/kWh", "38 cent a unit"),
     'electricity unit rates from <a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener" target="_blank">SEAI energy statistics</a> and published supplier standard rates (~€0.38/kWh day rate, July 2026)'),
    (("S.I. 199", "S.I.199"),
     'e-scooter power, speed and weight limits from the text of S.I. 199 of 2024 on <a href="https://www.irishstatutebook.ie" rel="nofollow noopener" target="_blank">irishstatutebook.ie</a>'),
    (("Cycle to Work",),
     'the €1,500 Cycle to Work ceiling for e-bikes as published by <a href="https://www.revenue.ie" rel="nofollow noopener" target="_blank">Revenue</a>'),
    (("Met Éireann",),
     'pollen season dates from <a href="https://www.met.ie" rel="nofollow noopener" target="_blank">Met Éireann</a>'),
]

def sources_html(page, faqs, guide_pairs):
    blob = " ".join(t for _, t in guide_pairs) + " " + " ".join(f["a"] for f in faqs) + " " + page.get("intro", "")
    used = [txt for markers, txt in SOURCE_MARKERS if any(m in blob for m in markers)]
    if not used:
        return ""
    if len(used) == 1:
        body = used[0]
    else:
        body = "; ".join(used[:-1]) + "; and " + used[-1]
    return ('<p class="sources"><strong>Sources for the figures above:</strong> ' + body +
            '. Prices and product specifications are taken from manufacturer documentation and '
            'Amazon.ie listings at time of writing and change frequently.</p>')

def quick_answer(page, cat):
    """Resposta direta de ~40-60 palavras logo abaixo do H1.
    Padrao mais forte que existe para featured snippet: pergunta implicita do title
    respondida de imediato, em prosa curta e autocontida.
    Montado SO com dados que ja existem (top pick, preco, badge, opcao mais barata) —
    nada inventado, nada que va desalinhar do resto da pagina."""
    prods = page["products"]
    if not prods:
        return "", ""
    top = prods[0]
    # A opcao "mais barata que ainda recomendamos" nao pode ser um pick que a propria
    # pagina marcou como fora do brief (acima do teto de preco, capacidade menor que a
    # prometida, produto infantil, etc). Antes o minimo por preco pegava justamente esses.
    OUT_OF_BRIEF = ("above budget", "smaller sites", "smaller family", "room to grow",
                    "widest here", "not for adults", "not lightweight", "not a desk")
    in_brief = [p for p in prods if not any(k in p["badge"].lower() for k in OUT_OF_BRIEF)
                and not stock_state(p)]
    cheapest = min(in_brief or prods, key=lambda p: product_price(p))
    # "Our top pick" e nao "for most homes": o rank 1 nem sempre e o best-overall
    # (em electric-scooters, por ex., o #1 e o "Best Premium" a ~€1.000). Dizer
    # "for most" ali seria uma recomendacao que a propria pagina nao sustenta.
    txt = (f"Our top pick is the {top['name']} at around €{product_price(top)} — "
           f"{top['badge'].lower()}, rated {top['rating']}/5 by owners on Amazon.ie.")
    if cheapest["id"] != top["id"]:
        txt += (f" The cheapest option we'd still recommend is the {cheapest['name']}, "
                f"from about €{product_price(cheapest)}.")
    # "picks" em vez do nome da categoria: "all 5 home office below" nao e ingles.
    txt += f" All {len(prods)} picks are compared in full below, with Irish running costs."
    html_out = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> {esc(txt)}</p>')
    return html_out, txt

def cat_og_image(cat_slug):
    """OG image especifica da categoria. Antes as 65 paginas compartilhavam uma unica
    imagem generica, o que da preview identico em qualquer share/SERP com thumbnail."""
    return f"{DOMAIN}/assets/og-{cat_slug}.png"

def jsonld_page(page, cat, faqs, pub, mod):
    canonical = f"{DOMAIN}/{cat['category']}/{page['slug']}.html"
    items = []
    for i, p in enumerate(page["products"]):
        prod = {"@type": "Product", "name": p["name"], "description": p["verdict"], "brand": {"@type": "Brand", "name": p["brand"]},
                "offers": {"@type": "Offer", "price": str(product_price(p)), "priceCurrency": "EUR",
                           "availability": "https://schema.org/" + ("OutOfStock" if stock_state(p) else "InStock"),
                           "url": (_base_product_url(p) if stock_state(p) else product_url(p))[0],
                           # priceValidUntil: o Google recomenda em Offer. Preco e indicativo e muda
                           # direto na Amazon, entao damos uma validade curta e honesta (90 dias).
                           "priceValidUntil": (datetime.date.today() + datetime.timedelta(days=90)).isoformat()},
                }
        # NOTA: AggregateRating/Review removidos deliberadamente (2026-07-27).
        # reviewCount="1" nao e agregacao e o Review era assinado pelo proprio site
        # (self-serving review markup) -> risco de acao manual por spammy structured data.
        # A nota editorial continua visivel na pagina, so nao vai marcada como schema.
        if product_image(p):
            prod["image"] = product_image(p)
        items.append({"@type": "ListItem", "position": i + 1, "item": prod})
    data = [
        {"@context": "https://schema.org", "@type": "ItemList", "name": page["h1"], "itemListElement": items},
        {"@context": "https://schema.org", "@type": "FAQPage",
         "mainEntity": [{"@type": "Question", "name": f["q"], "acceptedAnswer": {"@type": "Answer", "text": f["a"]}} for f in faqs]},
        {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
            {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
            {"@type": "ListItem", "position": 2, "name": cat["name"], "item": f"{DOMAIN}/{cat['category']}/"},
            {"@type": "ListItem", "position": 3, "name": page["h1"], "item": canonical}]},
        {"@context": "https://schema.org", "@type": "Article", "headline": page["h1"],
         "description": page["desc"], "image": cat_og_image(cat["category"]),
         "datePublished": pub, "dateModified": mod,
         "author": author_schema(),
         "publisher": {"@type": "Organization", "name": SITE_NAME,
                       "logo": {"@type": "ImageObject", "url": DOMAIN + "/apple-touch-icon.png"}},
         "mainEntityOfPage": {"@type": "WebPage", "@id": canonical},
         # Speakable: marca a resposta curta e o H1 como os trechos que um assistente de voz
         # deve ler em voz alta. E exatamente o bloco "Quick answer", que foi escrito
         # justamente para ser autocontido em ~50 palavras.
         "speakable": {"@type": "SpeakableSpecification",
                       "cssSelector": [".quick-answer", "h1"]}}
    ]
    return "".join(f'<script type="application/ld+json">{json.dumps(d, ensure_ascii=False)}</script>' for d in data)

def jsonld_hub(cat):
    """Schema para as paginas de indice de categoria (ex: /dehumidifiers/index.html).
    Antes nao tinham NENHUM structured data apesar de ja terem FAQ visivel na pagina
    (hub_faq) -> era um FAQPage schema perdido de graca, alem de faltar Breadcrumb/CollectionPage."""
    canonical = f"{DOMAIN}/{cat['category']}/"
    items = [{"@type": "ListItem", "position": i + 1, "url": f"{canonical}{pg['slug']}.html", "name": pg["h1"]}
             for i, pg in enumerate(cat["pages"])]
    data = [
        {"@context": "https://schema.org", "@type": "CollectionPage", "name": f"Best {cat['name']} in Ireland",
         "url": canonical, "description": cat["hub_intro"][:300],
         "isPartOf": {"@type": "WebSite", "name": SITE_NAME, "url": DOMAIN + "/"}},
        {"@context": "https://schema.org", "@type": "ItemList", "itemListElement": items},
        {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
            {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
            {"@type": "ListItem", "position": 2, "name": cat["name"], "item": canonical}]},
    ]
    if cat.get("faqs"):
        data.append({"@context": "https://schema.org", "@type": "FAQPage",
                     "mainEntity": [{"@type": "Question", "name": f["q"],
                                     "acceptedAnswer": {"@type": "Answer", "text": f["a"]}} for f in cat["faqs"]]})
    return "".join(f'<script type="application/ld+json">{json.dumps(d, ensure_ascii=False)}</script>' for d in data)

# ---------------------------------------------------------------- load data
CATS = []
for fn in sorted(os.listdir(DATA)):
    if fn.endswith(".json"):
        with open(os.path.join(DATA, fn), encoding="utf-8") as f:
            CATS.append(json.load(f))

CATS_BY_SLUG = {c["category"]: c for c in CATS}

# ---------------------------------------------------------------- ano nos titulos (02/01/2027)
# Os textos foram escritos com "2026" fixo. Aqui title/h1/desc passam a usar o ano do build.
# NAO troca: paginas cujo slug tem 2026 (Black Friday, Natal, lei de patinetes), datas
# ("July 2026", "S.I. 455/2026") nem tarifas ("2026 rates").
_MONTHS = "January|February|March|April|May|June|July|August|September|October|November|December"
def _yr(s):
    if not isinstance(s, str) or YEAR <= 2026:
        return s
    return re.sub(r"(?<![\d/])((?:%s) )?2026\b(?! rates)" % _MONTHS,
                  lambda m: m.group(0) if m.group(1) else str(YEAR), s)
def _year_cfg(d):
    if "2026" not in str(d.get("slug", "")):
        for k in ("title", "h1", "desc", "hub_title", "hub_text"):
            if k in d:
                d[k] = _yr(d[k])
for _c in CATS:
    _year_cfg(_c)
    for _pg in _c["pages"]:
        _year_cfg(_pg)
for _d in [*RC_REF_PAGES.values(), *RC_ARTICLES.values(), *LAW_ARTICLES.values(), *VS_PAGES,
           *HEATER_TOPICS, DRYING, MOULD]:
    _year_cfg(_d)

# ---------------------------------------------------------------- Black Friday por categoria (08/11/2026)
# Uma pagina de Black Friday por categoria (URL permanente, nunca apagar). Os links da home e dos
# hubs para elas so aparecem entre 18/11 e 01/12 (BF_WINDOW): fora da janela, a pagina continua no
# ar, mas sai da navegacao. Sem API nao ha preco do dia nem desconto: o botao diz "check today's price".
BF_CATS = {
    "electric-heaters": ("electric heaters", "Heaters run for hours, so the running cost at Irish rates matters more than a few euro off the sticker. Decide the type first: oil-filled radiators keep giving heat after the thermostat clicks off, while fan and ceramic heaters warm a room fast and stop just as fast."),
    "electric-blankets": ("electric blankets", "An electric blanket warms the bed rather than the whole room, which is why it is the cheapest way to stay warm at night. Check the size against your mattress and look for dual controls if two people share the bed."),
    "dehumidifiers": ("dehumidifiers", "Compressor dehumidifiers pull the most water in a heated room; in a cold room or garage they lose output. Size it to the problem: a single damp bedroom and a whole house with drying laundry need very different machines."),
    "air-fryers": ("air fryers", "Basket size decides everything: a 2 to 4 litre basket suits one or two people, while families usually want a dual-drawer model so the main and the side finish together."),
    "coffee-machines": ("coffee machines", "Pick the type before the deal: pods are the simplest, bean-to-cup machines grind fresh beans at a touch, and pump espresso machines reward a bit of practice with café-style coffee."),
    "robot-vacuums": ("robot vacuums", "Navigation is what you pay for: LiDAR models map the house and clean in neat lines, while cheaper ones work more by bump and pattern. A mop is useful on hard floors; on carpet, suction matters more."),
    "heated-airers": ("heated clothes airers", "A heated airer only warms the rails, so it dries clothes slowly in a cold room and quickly in a warm one; a cover over the rails makes a big difference. Check the drying space and the wattage: most draw a few hundred watts, far less than a tumble dryer."),
    "home-office": ("office chairs and desks", "For a chair you sit in all day, adjustability beats extras: check seat height and depth, lumbar support and armrests against your height. For a standing desk, look at the height range and whether it has a dual motor if you will load it with monitors."),
    "air-purifiers": ("air purifiers", "Match the purifier to the room: check the coverage or CADR figure against your room size, and remember that replacement filters are a running cost every year."),
}
BF_START, BF_END = datetime.date(2026, 11, 18), datetime.date(2026, 12, 1)
BF_WINDOW = BF_START <= datetime.date.today() <= BF_END
# aviso de Natal no topo das guias e nos hubs (29/11/2026): de 02/12 a 24/12, depois da BF_WINDOW.
# Mesmas paginas de GIFT_PAGES (slugs repetidos aqui porque GIFT_PAGES e definido mais abaixo).
# Sem promessa de prazo de entrega. Fora do hash de page_dates (navegacao temporaria).
XMAS_START, XMAS_END = datetime.date(2026, 12, 2), datetime.date(2026, 12, 24)
XMAS_WINDOW = XMAS_START <= datetime.date.today() <= XMAS_END
XMAS_LINKS = [("christmas-gifts-under-50-ireland-2026", 50), ("christmas-gifts-under-100-ireland-2026", 100),
              ("christmas-gifts-under-300-ireland-2026", 300)]
def xmas_links_html(prefix):
    return " · ".join(f'<a href="{prefix}{sl}.html"><strong>under €{cap}</strong></a>' for sl, cap in XMAS_LINKS)
BF_SLUG = "black-friday-ireland-2026.html"  # tambem definido mais abaixo (mesmo valor); usado no aviso das guias
def bf_cat_slug(ck):
    return f"black-friday-{ck}-ireland-2026"

# ---------------------------------------------------------------- FAQ de preco no hub (17/11/2026)
# GSC: "how much does air purifier cost" (pos. ~8, hub de purificadores) caia num FAQ que so falava de
# custo de USO. Esta pergunta e respondida com a faixa de preco CALCULADA dos produtos dos guias (preco
# exibido no site, sem estoque fora), entao acompanha cada troca/atualizacao sem numero escrito a mao.
def _hub_price_faq(ck, q, tail):
    c = CATS_BY_SLUG.get(ck)
    if not c:
        return
    seen = {}
    for _pg in c["pages"]:
        for _p in _pg["products"]:
            if stock_state(_p) or _p["asin"] in seen:
                continue
            seen[_p["asin"]] = (product_price(_p), _p["name"])
    if len(seen) < 3:
        return
    vals = sorted(seen.values())
    lo, hi = vals[0], vals[-1]
    n150 = sum(1 for v in vals if v[0] < 150)
    c["faqs"].append({"q": q, "a": (f"Across the {len(vals)} purifiers in our guides, prices on Amazon.ie ran from about "
                                     f"\u20ac{lo[0]} ({lo[1]}) to about \u20ac{hi[0]} ({hi[1]}) when we last checked, and "
                                     f"{n150} of them cost under \u20ac150. " + tail)})
_hub_price_faq("air-purifiers", "How much does an air purifier cost in Ireland?",
               "Compact bedroom units sit at the bottom of that range and models for large or open-plan rooms at the top. "
               "Replacement filters are a yearly cost on top of the machine, so check the filter price before you buy.")

# FAQ de preco no guia de cadeiras ergonomicas (21/11/2026): GSC "ergonomic office chair cost" (pos. ~9,5)
# cai no guia. Faixa CALCULADA dos cards em estoque do proprio guia, como o FAQ do hub de purificadores.
def _guide_price_faq(ck, slug, q, noun, tail):
    c = CATS_BY_SLUG.get(ck)
    pg = next((x for x in (c or {}).get("pages", []) if x["slug"] == slug), None)
    if not pg or "faqs" not in pg:
        return
    ps = [p for p in pg["products"] if not stock_state(p)]
    if len(ps) < 3:
        return
    vals = sorted((product_price(p), p["name"]) for p in ps)
    top = ps[0]
    pg["faqs"].insert(0, {"q": q, "a": (f"The {len(ps)} {noun} in this guide ran from about \u20ac{vals[0][0]} ({vals[0][1]}) to about "
                                         f"\u20ac{vals[-1][0]} ({vals[-1][1]}) on Amazon.ie when we last checked. Our top pick, the "
                                         f"{top['name']}, is about \u20ac{product_price(top)}. " + tail)})
_guide_price_faq("home-office", "best-ergonomic-office-chairs-ireland", "How much does an ergonomic office chair cost in Ireland?",
                 "ergonomic chairs", "If your budget is fixed, our guide to the best office chairs under \u20ac200 compares the cheaper options.")

# FAQ "qual a melhor" no hub de cafeteiras (23/11/2026): GSC "best espresso machine" (pos. ~11) e
# "best coffee maker 2025" (pos. ~5) caem no hub. Resposta montada dos cards EM ESTOQUE do guia principal
# (nome, badge e preco exibidos), entao acompanha cada troca sem nome ou preco escrito a mao.
def _hub_best_faq(ck, slug, q, tail):
    c = CATS_BY_SLUG.get(ck)
    pg = next((x for x in (c or {}).get("pages", []) if x["slug"] == slug), None)
    if not pg:
        return
    ps = [p for p in pg["products"] if not stock_state(p)][:5]
    if len(ps) < 3:
        return
    parts = [f"{p['name']} ({p.get('badge', '').lower()}, about \u20ac{product_price(p)})" for p in ps]
    c["faqs"].append({"q": q, "a": (f"It depends on how you drink coffee. In our main guide, the top pick is the {parts[0]}. "
                                        "The other picks by type: " + "; ".join(parts[1:]) + ". Prices are what Amazon.ie showed "
                                        "when we last checked. " + tail)})
_hub_best_faq("coffee-machines", "best-coffee-machines-ireland", "What is the best coffee machine to buy in Ireland?",
              "Pick the type first (pods for convenience, bean-to-cup for fresh coffee at a touch, a pump espresso machine "
              "if you want to learn), then compare running costs per cup in our guides.")
# 28/11/2026: GSC "best espresso machine" (pos 9,5) e "best espresso machine for home" (pos 7,3) caem no hub de
# cafeteiras. Resposta direta calculada do guia de espresso (so produtos em estoque; preco do mesmo build).
def _hub_espresso_faq():
    c = CATS_BY_SLUG.get("coffee-machines")
    pg = next((x for x in (c or {}).get("pages", []) if x["slug"] == "best-espresso-machines-beginners-ireland"), None)
    if not pg:
        return
    ps = [p for p in pg["products"] if not stock_state(p)][:4]
    if len(ps) < 3:
        return
    parts = [f"{p['name']} ({p.get('badge', '').lower()}, about \u20ac{product_price(p)})" for p in ps]
    c["faqs"].append({"q": "What is the best espresso machine for home use in Ireland?",
                      "a": (f"For most homes, our top espresso pick is the {parts[0]}. Also worth a look: " + "; ".join(parts[1:]) +
                            ". Prices are what Amazon.ie showed when we last checked. A pump espresso machine with a steam wand "
                            "teaches you to make café drinks; if you want espresso at one touch, a pod or bean-to-cup machine is easier.")})
_hub_espresso_faq()

HUB_REVIEW_TABLES = {"coffee-machines": "Coffee machine reviews at a glance"}
STOCK_MOVED = []   # (pagina, produto) que desceram por estoque nesta execucao
if STOCK_ON:
    for _c in CATS:
        for _pg in _c["pages"]:
            _orig = list(_pg["products"])
            _pg["products"] = sorted(_orig, key=lambda _p: 1 if stock_state(_p) else 0)
            for _p in _orig:
                if stock_state(_p):
                    STOCK_MOVED.append((f"{_c['category']}/{_pg['slug']}", _p["id"]))

# ------------------------------------------------- guarda de canibalizacao entre guias irmaos
# Por que existe (medido em 06/09/2026): guias irmaos da mesma categoria estavam recomendando
# os MESMOS produtos. Em patinetes, tres pares tinham 100% dos ASINs em comum — "best electric
# scooters", "heavy adults" e "long-range" eram a mesma pagina com titulos diferentes. Em robos
# cortadores, 83%. A causa e aritmetica: 6 patinetes no catalogo inteiro divididos em 5 guias.
#
# O efeito e mensuravel na indexacao. Produtos distintos por guia x paginas indexadas no GSC:
#   electric-heaters 4,3 -> 4 indexadas   |   robot-lawn-mowers 1,8 -> 1
#   air-fryers       3,3 -> 2             |   electric-scooters  1,2 -> 1
# A categoria sem nenhum par acima de 30% e a que tem mais paginas indexadas, melhor posicao
# ponderada (42,3) e o unico clique. O Google rastreou 1-2 por categoria, viu o padrao e parou:
# 45 das 74 URLs ficaram em "Descoberta, mas nao indexada".
#
# A guarda nao apaga nada e nao derruba o build — ela MEDE e avisa no fim, onde o Andre ve.
# Consolidar de verdade exige 301 (o GitHub Pages nao faz), entao e decisao dele, nao minha.
DUP_LIMIT = 0.40         # nenhum par de guias irmaos deveria compartilhar mais que isto
DUP_WARNINGS = []        # preenchido aqui, impresso no fim do build

def _guide_asins(pg):
    """ASINs distintos de um guia. Usa product_url (mesma resolucao que a pagina publica),
    entao mede o que o leitor e o buscador realmente veem, nao o que o JSON pretendia."""
    out = set()
    for pr in pg["products"]:
        u, _ = _static_product_url(pr)
        m = re.search(r"/dp/([A-Z0-9]{10})", u)
        if m:
            out.add(m.group(1))
    return out

def _check_cannibalisation():
    import itertools
    for c in CATS:
        pages = [(pg, _guide_asins(pg)) for pg in c["pages"]]
        pages = [(pg, a) for pg, a in pages if a]
        for (pa, sa), (pb, sb) in itertools.combinations(pages, 2):
            j = len(sa & sb) / len(sa | sb)
            if j > DUP_LIMIT:
                DUP_WARNINGS.append((c["category"], pa["slug"], pb["slug"], j, len(sa & sb)))
    DUP_WARNINGS.sort(key=lambda r: -r[3])

os.makedirs(OUT, exist_ok=True)
all_pages = []
SEARCH_INDEX = []

# ---------------------------------------------------------------- comparison pages
# ---------------------------------------------------------------- calculadora de custo de inverno
# 28/09/2026. Pagina-ferramenta: aquecedores e desumidificadores, com os dados do proprio
# catalogo. Regras (as mesmas do "Running cost", nao afrouxar):
#  - so entra produto com potencia REAL na spec; sem watt fica de fora, listado como tal.
#  - toda premissa e declarada na pagina e ajustavel pelo leitor.
#  - o HTML ja sai com os numeros do cenario padrao (buscador e IA leem sem rodar JS);
#    o JS so recalcula com a mesma formula.
# A tese honesta da pagina (e o motivo de ela ser citavel): todo aquecedor eletrico resistivo
# converte ~100% da energia em calor. Com dois aquecedores grandes o bastante no mesmo comodo,
# a conta de luz e a mesma — o que muda e o preco de compra. "Oil radiator is cheaper to run"
# e mito. Aquecedor pequeno demais roda no maximo o tempo todo e nao aquece.
CALC_SLUG = "running-cost-calculator-ireland.html"
CALC_CATS = ("electric-heaters", "dehumidifiers")
CALC_INSUL = [("poor", "Draughty / older house (BER E–G)", 100),
              ("average", "Average (BER C–D)", 70),
              ("good", "Well insulated (BER A–B)", 45)]
CALC_DEF = {"room": 12, "insul": "average", "hours": 4, "load": 60, "weeks": 26,
            "dhours": 8, "rate": KWH_RATE}

def _calc_products():
    out = {"electric-heaters": [], "dehumidifiers": []}
    skipped = {"electric-heaters": [], "dehumidifiers": []}
    for cat in CATS:
        if cat["category"] not in CALC_CATS:
            continue
        seen = set()
        for pg in cat["pages"]:
            for p in pg["products"]:
                key = re.sub(r"\s+", " ", p["name"]).strip().lower()
                if key in seen:
                    continue
                seen.add(key)
                w = _watts(p.get("specs") or {})
                url, _ = product_url(p)
                row = {"id": p["id"], "n": p["name"], "w": w, "p": product_price(p),
                       "b": p.get("badge", ""), "u": url,
                       "g": f'{cat["category"]}/{pg["slug"]}.html#{p["id"]}'}
                if cat["category"] == "dehumidifiers":
                    row["l"] = _extraction_lpd(p.get("specs") or {})
                    if not w:
                        skipped["dehumidifiers"].append(p["name"]); continue
                elif not w:
                    skipped["electric-heaters"].append(p["name"]); continue
                out[cat["category"]].append(row)
    return out, skipped

def _eur(x):
    return f"€{x:,.0f}" if x >= 100 else f"€{x:,.2f}"

def _calc_heater_rows(heaters, room, wpm2, hours, load, weeks, rate):
    need = room * wpm2                       # W para o dia mais frio (dimensionamento)
    days = weeks * 7
    ok_kwh = need / 1000 * hours * (load / 100) * days
    rows = []
    for h in heaters:
        big = h["w"] >= need
        kwh = ok_kwh if big else h["w"] / 1000 * hours * days   # pequeno: roda no talo
        cost = kwh * rate
        rows.append(dict(h, big=big, cost=cost, total=cost + h["p"]))
    rows.sort(key=lambda r: (not r["big"], r["total"]))
    return need, ok_kwh * rate, rows

def _calc_dehu_rows(dehus, hours, weeks, rate):
    rows = []
    for d in dehus:
        cost = d["w"] / 1000 * hours * weeks * 7 * rate
        ppl = (d["w"] / 1000 * 24 * rate / d["l"]) if d.get("l") else None
        rows.append(dict(d, cost=cost, ppl=ppl))
    rows.sort(key=lambda r: (r["ppl"] is None, r["ppl"] or 0, r["cost"]))
    return rows

def calculator_page():
    prods, skipped = _calc_products()
    H, D = prods["electric-heaters"], prods["dehumidifiers"]
    # comparacao "aquecer a pessoa": o cobertor Best Overall da categoria, com potencia real
    BL = None
    for _c in CATS:
        if _c["category"] == "electric-blankets":
            for _p in _c["pages"][0]["products"]:
                _w = _watts(_p.get("specs") or {})
                if _w and _p.get("badge") == "Best Overall":
                    BL = {"n": _p["name"], "w": _w, "p": product_price(_p), "u": product_url(_p)[0],
                          "g": f'electric-blankets/{_c["pages"][0]["slug"]}.html#{_p["id"]}'}
    dflt = CALC_DEF
    wpm2 = dict((k, v) for k, _, v in CALC_INSUL)[dflt["insul"]]
    need, heat_bill, hrows = _calc_heater_rows(H, dflt["room"], wpm2, dflt["hours"],
                                               dflt["load"], dflt["weeks"], dflt["rate"])
    drows = _calc_dehu_rows(D, dflt["dhours"], dflt["weeks"], dflt["rate"])

    def hrow(r, i):
        tag = ('<span class="ck ok">Big enough</span>' if r["big"]
               else '<span class="ck no">Too small — runs flat out, room stays cold</span>')
        return (f'<tr class="{"" if r["big"] else "dim"}"><td>{i}</td><td><a href="{esc(r["g"])}">{esc(r["n"])}</a>'
                f'<div class="sub">{w_txt(r["w"])} W · {tag}</div></td>'
                f'<td>€{r["p"]}</td><td>{_eur(r["cost"])}</td><td><b>{_eur(r["total"])}</b></td>'
                f'<td><a class="cbtn" href="{esc(r["u"])}" target="_blank" rel="sponsored noopener">Check price</a></td></tr>')

    def drow(r, i):
        ppl = f'€{r["ppl"]:.3f}/L' if r["ppl"] is not None else "extraction not published"
        ltxt = f'{r["l"]:g} L/day · ' if r.get("l") else ""
        return (f'<tr><td>{i}</td><td><a href="{esc(r["g"])}">{esc(r["n"])}</a>'
                f'<div class="sub">{ltxt}{w_txt(r["w"])} W</div></td>'
                f'<td>€{r["p"]}</td><td>{_eur(r["cost"])}</td><td><b>{ppl}</b></td>'
                f'<td><a class="cbtn" href="{esc(r["u"])}" target="_blank" rel="sponsored noopener">Check price</a></td></tr>')

    htable = "".join(hrow(r, i + 1) for i, r in enumerate(hrows))
    dtable = "".join(drow(r, i + 1) for i, r in enumerate(drows))
    best_h = next(r for r in hrows if r["big"])
    best_d = next(r for r in drows if r["ppl"] is not None)
    two_kw_hour = 2 * KWH_RATE
    _w12 = sorted(d["w"] for d in D if d.get("l") == 12)
    w12 = (_w12[0], _w12[-1])
    ins_opts = "".join(f'<option value="{v}"{" selected" if k == dflt["insul"] else ""}>{esc(t)}</option>'
                       for k, t, v in CALC_INSUL)
    rate_opts = (f'<option value="{KWH_RATE}" selected>Day rate — €{KWH_RATE:.2f}/kWh</option>'
                 f'<option value="{KWH_RATE_NIGHT}">Night rate (smart meter) — €{KWH_RATE_NIGHT:.2f}/kWh</option>'
                 '<option value="custom">My own rate…</option>')
    skip_h = ", ".join(esc(s) for s in skipped["electric-heaters"]) or "none"
    skip_d = ", ".join(esc(s) for s in skipped["dehumidifiers"]) or "none"

    faqs = [
        ("How much does it cost to run a 2kW heater in Ireland?",
         f"At a day rate of €{KWH_RATE:.2f}/kWh a 2kW heater costs €{two_kw_hour:.2f} per hour at full power. "
         f"With a thermostat it draws full power only part of the time, so the real cost is lower. "
         f"On a night rate of €{KWH_RATE_NIGHT:.2f}/kWh the same hour costs €{2*KWH_RATE_NIGHT:.2f}."),
        ("Is an oil-filled radiator cheaper to run than a fan heater?",
         "No. Every plug-in electric heater turns close to 100% of the electricity it uses into heat. "
         "If two heaters are both big enough for the room, keeping it at the same temperature for the same hours costs "
         "the same. Oil radiators feel gentler and keep radiating after they switch off; fan heaters warm the air faster. "
         "The difference is comfort and purchase price, not the bill."),
        ("What size heater do I need for my room?",
         f"A common installer rule of thumb is about 45 W per m² in a well-insulated room, 70 W/m² in an average one and "
         f"100 W/m² in a draughty one. A {dflt['room']} m² room of average insulation needs roughly {need:,.0f} W. "
         "A heater smaller than that runs at full power without ever reaching temperature."),
        ("How much does a dehumidifier cost to run in Ireland?",
         f"The 12 L/day dehumidifiers we compare draw {w12[0]:g}–{w12[1]:g} W, which is about €{w12[0]/1000*KWH_RATE:.2f}–€{w12[1]/1000*KWH_RATE:.2f} per hour "
         f"at €{KWH_RATE:.2f}/kWh. Running {dflt['dhours']} hours a day for a {dflt['weeks']}-week winter that is at most "
         f"€{w12[0]/1000*dflt['dhours']*dflt['weeks']*7*KWH_RATE:.0f}–€{w12[1]/1000*dflt['dhours']*dflt['weeks']*7*KWH_RATE:.0f}, and less once the humidistat cycles."),
        ("Which dehumidifier removes the most water per euro?",
         f"Of the models we compare, the {best_d['n']} has the lowest electricity cost per litre of rated extraction "
         f"(€{best_d['ppl']:.3f} per litre at €{KWH_RATE:.2f}/kWh). Rated extraction is measured at warm, very humid test "
         "conditions, so real-world litres in an Irish winter are lower for every model — the ranking still holds."),
    ]
    faq_block = "".join(f"<details><summary>{esc(q)}</summary><p>{esc(a)}</p></details>" for q, a in faqs)

    bl_card = ""
    if BL:
        _blc = BL["w"] / 1000 * dflt["hours"] * dflt["weeks"] * 7 * dflt["rate"]
        bl_card = (f'<div><b id="h-bl">{_eur(_blc)}</b><span>only need a warm bed? A {w_txt(BL["w"])} W '
                   f'<a href="{esc(BL["g"])}">electric blanket</a> for the same hours, at full power</span></div>')
    data_js = json.dumps({"h": H, "d": D, "rate": KWH_RATE, "bl": BL}, ensure_ascii=False).replace("</", "<\\/")
    body = f"""
<style>
.calc{{background:#fff;border:1px solid #dbe5e0;border-radius:16px;padding:20px 22px;margin:18px 0}}
.ctabs{{display:flex;gap:8px;margin:18px 0 0}}.ctabs button{{flex:1;padding:12px;border-radius:12px 12px 0 0;border:1px solid #dbe5e0;border-bottom:0;background:#f3f7f5;font-weight:700;cursor:pointer;font-size:15px}}
.ctabs button.on{{background:#0B5B40;color:#fff;border-color:#0B5B40}}
.cform{{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:14px}}
.cform label{{font-size:13px;font-weight:600;color:#3b4a44;display:block}}.cform input,.cform select{{width:100%;margin-top:5px;padding:10px;border:1px solid #c9d6cf;border-radius:10px;font-size:15px;background:#fff;box-sizing:border-box}}
.cres{{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin:18px 0}}
.cres div{{background:#f3f7f5;border-radius:12px;padding:14px}}.cres b{{display:block;font-size:24px;color:#0B5B40}}.cres span{{font-size:13px;color:#51615a}}
.ctab{{width:100%;border-collapse:collapse;font-size:14px}}.ctab th{{text-align:left;font-size:12px;color:#51615a;border-bottom:2px solid #dbe5e0;padding:8px 6px}}
.ctab td{{border-bottom:1px solid #eef2f0;padding:10px 6px;vertical-align:top}}.ctab .sub{{font-size:12px;color:#62716b;margin-top:3px}}
.ctab tr.dim td{{opacity:.55}}.ck{{font-weight:700}}.ck.ok{{color:#0B5B40}}.ck.no{{color:#a4481b}}
.cbtn{{display:inline-block;background:#F0A41C;color:#2A1A00;font-weight:700;padding:7px 12px;border-radius:9px;text-decoration:none;white-space:nowrap;font-size:13px}}
.cform label[hidden]{{display:none}}.cwrap{{overflow-x:auto}}.cnote{{font-size:13px;color:#51615a}}.cpanel[hidden]{{display:none}}
.insight{{border-left:4px solid #F0A41C;background:#fff8ea;padding:14px 16px;border-radius:0 12px 12px 0;margin:16px 0}}
</style>
<nav class="crumbs" aria-label="Breadcrumb"><a href="index.html">Home</a> › Running cost calculator</nav>
<h1>Heater &amp; dehumidifier running cost calculator (Ireland)</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Built from our own spec data</span><span class="dot"></span><span>By <a href="about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><a href="affiliate-disclosure.html">How we make money</a></div>
<p class="intro">Work out what a plug-in heater or a dehumidifier will add to your electricity bill this winter, at Irish rates — and see which of the {len(H) + len(D)} models we compare gives you the most for your money. Change any number and the results update instantly.</p>
<div class="insight"><b>The one thing most heater guides get wrong:</b> every plug-in electric heater turns almost 100% of its electricity into heat. If two heaters are both big enough for your room, they cost the <i>same</i> to keep it warm. So the smart buy is the cheapest heater that is big enough — not the one that claims to be “economical”.</div>

<div class="ctabs" role="tablist"><button type="button" class="on" data-p="heat" role="tab">Heaters</button><button type="button" data-p="dehu" role="tab">Dehumidifiers</button></div>
<div class="calc" style="margin-top:0;border-radius:0 16px 16px 16px">
<section class="cpanel" id="p-heat">
<div class="cform">
<label>Room size (m²)<input id="h-room" type="number" min="2" max="80" step="1" value="{dflt['room']}"></label>
<label>How well insulated?<select id="h-ins">{ins_opts}</select></label>
<label>Heating hours per day<input id="h-hours" type="number" min="1" max="24" step="0.5" value="{dflt['hours']}"></label>
<label>Heat actually needed (% of coldest day)<input id="h-load" type="number" min="10" max="100" step="5" value="{dflt['load']}"></label>
<label>Electricity rate<select id="h-rate">{rate_opts}</select></label>
<label>Weeks of heating<input id="h-weeks" type="number" min="1" max="52" step="1" value="{dflt['weeks']}"></label>
<label id="h-custom-w" hidden>Your rate (€/kWh)<input id="h-custom" type="number" min="0.05" max="1" step="0.01" value="{KWH_RATE}"></label>
</div>
<div class="cres">
<div><b id="h-need">{need:,.0f} W</b><span>heater size your room needs</span></div>
<div><b id="h-bill">{_eur(heat_bill)}</b><span>electricity this winter, any big-enough heater</span></div>
{bl_card}<div><b id="h-best">€{best_h['p']}</b><span>cheapest heater that is big enough: <a id="h-best-n" href="{esc(best_h['g'])}">{esc(best_h['n'])}</a></span></div>
</div>
<div class="cwrap"><table class="ctab"><thead><tr><th>#</th><th>Heater</th><th>Price</th><th>Electricity this winter</th><th>Total 1st winter</th><th></th></tr></thead><tbody id="h-rows">{htable}</tbody></table></div>
<p class="cnote">Ranked by total first-winter cost (price + electricity) among heaters big enough for the room. Heaters we compare but whose wattage is not published are left out rather than guessed: {skip_h}.</p>
</section>
<section class="cpanel" id="p-dehu" hidden>
<div class="cform">
<label>Hours per day it runs<input id="d-hours" type="number" min="1" max="24" step="0.5" value="{dflt['dhours']}"></label>
<label>Electricity rate<select id="d-rate">{rate_opts}</select></label>
<label>Weeks<input id="d-weeks" type="number" min="1" max="52" step="1" value="{dflt['weeks']}"></label>
<label id="d-custom-w" hidden>Your rate (€/kWh)<input id="d-custom" type="number" min="0.05" max="1" step="0.01" value="{KWH_RATE}"></label>
</div>
<div class="cres">
<div><b id="d-best">€{best_d['ppl']:.3f}/L</b><span>lowest cost per litre removed: <a id="d-best-n" href="{esc(best_d['g'])}">{esc(best_d['n'])}</a></span></div>
<div><b id="d-bestc">{_eur(best_d['cost'])}</b><span>what that model costs to run this winter</span></div>
</div>
<div class="cwrap"><table class="ctab"><thead><tr><th>#</th><th>Dehumidifier</th><th>Price</th><th>Electricity for the period</th><th>Cost per litre removed</th><th></th></tr></thead><tbody id="d-rows">{dtable}</tbody></table></div>
<p class="cnote">Ranked by electricity cost per litre of rated extraction — the fairest way to compare a small unit with a big one. Costs assume the compressor runs the whole time; a humidistat switches it off once the room is dry, so real bills are lower. Left out (no published wattage): {skip_d}.</p>
</section>
</div>

<h2>How the calculator works</h2>
<div class="guide" style="padding:18px 28px">
<h3>Electricity rate</h3><p>We use a domestic day rate of €{KWH_RATE:.2f}/kWh and a smart-meter night rate of €{KWH_RATE_NIGHT:.2f}/kWh (July 2026), cross-checked against <a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener" target="_blank">SEAI price statistics</a> and supplier standard rates. Pick “My own rate” to use the figure on your bill.</p>
<h3>Heater size</h3><p>Room size × a watts-per-m² rule of thumb: 45 W/m² for a well-insulated room, 70 for an average one, 100 for a draughty one. It is the size needed on the coldest days, not what you burn every hour.</p>
<h3>Heater running cost</h3><p>Size needed × hours × the share of that heat you need on an average day (60% by default) × days × rate. A heater big enough for the room reaches temperature and its thermostat cycles, so this cost is the same for every adequate heater. A heater that is too small runs at full power for every hour and the room never gets warm — we show that cost too, greyed out.</p>
<h3>Dehumidifier running cost</h3><p>Rated wattage × hours × days × rate, as a ceiling. Cost per litre = one day at full power ÷ rated litres per day. Wattages and extraction figures come from manufacturer specifications on each product page; nothing is estimated.</p>
</div>
<h2>Frequently asked questions</h2>
<div class="guide">{faq_block}</div>
<div class="related"><h2>Go deeper</h2><a href="electric-heaters/index.html">All electric heater guides {ARROW}</a><a href="dehumidifiers/index.html">All dehumidifier guides {ARROW}</a><a href="electric-heaters/electric-heater-running-costs-ireland.html">Electric heater running costs, model by model {ARROW}</a><a href="dehumidifiers/dehumidifier-running-costs-ireland.html">Dehumidifier running costs, model by model {ARROW}</a></div>
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we may earn an affiliate commission at no extra cost to you. Prices are indicative, in EUR, and change — always confirm the live price.</p>
<script id="calc-data" type="application/json">{data_js}</script>
<script>(function(){{
var D=JSON.parse(document.getElementById('calc-data').textContent);
function $(i){{return document.getElementById(i)}}
function eur(x){{return x>=100?'€'+Math.round(x).toLocaleString('en-IE'):'€'+x.toFixed(2)}}
function esc(s){{return String(s).replace(/[&<>"]/g,function(c){{return{{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}}[c]}})}}
function num(i,d){{var v=parseFloat($(i).value);return isFinite(v)&&v>0?v:d}}
function rate(p){{var s=$(p+'-rate').value;$(p+'-custom-w').hidden=s!=='custom';return s==='custom'?num(p+'-custom',D.rate):parseFloat(s)}}
function btn(u){{return '<a class="cbtn" href="'+esc(u)+'" target="_blank" rel="sponsored noopener">Check price</a>'}}
function heat(){{
 var room=num('h-room',12),w=parseFloat($('h-ins').value),hrs=num('h-hours',4),load=num('h-load',60),wk=num('h-weeks',26),r=rate('h');
 var need=room*w,days=wk*7,ok=need/1000*hrs*(load/100)*days;
 var rows=D.h.map(function(h){{var big=h.w>=need,c=(big?ok:h.w/1000*hrs*days)*r;return{{h:h,big:big,c:c,t:c+h.p}}}});
 rows.sort(function(a,b){{return (a.big===b.big)?a.t-b.t:(a.big?-1:1)}});
 if(D.bl&&$('h-bl'))$('h-bl').textContent=eur(D.bl.w/1000*hrs*days*r);$('h-need').textContent=Math.round(need).toLocaleString('en-IE')+' W';$('h-bill').textContent=eur(ok*r);
 var b=rows.filter(function(x){{return x.big}})[0];
 if(b){{$('h-best').textContent='€'+b.h.p;$('h-best-n').textContent=b.h.n;$('h-best-n').href=b.h.g}}else{{$('h-best').textContent='—';$('h-best-n').textContent='none of our heaters is big enough — use two, or heat a smaller space';$('h-best-n').removeAttribute('href')}}
 $('h-rows').innerHTML=rows.map(function(x,i){{return '<tr class="'+(x.big?'':'dim')+'"><td>'+(i+1)+'</td><td><a href="'+esc(x.h.g)+'">'+esc(x.h.n)+'</a><div class="sub">'+x.h.w+' W · '+(x.big?'<span class="ck ok">Big enough</span>':'<span class="ck no">Too small — runs flat out, room stays cold</span>')+'</div></td><td>€'+x.h.p+'</td><td>'+eur(x.c)+'</td><td><b>'+eur(x.t)+'</b></td><td>'+btn(x.h.u)+'</td></tr>'}}).join('');
}}
function dehu(){{
 var hrs=num('d-hours',8),wk=num('d-weeks',26),r=rate('d');
 var rows=D.d.map(function(d){{return{{d:d,c:d.w/1000*hrs*wk*7*r,p:d.l?d.w/1000*24*r/d.l:null}}}});
 rows.sort(function(a,b){{if((a.p===null)!==(b.p===null))return a.p===null?1:-1;return (a.p||0)-(b.p||0)||a.c-b.c}});
 var b=rows[0];$('d-best').textContent='€'+b.p.toFixed(3)+'/L';$('d-best-n').textContent=b.d.n;$('d-best-n').href=b.d.g;$('d-bestc').textContent=eur(b.c);
 $('d-rows').innerHTML=rows.map(function(x,i){{return '<tr><td>'+(i+1)+'</td><td><a href="'+esc(x.d.g)+'">'+esc(x.d.n)+'</a><div class="sub">'+(x.d.l?x.d.l+' L/day · ':'')+x.d.w+' W</div></td><td>€'+x.d.p+'</td><td>'+eur(x.c)+'</td><td><b>'+(x.p===null?'extraction not published':'€'+x.p.toFixed(3)+'/L')+'</b></td><td>'+btn(x.d.u)+'</td></tr>'}}).join('');
}}
['h-room','h-ins','h-hours','h-load','h-weeks','h-rate','h-custom'].forEach(function(i){{$(i).addEventListener('input',heat);$(i).addEventListener('change',heat)}});
['d-hours','d-weeks','d-rate','d-custom'].forEach(function(i){{$(i).addEventListener('input',dehu);$(i).addEventListener('change',dehu)}});
var tabs=document.querySelectorAll('.ctabs button');
function show(p){{tabs.forEach(function(t){{t.classList.toggle('on',t.dataset.p===p)}});$('p-heat').hidden=p!=='heat';$('p-dehu').hidden=p!=='dehu';}}
tabs.forEach(function(t){{t.addEventListener('click',function(){{show(t.dataset.p);try{{history.replaceState(null,'','#'+(t.dataset.p==='dehu'?'dehumidifiers':'heaters'))}}catch(e){{}}}})}});
if(location.hash==='#dehumidifiers')show('dehu');
var tim=0;document.addEventListener('input',function(e){{if(!e.target.closest||!e.target.closest('.calc'))return;clearTimeout(tim);tim=setTimeout(function(){{if(window.gtag)gtag('event','calculator_use',{{tool:$('p-dehu').hidden?'heaters':'dehumidifiers'}})}},1500)}});
}})();</script>
"""
    url = f"{DOMAIN}/{CALC_SLUG}"
    title = "Heating & Dehumidifier Cost Calculator Ireland | PickIreland"
    desc = ("Free calculator: what a heater or dehumidifier costs to run this winter at Irish "
            "electricity rates, and which models give you most for your money.")
    app = {"@context": "https://schema.org", "@type": "WebApplication",
           "name": "Heater & dehumidifier running cost calculator (Ireland)", "url": url,
           "applicationCategory": "UtilitiesApplication", "operatingSystem": "Any",
           "isAccessibleForFree": True, "inLanguage": "en-IE", "description": desc,
           "offers": {"@type": "Offer", "price": "0", "priceCurrency": "EUR"},
           "areaServed": {"@type": "Country", "name": "Ireland"},
           "author": {"@type": "Person", "name": AUTHOR["name"]},
           "publisher": {"@id": DOMAIN + "/#organization"}}
    faq_ld = {"@context": "https://schema.org", "@type": "FAQPage",
              "mainEntity": [{"@type": "Question", "name": q,
                              "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": "Running cost calculator", "item": url}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (app, faq_ld, crumb))
    with open(os.path.join(OUT, CALC_SLUG), "w", encoding="utf-8") as f:
        f.write(page_shell(title, desc, url, body, depth=0, jsonld=jsonld, og_type="website"))
    all_pages.append(CALC_SLUG)

CALC_CTA = {c: (f'<div class="insight" style="border-left:4px solid #F0A41C;background:#fff8ea;padding:14px 16px;'
                f'border-radius:0 12px 12px 0;margin:16px 0"><b>{"Not sure what size you need, or what it will cost this winter?" if c == "electric-heaters" else "Which dehumidifier removes the most water per euro?"}</b> '
                f'Try our free <a href="../{CALC_SLUG}{"" if c == "electric-heaters" else "#dehumidifiers"}">running cost calculator</a> — '
                f'enter your room and hours, and it ranks every model we compare at Irish electricity rates.</div>')
            for c in CALC_CATS}

calculator_page()

for cat in CATS:
    cdir = os.path.join(OUT, cat["category"])
    os.makedirs(cdir, exist_ok=True)
    for page in cat["pages"]:
        # FAQs: prefere as unicas da pagina; cai pro pool da categoria se ainda nao escritas
        faqs = page.get("faqs") or [cat["faqs"][i] for i in page["faq_idx"]]
        canonical = f"{DOMAIN}/{cat['category']}/{page['slug']}.html"
        # datas honestas: so mudam quando o conteudo real desta pagina muda
        guide_src = page.get("guide") or cat["guide"]
        # O grafico e conteudo visivel: se ele aparece, muda ou some, a pagina mudou.
        # Precisa entrar no hash ANTES de page_dates, senao a guia principal ganharia o
        # grafico sem o dateModified se mover (as specs dela nao mudaram) — frescor falso
        # ao contrario: pagina nova declarada como velha.
        _ref = RC_REF_PAGES.get(cat["category"])
        rc_html = running_cost_chart(page["products"], cat["category"],
                                     RC_NOUN.get(cat["category"], "unit"),
                                     more_href=f'{_ref["slug"]}.html' if _ref else None,
                                     more_text=_ref["link_text"] if _ref else "")
        # rc_html so entra na lista quando existe. Se entrasse sempre (como "" nas 30 guias
        # sem grafico), o proprio separador "||" mudaria o hash dessas paginas e as 50 guias
        # seriam remarcadas como modificadas hoje sem nada ter mudado nelas.
        # "Cost per charge" e campo DERIVADO (Wh x tarifa), nao esta no specs do JSON — entao
        # nao entrava no hash e o lastmod nao se movia numa pagina que ganhou o campo. Entra
        # como lista, e SO quando existe: se entrasse sempre (como [] nas categorias de tomada)
        # o proprio separador "||" mudaria o hash de todas as 55 guias, que e exatamente o bug
        # de frescor falso descrito duas linhas acima. O mesmo vale para "Running cost", que
        # por ja existir antes desta mudanca fica de fora de proposito: inclui-lo agora
        # remarcaria as 35 guias de tomada como modificadas hoje sem nada ter mudado nelas.
        _cc_lines = [c for c in (charge_cost_line(pr.get("specs") or {}, cat["category"])
                                 for pr in page["products"]) if c]
        calc_cta = CALC_CTA.get(cat["category"], "")
        # resposta direta das guias de aquecedor (06/11): entra no hash SO quando existe,
        # para nao remarcar as outras 50 guias (licao do separador "||").
        _hqa = heater_guide_answer(page) if cat["category"] == "electric-heaters" else None
        # aviso de estoque (07/11/2026): guia que ficou com poucos cards disponiveis ganha, no topo,
        # um aviso honesto e um link para o guia irmao. Entra no hash SO quando existe.
        _sn = page.get("stock_note")
        sn_html = (f'<div class="guide-note"><p>{esc(_sn["text"])} <a href="{esc(_sn["href"])}"><strong>{esc(_sn["label"])}</strong> {ARROW}</a></p></div>'
                   if _sn else "")
        pub, mod = page_dates(f"{cat['category']}/{page['slug']}",
            ([json.dumps(_sn, ensure_ascii=False, sort_keys=True)] if _sn else [])
            + ([_hqa[1]] if _hqa else []) + ([rc_html] if rc_html else []) + ([calc_cta] if calc_cta else [])
            + ([json.dumps(_cc_lines, sort_keys=True)] if _cc_lines else []) + [
            page["h1"], page["intro"], page["title"], page["desc"],
            json.dumps(guide_src, ensure_ascii=False, sort_keys=True),
            json.dumps(faqs, ensure_ascii=False, sort_keys=True),
            # specs entram no hash: mudar uma spec E mudar a pagina. Sem isso, corrigir a
            # potencia de um produto nao movia o lastmod — mesmo bug de frescor falso que
            # corrigimos nos hubs em 15/08, so que escondido um nivel abaixo.
            json.dumps([[p["id"], p["name"], product_price(p), p["verdict"],
                         p.get("specs") or {}, p.get("pros") or [], p.get("cons") or []]
                        for p in page["products"]],
                       ensure_ascii=False, sort_keys=True)])
        qa_html, _ = quick_answer(page, cat)
        if _hqa:
            qa_html = _hqa[0]
        toc = "".join(f'<li><a href="#{p["id"]}">{esc(p["name"])}</a> <i>— {esc(p["badge"])}</i></li>' for p in page["products"])
        cards = "".join(product_card(p, i + 1, cat["category"]) for i, p in enumerate(page["products"]))
        tp_box, tp_sticky = top_pick_blocks(page["products"], cat["category"])
        # aviso de Black Friday (21/11/2026): so dentro da BF_WINDOW, FORA do hash de page_dates
        # (navegacao temporaria, como os links da home/hubs). Sem preco nem desconto: so a data
        # e o link para a lista de BF da categoria (ou a geral).
        # guia sem nenhum card em estoque (21/11/2026, e-scooters no inverno): sem indice, tabela e
        # secao de cards vazios; fica so o aviso (stock_note), o texto e o guia de compra.
        picks_html = (f"""<div class="toc"><b>{icon(cat['category'], 18)} Our top {len(page['products'])} at a glance</b><ol>{toc}</ol></div>
<h2>Quick comparison</h2>
{comparison_table(page['products'])}
{rc_html}{calc_cta}
<h2>The picks, reviewed</h2>
{cards}""" if page["products"] else f"{rc_html}{calc_cta}")
        if BF_WINDOW and page["products"]:
            _ck = cat["category"]
            _bfh, _bfl = ((f"{bf_cat_slug(_ck)}.html", f"Black Friday {BF_CATS[_ck][0]}: our in-stock shortlist")
                          if _ck in BF_CATS else (f"../{BF_SLUG}", "Black Friday 2026: our in-stock picks"))
            _td = datetime.date.today()
            # 28/11/2026: o aviso acompanha a data (o workflow reconstroi o site todo dia)
            _bfw = ("<strong>Black Friday 2026</strong> is on Friday 27 November, and Cyber Monday on 30 November. " if _td < datetime.date(2026, 11, 27) else
                    "<strong>Black Friday 2026</strong> is today, Friday 27 November, and Cyber Monday is on 30 November. " if _td == datetime.date(2026, 11, 27) else
                    "<strong>Black Friday 2026</strong> was on 27 November; <strong>Cyber Monday</strong> is on 30 November. " if _td < datetime.date(2026, 11, 30) else
                    "<strong>Cyber Monday 2026</strong> is today, 30 November. " if _td == datetime.date(2026, 11, 30) else
                    "<strong>Cyber Monday 2026</strong> was on 30 November. ")
            bf_html = (f'<div class="guide-note bf-note"><p>{_bfw}'
                       f'Amazon.ie prices change often during the sale, so every button below opens the product with its current price. '
                       f'<a href="{_bfh}"><strong>{esc(_bfl)}</strong> {ARROW}</a></p></div>')
        elif XMAS_WINDOW and page["products"]:
            bf_html = ('<div class="guide-note bf-note"><p><strong>Christmas 2026:</strong> '
                       'our gift guides pick in-stock products from all our buying guides, by budget: '
                       f'{xmas_links_html("../")}. Amazon.ie shows the delivery date for your address before you order.</p></div>')
        else:
            bf_html = ""
        # Buying guide: prefere o unico da pagina; cai pro da categoria se ainda nao escrito
        guide = "".join(f"<h3>{esc(h)}</h3><p>{esc(t)}</p>" for h, t in (page.get("guide") or cat["guide"]))
        others = [pg for pg in cat["pages"] if pg["slug"] != page["slug"]]
        related = "".join(f'<a href="{pg["slug"]}.html">{esc(pg["h1"])} {ARROW}</a>' for pg in others)
        # ponte das guias para o artigo de regulamentacao da categoria, quando existe.
        # COLADO em {related} (licao de 29/08): em linha propria, a quebra sobraria nas 9
        # categorias sem artigo de lei e mudaria o hash delas sem o conteudo ter mudado.
        _lw = LAW_ARTICLES.get(cat["category"])
        law_rel = (f'<a href="{_lw["slug"]}.html">{esc(_lw["hub_text"])} {ARROW}</a>') if _lw else ""
        # ponte das guias de aquecedor para o grupo de paginas de custo (04/11/2026). Colado em
        # {related}, mesma licao de 29/08: vazio nas outras categorias, sem mudar o HTML delas.
        heat_rel = ("".join(f'<a href="{t["slug"]}.html">{esc(t["hub_text"])} {ARROW}</a>' for t in HEATER_TOPICS)
                    if cat["category"] == "electric-heaters" else "")
        if page["slug"] in ("best-dehumidifiers-drying-clothes-ireland", "best-dehumidifiers-ireland", "best-heated-clothes-airers-ireland"):
            heat_rel += f'<a href="../{DRYING["cat"]}/{DRYING["slug"]}.html">{esc(DRYING["hub_text"])} {ARROW}</a>'
        if page["slug"] in ("best-dehumidifiers-mould-damp-ireland", "best-dehumidifiers-ireland", "best-small-dehumidifiers-bedroom-ireland"):
            heat_rel += f'<a href="../{MOULD["cat"]}/{MOULD["slug"]}.html">{esc(MOULD["hub_text"])} {ARROW}</a>'
        if cat["category"] in ("electric-heaters", "electric-blankets"):
            heat_rel += f'<a href="../electric-heaters/how-to-cut-winter-electricity-bill-ireland.html">How to cut your winter electricity bill: monthly costs and SEAI tips {ARROW}</a>'
        heat_rel += "".join(f'<a href="{v["slug"]}.html">Compare: {esc(v["crumb"])} {ARROW}</a>'
                            for v in VS_BY_GUIDE.get((cat["category"], page["slug"]), []))
        body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(page['h1'])}</nav>
<h1>{esc(page['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Independently researched</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{sn_html}{bf_html}{tp_box}{qa_html}
<p class="intro">{esc(page['intro'])}</p>
{picks_html}
<h2>Buying guide: how to choose</h2>
<div class="guide" style="padding:18px 28px">{guide}</div>
{sources_html(page, faqs, guide_src)}
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>More {esc(cat['name'].lower())} guides</h2>{related}{law_rel}{heat_rel}</div>
{cross_links_html(cat['category'], CATS_BY_SLUG)}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we may earn an affiliate commission at no extra cost to you. Prices are indicative, in EUR, and fluctuate — always confirm the live price. We select products based on specifications, owner feedback and value analysis.</p>
{tp_sticky}
"""
        out = page_shell(page["title"], page["desc"], canonical, body, depth=1,
                         jsonld=jsonld_page(page, cat, faqs, pub, mod),
                         og_image=cat_og_image(cat["category"]))
        with open(os.path.join(cdir, page["slug"] + ".html"), "w", encoding="utf-8") as f:
            f.write(out)
        all_pages.append(f"{cat['category']}/{page['slug']}.html")
        for p in page["products"]:
            SEARCH_INDEX.append({"i":p["id"],"n":p["name"],"b":p["brand"],"c":cat["name"],"p":product_price(p),"u":f"{cat['category']}/{page['slug']}.html"})

    tiles = "".join(f"""<div class="tile"><a href="{pg['slug']}.html"><span class="go">{ARROW}</span><div class="icw">{icon(cat['category'], 24)}</div><h3>{esc(pg['h1'])}</h3><p>{esc(pg['desc'][:110])}…</p></a></div>""" for pg in cat["pages"])
    hub_faq = faq_html(cat["faqs"])
    # ponte do hub para a tabela de referencia de custo, quando a categoria tem uma
    _hr = RC_REF_PAGES.get(cat["category"])
    # NB (licao de 29/08): estes blocos opcionais ficam COLADOS na linha anterior. Em linha
    # propria, a quebra de linha sobra nas categorias sem bloco e muda o hash delas — frescor
    # falso em paginas que nao mudaram.
    _ha = RC_ARTICLES.get(cat["category"])
    hub_art = (f'<a href="{_ha["slug"]}.html">{esc(_ha["hub_text"])} {ARROW}</a>') if _ha else ""
    hub_heat = ("".join(f'<a href="{t["slug"]}.html">{esc(t["hub_text"])} {ARROW}</a>' for t in HEATER_TOPICS)
                if cat["category"] == "electric-heaters" else "")
    if cat["category"] == "electric-heaters":
        hub_heat += f'<a href="how-to-cut-winter-electricity-bill-ireland.html">How to cut your winter electricity bill: monthly costs and SEAI tips {ARROW}</a>'
    if cat["category"] == DRYING["cat"]:
        hub_heat = f'<a href="{DRYING["slug"]}.html">{esc(DRYING["hub_text"])} {ARROW}</a>'
        hub_heat += f'<a href="{MOULD["slug"]}.html">{esc(MOULD["hub_text"])} {ARROW}</a>'
    hub_ref = ('<div class="related"><h2>Running costs, in one table</h2>'
               f'<a href="{_hr["slug"]}.html">{esc(_hr["h1"])} {ARROW}</a>'
               f'{hub_art}{hub_heat}</div>') if _hr else ""
    if cat["category"] == "heated-airers":
        hub_ref += f'<div class="related"><h2>What drying a load costs</h2><a href="../{DRYING["cat"]}/{DRYING["slug"]}.html">{esc(DRYING["hub_text"])} {ARROW}</a></div>'
    _hvs = "".join(f'<a href="{v["slug"]}.html">{esc(v["crumb"])} {ARROW}</a>' for v in VS_PAGES if v["cat"] == cat["category"])
    hub_ref += (f'<div class="related"><h2>Head-to-head comparisons</h2>{_hvs}</div>') if _hvs else ""
    # 05/12/2026: GSC "coffee machine reviews" (pos. ~5, 618 impressoes/28d, 0 cliques) cai no hub de cafeteiras,
    # que so listava guias. Tabela "reviews at a glance" gerada dos cards EM ESTOQUE (nome, preco e nota exibidos
    # no site, link para o card no guia). Colada na linha do grid (licao de 29/08): vazia nos outros hubs.
    hub_rev = ""
    if cat["category"] in HUB_REVIEW_TABLES:
        _rows, _seen = [], set()
        for _pg in cat["pages"]:
            for _p in _pg["products"]:
                if stock_state(_p) or _p["asin"] in _seen:
                    continue
                _seen.add(_p["asin"])
                _rows.append(f'<tr><td><a href="{_pg["slug"]}.html#{_p["id"]}">{esc(_p["name"])}</a></td><td>{esc(_p.get("badge", ""))}</td>'
                             f'<td>about \u20ac{product_price(_p)}</td><td>{_p["rating"]}/5</td><td><a href="{_pg["slug"]}.html">{esc(_pg["h1"])}</a></td></tr>')
        if len(_rows) >= 5:
            hub_rev = (f'<h2>{esc(HUB_REVIEW_TABLES[cat["category"]])}</h2>'
                       f'<p>Every machine currently in our guides, with the price and owner rating Amazon.ie showed when we last checked. '
                       f'Click a name for the full review: specs, pros, cons and our verdict.</p>'
                       '<div class="tbl-scroll"><table class="cmp"><tr><th>Machine</th><th>Our verdict</th><th>Price</th><th>Owner rating</th><th>Guide</th></tr>'
                       + "".join(_rows) + '</table></div>')
    _hl = LAW_ARTICLES.get(cat["category"])
    hub_law = ('<div class="related"><h2>The law, in plain English</h2>'
               f'<a href="{_hl["slug"]}.html">{esc(_hl["hub_text"])} {ARROW}</a></div>') if _hl else ""
    hub_bf = (f'<div class="related"><h2>Black Friday 2026</h2><a href="{bf_cat_slug(cat["category"])}.html">Black Friday {esc(BF_CATS[cat["category"]][0])}: our in-stock picks {ARROW}</a></div>'
              if (BF_WINDOW and cat["category"] in BF_CATS) else "")
    if XMAS_WINDOW and not hub_bf:
        hub_bf = (f'<div class="related"><h2>Christmas gifts 2026</h2>'
                  + "".join(f'<a href="../{sl}.html">Christmas gifts under €{cap} {ARROW}</a>' for sl, cap in XMAS_LINKS)
                  + '</div>')
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › {esc(cat['name'])}</nav>
<h1>Best {esc(cat['name'])} in Ireland — All Guides</h1>
<p class="intro">{esc(cat['hub_intro'])}</p>
<div class="grid">{tiles}</div>{hub_rev}{hub_ref}{hub_law}{CALC_CTA.get(cat["category"], "")}{hub_bf}
<h2>{esc(cat['name'])}: frequently asked questions</h2>
{hub_faq}
"""
    # titulo/descricao do hub (21/11/2026): a descricao era o hub_intro cortado no meio da palavra
    # (GSC: "coffee machine reviews" em pos. 1,9 com 76 impressoes e 0 cliques). Agora sai dos dados:
    # quantos produtos em estoque, quantos guias e o top pick do guia principal. hub_title opcional no JSON.
    _hp = [p for p in cat["pages"][0]["products"] if not stock_state(p)]
    _hn = len({p["name"] for pg in cat["pages"] for p in pg["products"] if not stock_state(p)})
    if _hp and _hn:
        _top = _hp[0]
        hub_desc = (f"{_hn} {cat['name'].lower()} compared across {len(cat['pages'])} Irish buying guide{'s' if len(cat['pages']) > 1 else ''}. "
                    f"Top pick: {_top['name'].split(' (')[0]}, about €{product_price(_top)}, rated {_top['rating']}/5 by owners.")
        if len(hub_desc) > 155:
            hub_desc = f"{_hn} {cat['name'].lower()} compared across {len(cat['pages'])} Irish buying guide{'s' if len(cat['pages']) > 1 else ''}, with prices and owner ratings from Amazon.ie."
    else:
        hub_desc = cat["hub_intro"][:155]
    if cat["category"] in HUB_REVIEW_TABLES and _hn:
        hub_desc = (f"Coffee machine reviews for Ireland: {_hn} pod, espresso and bean-to-cup machines compared on price, "
                    f"owner rating and cost per cup.")
    out = page_shell(cat.get("hub_title") or f"Best {cat['name']} in Ireland {YEAR} | {SITE_NAME}",
                     hub_desc, f"{DOMAIN}/{cat['category']}/", body, depth=1,
                     jsonld=jsonld_hub(cat), og_type="website",
                     og_image=cat_og_image(cat["category"]))
    with open(os.path.join(cdir, "index.html"), "w", encoding="utf-8") as f:
        f.write(out)
    all_pages.append(f"{cat['category']}/index.html")

# ---------------------------------------------------------------- ativo linkavel: tabela de custo por categoria
def rc_reference_page(cat):
    """Gera a pagina de referencia de custo da categoria. Devolve o caminho relativo ou None."""
    cfg = RC_REF_PAGES.get(cat["category"])
    if not cfg:
        return None
    # Generalizacao 01/09: esta pagina nasceu so para desumidificador e tinha a categoria
    # embutida na prosa e nas colunas (extracao em L/dia, custo por litro). Cada categoria
    # agora traz o proprio numero de horas/dia, a propria coluna de capacidade e a propria
    # ressalva fisica. Nada de texto unico para todas — foi exatamente o erro de 22/08.
    HRS      = cfg.get("hours_day", RC_REF_HOURS_DAY)
    HRS_TXT  = cfg.get("hours_text", f"{HRS} hours a day")
    AMT_SPEC = cfg.get("amount_spec")
    AMT_HEAD = cfg.get("amount_head", "")
    UNIT     = cfg.get("unit")
    prods = _unique_products(cat)
    withp, without = [], []
    for p in prods:
        w = _watts(p.get("specs") or {})
        if w:
            withp.append((p, w, _extraction_lpd(p.get("specs") or {}) if UNIT else None))
        else:
            without.append(p)
    if len(withp) < RC_CHART_MIN:
        return None
    withp.sort(key=lambda t: t[1])

    _eur = rc_eur
    # acrescimos so da tabela de aquecedores (04/11/2026); nas outras categorias tudo fica ""
    _ex = heater_ref_extras() if cat["category"] == "electric-heaters" else None
    _ex_html = _ex["html"] if _ex else ""
    _ex_faq = (f'<h2>Frequently asked questions</h2>{faq_html(_ex["faqs"])}') if _ex else ""

    def _amt(p):
        # aquecedores (04/11/2026): a coluna "Heater type" saia "—" em 20 de 25 linhas porque
        # so 5 anuncios tem o campo Type. Agora usa a mesma classificacao das paginas do grupo.
        if _ex:
            return HEATER_TYPE_LABEL[_heater_type(p)]
        return esc(str((p.get("specs") or {}).get(AMT_SPEC, "—"))) if AMT_SPEC else ""

    rows = []
    for p, w, lpd in withp:
        kw = w / 1000.0
        hr_day = kw * KWH_RATE
        hr_night = kw * KWH_RATE_NIGHT
        month = hr_day * HRS * 30
        per_l = (kw * 24 * KWH_RATE / lpd) if lpd else None
        cells = [f"<td><b>{esc(p['name'])}</b></td>", f"<td>{w_txt(w)} W</td>",
                 f"<td>{_eur(hr_day)}</td>", f"<td>{_eur(hr_night)}</td>",
                 f"<td>{_eur(month)}</td>"]
        if AMT_SPEC:
            cells.append(f"<td>{_amt(p)}</td>")
        if UNIT:
            cells.append(f"<td>{_eur(per_l) if per_l else '—'}</td>")
        rows.append("<tr>" + "".join(cells) + "</tr>")
    hcells = ["<th>Model</th>", "<th>Rated power</th>", "<th>Per hour (day)</th>",
              "<th>Per hour (night)</th>", f"<th>Per month at {HRS_TXT}</th>"]
    if AMT_SPEC:
        hcells.append(f"<th>{esc(AMT_HEAD)}</th>")
    if UNIT:
        hcells.append("<th>Per litre removed</th>")
    head = "<tr>" + "".join(hcells) + "</tr>"
    table = f'<div class="tbl-scroll"><table class="cmp">{head}{"".join(rows)}</table></div>'

    lo_p, lo_w, _ = withp[0]
    hi_p, hi_w, _ = withp[-1]
    lo_h, hi_h = lo_w / 1000.0 * KWH_RATE, hi_w / 1000.0 * KWH_RATE
    n_have, n_total = len(withp), len(prods)

    # tabela 2: modelos sem potencia publicada. Existem, e omiti-los seria escolher os dados.
    if without:
        miss_rows = "".join(
            f"<tr><td><b>{esc(p['name'])}</b></td>"
            f"{f'<td>{_amt(p)}</td>' if AMT_SPEC else ''}"
            f"<td>Not published by the manufacturer</td></tr>" for p in without)
        miss_table = (
            f"<h2>The {len(without)} models where we could not calculate a cost</h2>"
            f"<p>These {cfg['noun_pl']} are in our guides, but the manufacturer does not "
            f"publish a rated power figure for them, so there is no honest way to work out "
            f"a cost per hour. We would rather show the gap than fill it with an estimate "
            f"and present it as a measurement.</p>"
            f'<div class="tbl-scroll"><table class="cmp">'
            f"<tr><th>Model</th>{f'<th>{esc(AMT_HEAD)}</th>' if AMT_SPEC else ''}"
            f"<th>Rated power</th></tr>"
            f"{miss_rows}</table></div>")
    else:
        miss_table = ""

    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> {_ex["lead"] if _ex else ""}'
          f'At Ireland’s domestic day rate of about {_eur(KWH_RATE)}/kWh, the '
          f'{cfg["noun_pl"]} we track cost between {_eur(lo_h)} and {_eur(hi_h)} per hour '
          f'at full power — {_eur(lo_h * HRS * 30)} to '
          f'{_eur(hi_h * HRS * 30)} a month if you run one for '
          f'{HRS_TXT}. On a smart-meter night rate of about '
          f'{_eur(KWH_RATE_NIGHT)}/kWh the same run costs roughly half. These are ceilings: '
          f'{cfg["ceiling_short"]}</p>')

    guides = "".join(
        f'<a href="{pg["slug"]}.html">{esc(pg["h1"])} {ARROW}</a>' for pg in cat["pages"])
    # ponte para o artigo (a versao em prosa desta tabela), quando a categoria tem um
    _art = RC_ARTICLES.get(cat["category"])
    art_link = (f'<a href="{_art["slug"]}.html">{esc(_art["h1"])} {ARROW}</a>') if _art else ""
    if _ex:
        art_link += _ex["links"]

    per_unit_step = (f"""<li><strong>Cost per {cfg['unit']}</strong> = a full 24 hours at
rated power, divided by the rated daily extraction. It is the fairest way to compare a
thirsty 20 L machine against a frugal 6 L one, because the cheaper machine per hour
is not automatically the cheaper machine per litre.</li>""" if UNIT else "")
    unit_note_block = (f"<p><strong>The {cfg.get('unit_note_label', 'capacity')} figures are "
                       f"lab figures.</strong> {cfg['unit_note']}</p>"
                       if cfg.get("unit_note") else "")
    intro_tail = (f", per month and per {cfg['unit']}," if UNIT else " and per month")

    method = f"""
<h2>How these numbers are worked out</h2>
<p>The whole calculation is three numbers and one multiplication, and we would rather you
checked it than trusted it.</p>
<ol class="method">
<li><strong>Rated power</strong> — the wattage the manufacturer publishes for that exact
model. Not a category average, not a guess from a similar unit. {n_have} of the
{n_total} {cfg['noun_pl']} in our guides publish one; the other {n_total - n_have} are
listed separately, with no figure at all.</li>
<li><strong>Tariff</strong> — {_eur(KWH_RATE)} per kWh for the day rate and
{_eur(KWH_RATE_NIGHT)} per kWh for a typical smart-meter night rate, cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a> and published supplier standard rates,
July 2026. Your own unit rate is on your bill and may differ; the arithmetic below is easy
to redo with it.</li>
<li><strong>Cost per hour</strong> = rated watts &divide; 1,000 &times; the unit rate. A
{w_txt(lo_w)}&nbsp;W unit is {lo_w / 1000:.3f}&nbsp;kW, so {lo_w / 1000:.3f} &times;
{KWH_RATE:.2f} = {_eur(lo_h)} an hour.</li>
<li><strong>Cost per month</strong> = cost per hour &times; {HRS} hours &times; 30 days.
{HRS_TXT} is our assumption, not a measurement — scale it to how you actually run yours.</li>
{per_unit_step}
</ol>
<h2>Three things these numbers are not</h2>
<p><strong>They are not your bill.</strong> Every figure here is a ceiling: rated draw at
full power, multiplied out. {cfg['ceiling_note']} Either way, treat the table as the worst
case.</p>
{unit_note_block}
<p><strong>They do not include standing charges or VAT changes.</strong> The unit rate is the
marginal cost of running the appliance. Your standing charge is there whether the
{cfg['noun']} is plugged in or not.</p>
<h2>Using this table</h2>
<p>Free to quote, cite or reproduce with a link back to this page. If you are writing about
damp, heating or energy costs in Ireland and want the underlying figures, everything is on
this page — the rated wattages, the tariff, and the arithmetic — so the numbers can be
checked rather than taken on trust. Spot an error or a wattage we have wrong?
<a href="../contact.html">Tell us</a> and we will correct it.</p>
<h2>The guides these {cfg['noun_pl']} come from</h2>
<div class="related">{art_link}{guides}</div>{_ex_faq}
"""

    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › Running costs</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Method published in full</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{{MOD}}">{{MODLONG}}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{qa}
<p class="intro">Almost every {cfg['noun']} page online tells you which one to buy and none of
them tell you what it costs to keep switched on. This page is the other half: every
{cfg['noun']} we track, its rated power, and what that works out to per hour{intro_tail}
at Irish electricity prices — with the arithmetic shown so you can redo it with your own
unit rate.</p>
<h2>Running cost of every {cfg['noun']} we track</h2>
{table}
<p class="sources"><strong>Tariff source:</strong> {_eur(KWH_RATE)}/kWh day rate and
{_eur(KWH_RATE_NIGHT)}/kWh night rate, cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a> and published supplier standard rates, July
2026. {"Rated power is each manufacturer’s own published figure; the heater type comes from the product listing." if _ex else (f"Rated power{f' and {AMT_HEAD.lower()}' if AMT_SPEC else ''} are the manufacturers’" + chr(10) + "own published figures.")}</p>
{miss_table}{_ex_html}
{method}
"""
    key = f"{cat['category']}/{cfg['slug']}"
    pub, mod = page_dates(key, [
        cfg["h1"], cfg["title"], cfg["desc"], f"{KWH_RATE}|{KWH_RATE_NIGHT}|{HRS}",
        # o link para o artigo e conteudo visivel: se aparece, a pagina mudou. Entra na lista
        # SO quando existe — se entrasse sempre (como "" nas 3 categorias sem artigo), o
        # proprio separador "||" mudaria o hash delas e as marcaria como modificadas hoje
        # sem uma letra ter mudado no HTML. Mesmo bug de frescor falso de 22/08 e 29/08.
        ] + ([art_link] if art_link else []) + ([_ex["hash"]] if _ex else []) + [
        json.dumps([[p["name"], w, lpd] for p, w, lpd in withp], ensure_ascii=False),
        json.dumps([p["name"] for p in without], ensure_ascii=False)])
    body = body.replace("{MOD}", mod).replace(
        "{MODLONG}", datetime.date.fromisoformat(mod).strftime("%d %B %Y"))

    canonical = f"{DOMAIN}/{cat['category']}/{cfg['slug']}.html"
    dataset = {
        "@context": "https://schema.org", "@type": "Dataset",
        "name": f"Running cost of {len(withp)} {cfg['noun_pl']} at Irish electricity rates (2026)",
        "description": cfg["desc"], "url": canonical,
        "license": f"{DOMAIN}/about.html",
        "isAccessibleForFree": True, "inLanguage": "en-IE",
        "datePublished": pub, "dateModified": mod,
        "spatialCoverage": {"@type": "Country", "name": "Ireland"},
        "measurementTechnique": (f"Manufacturer-published rated power multiplied by a domestic "
                                 f"electricity unit rate of €{KWH_RATE:.2f}/kWh (day) and "
                                 f"€{KWH_RATE_NIGHT:.2f}/kWh (night), July 2026."),
        "variableMeasured": ["Rated power (W)", "Cost per hour (EUR)",
                             "Cost per month at 8 h/day (EUR)",
                             "Cost per litre of water extracted (EUR)"],
        "creator": {"@id": DOMAIN + "/#organization"},
        "publisher": {"@id": DOMAIN + "/#organization"}}
    webpage = {
        "@context": "https://schema.org", "@type": "WebPage", "@id": canonical,
        "url": canonical, "name": cfg["title"], "description": cfg["desc"],
        "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
        "author": author_schema(), "publisher": {"@id": DOMAIN + "/#organization"},
        "mainEntity": {"@id": canonical + "#dataset"},
        "speakable": {"@type": "SpeakableSpecification",
                      "cssSelector": [".quick-answer", "h1"]}}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": cat["name"],
         "item": f"{DOMAIN}/{cat['category']}/"},
        {"@type": "ListItem", "position": 3, "name": "Running costs", "item": canonical}]}
    dataset["@id"] = canonical + "#dataset"
    _faqpage = ({"@context": "https://schema.org", "@type": "FAQPage", "@id": canonical + "#faq",
                 "mainEntity": [{"@type": "Question", "name": f["q"], "acceptedAnswer": {"@type": "Answer", "text": f["a"]}}
                                for f in _ex["faqs"]]},) if _ex else ()
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (dataset, webpage, crumb) + _faqpage)
    out = page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld,
                     og_image=cat_og_image(cat["category"]))
    with open(os.path.join(OUT, cat["category"], cfg["slug"] + ".html"), "w",
              encoding="utf-8") as f:
        f.write(out)
    all_pages.append(f"{cat['category']}/{cfg['slug']}.html")
    print(f"  [ref] {canonical} — {len(withp)} with power, {len(without)} without")
    return f"{cat['category']}/{cfg['slug']}.html"

REF_PATHS = {}
for cat in CATS:
    _rp = rc_reference_page(cat)
    if _rp:
        REF_PATHS[cat["category"]] = _rp

# ---------------------------------------------------------------- artigo informacional
# Semana 3 da fila (secao 7 do plano, 05/09/2026). Por que um ARTIGO alem da tabela:
# a tabela responde "qual modelo custa quanto" — e uma referencia, por modelo. A busca real
# ("how much does a dehumidifier cost to run in Ireland") e uma pergunta unica com uma
# resposta em euros, e quem faz essa busca nao quer 12 linhas, quer um numero e o raciocinio.
# Sao intencoes diferentes, entao sao paginas diferentes; cada uma linka para a outra em
# prosa para que nem o leitor nem o Google fiquem em duvida sobre qual e qual.
#
# Regra de honestidade desta pagina: NENHUM numero vem de fora dos dados do proprio site.
# A comparacao com aquecedor usa as potencias reais da categoria electric-heaters, que ja
# estao verificadas aqui. Nao ha figura de secadora, de caldeira nem de "media irlandesa" —
# se nao esta nos dados, nao entra. O que falta e declarado como faltando.
def running_cost_article(cat):
    """Artigo informacional de custo de operacao. Devolve o caminho relativo ou None."""
    cfg = RC_ARTICLES.get(cat["category"])
    ref = RC_REF_PAGES.get(cat["category"])
    if not cfg or not ref:
        return None
    withp = []
    for p in _unique_products(cat):
        w = _watts(p.get("specs") or {})
        if w:
            withp.append((p, w, _extraction_lpd(p.get("specs") or {})))
    if len(withp) < RC_CHART_MIN:
        return None
    withp.sort(key=lambda t: t[1])
    HRS = ref.get("hours_day", RC_REF_HOURS_DAY)
    _eur = rc_eur

    lo_p, lo_w, lo_l = withp[0]
    hi_p, hi_w, hi_l = withp[-1]
    md_p, md_w, md_l = withp[(len(withp) - 1) // 2]
    md_kw = md_w / 1000.0
    # CONFERENCIA ADVERSARIAL (05/09): a faixa da resposta rapida nao pode comecar no mini de
    # 36 W. Ele e um aparelho de 0.3 L/dia — dizer "a partir de €0.01/hora" seria verdade
    # aritmetica e mentira pratica. A faixa cobre so as maquinas de tomada de verdade.
    mains = [t for t in withp if t[1] >= 100] or withp
    mn_w, mx_w = mains[0][1], mains[-1][1]
    tiny = [t for t in withp if t[1] < 100]

    def _row(p, w):
        kw = w / 1000.0
        return ("<tr>"
                f"<td><b>{esc(p['name'])}</b></td>"
                f"<td>{w_txt(w)} W</td>"
                f"<td>{_eur(kw * KWH_RATE)}</td>"
                f"<td>{_eur(kw * KWH_RATE_NIGHT * HRS)}</td>"
                f"<td>{_eur(kw * KWH_RATE * HRS * 30)}</td>"
                "</tr>")
    scen = ('<div class="tbl-scroll"><table class="cmp">'
            "<tr><th>Model</th><th>Rated power</th><th>One hour, day rate</th>"
            f"<th>{HRS} hours overnight, night rate</th>"
            f"<th>A month at {HRS} h/day, day rate</th></tr>"
            + _row(lo_p, lo_w) + _row(md_p, md_w) + _row(hi_p, hi_w)
            + "</table></div>")

    # O que muda mais a conta: trocar de modelo, ou mudar a hora em que ele roda.
    # CONFERENCIA ADVERSARIAL (05/09): a primeira versao comparava o modelo mediano com o de
    # menor potencia da categoria — 185 W contra 101 W. Nao e comparacao valida: o de 101 W
    # extrai 6 L/dia e o de 185 W extrai 12, entao "trocar" nao entrega o mesmo trabalho e a
    # economia anunciada era ficticia. A comparacao honesta e entre modelos com a MESMA
    # extracao nominal. Usamos o maior grupo de extracao igual.
    from collections import Counter
    _lgroups = Counter(l for _p, _w, l in withp if l)
    peer = []
    if _lgroups:
        _top_l = _lgroups.most_common(1)[0][0]
        peer = sorted([t for t in withp if t[2] == _top_l], key=lambda t: t[1])
    save_tariff = md_kw * (KWH_RATE - KWH_RATE_NIGHT) * HRS * 30

    # comparacao com aquecedor — potencias reais da nossa propria categoria, nao estimativa
    heat = CATS_BY_SLUG.get("electric-heaters")
    heat_block = ""
    if heat:
        hw = sorted(w for w in (_watts(p.get("specs") or {}) for p in _unique_products(heat)) if w)
        if hw:
            common = max(set(hw), key=hw.count)
            mins = md_kw * HRS / (common / 1000.0) * 60
            heat_block = f"""
<h2>Put next to a heater, it is not a big number</h2>
<p>The most common rating among the {len(hw)} electric heaters we track is
{w_txt(common)}&nbsp;W, and a heater converts essentially all of that into heat the whole
time it is on. That heater costs {_eur(common / 1000.0 * KWH_RATE)} an hour at the day rate.
The {w_txt(md_w)}&nbsp;W dehumidifier above costs {_eur(md_kw * KWH_RATE * HRS)} for a full
{HRS}-hour run — so a whole night of dehumidifying costs about the same as
<strong>{mins:.0f} minutes</strong> of that heater. That is the comparison worth holding on
to: on an Irish electricity bill a dehumidifier is a small, steady cost, and the heating is
where the money goes. See <a href="../electric-heaters/{RC_REF_PAGES['electric-heaters']['slug']}.html">what
every heater we track costs per hour</a> if you want the other half of that sum.</p>"""

    peer_block = ""
    if len(peer) >= 3:
        pl_p, pl_w, _ = peer[0]
        ph_p, ph_w, _ = peer[-1]
        save_model = (ph_w - pl_w) / 1000.0 * KWH_RATE * HRS * 30
        peer_block = f"""
<h2>When you run it is worth as much as which one you buy</h2>
<p>This is the part most buying guides skip. {len(peer)} of the {cfg['noun_pl'] if 'noun_pl' in cfg else 'dehumidifiers'} in our guides are rated at
exactly the same {peer[0][2]:g}&nbsp;L a day, so comparing those is fair — they are being
asked to do the same job. Their draw runs from {w_txt(pl_w)}&nbsp;W
({esc(pl_p['name'])}) to {w_txt(ph_w)}&nbsp;W ({esc(ph_p['name'])}), which over a month at
{ref.get('hours_text', f'{HRS} hours a day')} is
{_eur(pl_w / 1000.0 * KWH_RATE * HRS * 30)} against
{_eur(ph_w / 1000.0 * KWH_RATE * HRS * 30)}.</p>
<ul>
<li>Buying the most frugal of those instead of the thirstiest saves
<strong>{_eur(save_model)} a month</strong>.</li>
<li>Taking any one of them and moving the run onto a night rate saves
<strong>{_eur(save_tariff)} a month</strong> — worked on the {w_txt(md_w)}&nbsp;W machine
in the table above.</li>
</ul>
<p>In other words, the tariff you run it on is worth about as much as the best model choice
available to you, and switching to it costs nothing at all if your machine or your socket
has a timer. Neither number is large — which is the honest headline of this page.</p>"""

    per_l_rows = [(p, w, l, w / 1000.0 * 24 * KWH_RATE / l) for p, w, l in withp if l]
    per_l_block = ""
    if per_l_rows:
        cheap = min(per_l_rows, key=lambda t: t[3])
        dear = max(per_l_rows, key=lambda t: t[3])
        per_l_block = f"""
<h2>Cost per litre: the number that reorders the list</h2>
<p>Cost per hour rewards the smallest machine, which is not the same thing as the cheapest
machine. A unit that sips electricity but pulls very little water out of the air can cost
more per litre removed than a bigger one that does the job and switches off. On the
{len(per_l_rows)} models where the manufacturer publishes both a wattage and a rated
extraction, running flat out for 24 hours works out at
{_eur(cheap[3])} per litre for the {esc(cheap[0]['name'])} and {_eur(dear[3])} per litre for
the {esc(dear[0]['name'])} — a {dear[3] / cheap[3]:.1f}× spread that the per-hour column
does not show you.</p>
<p><strong>The catch, said plainly.</strong> Rated extraction is measured at around
30&nbsp;°C and 80% relative humidity. An Irish bedroom in November is nowhere near that, so
every machine here will remove less than its rating and your real cost per litre will be
higher than the figures above. We use the rated number because it is the one the
manufacturer publishes and you can check it — not because we think you will get it.</p>"""

    faqs = [
        ("Is it cheaper to run a dehumidifier at night?",
         f"Yes, if you are on a smart-meter tariff with a night rate. The same {HRS}-hour run "
         f"on the {w_txt(md_w)} W model above costs "
         f"{_eur(md_kw * KWH_RATE * HRS)} at the day rate and "
         f"{_eur(md_kw * KWH_RATE_NIGHT * HRS)} at a night rate of "
         f"{_eur(KWH_RATE_NIGHT)}/kWh. On a flat tariff the time of day changes nothing."),
        ("Does leaving a dehumidifier on all day cost a lot?",
         f"Twenty-four hours at full power on the {w_txt(md_w)} W model is "
         f"{_eur(md_kw * 24 * KWH_RATE)} at the day rate. That is the ceiling, not the bill: a "
         f"compressor model with a humidistat shuts the compressor off once the room reaches "
         f"its target humidity, so it spends much of the day drawing almost nothing."),
        ("Is a dehumidifier cheaper than heating the room?",
         f"On these figures, comfortably. The dehumidifier costs "
         f"{_eur(md_kw * KWH_RATE)} an hour at full draw; a typical 2 kW electric heater costs "
         f"{_eur(2 * KWH_RATE)}. They do different jobs, so this is not an either/or — but "
         f"drying the air is the cheap part of the problem."),
        ("Is a dehumidifier cheaper than a tumble dryer?",
         "We do not publish a figure for this, because we do not track tumble dryers and we "
         "will not put a number on the page that we have not verified. The sum is the same "
         "one used here, and you can do it: take the rated watts off the plate on the back of "
         "your dryer, divide by 1,000, multiply by your unit rate, and multiply by the length "
         "of a cycle."),
        ("Which dehumidifier is cheapest to run?",
         f"Of the {len(mains)} mains models where the manufacturer publishes a wattage, the "
         f"lowest draw is the {mains[0][0]['name']} at {w_txt(mn_w)} W "
         f"({_eur(mn_w / 1000.0 * KWH_RATE)} an hour) and the highest is the "
         f"{mains[-1][0]['name']} at {w_txt(mx_w)} W "
         f"({_eur(mx_w / 1000.0 * KWH_RATE)} an hour). Cheapest per hour is not the same as "
         f"cheapest per litre of water removed, which is the comparison that matters if the "
         f"two machines are not rated to pull out the same amount."),
    ]
    faq_block = ('<div class="guide">' + "".join(
        f"<details><summary>{esc(q)}</summary><p>{esc(a)}</p></details>" for q, a in faqs)
        + "</div>")

    guides = "".join(
        f'<a href="{pg["slug"]}.html">{esc(pg["h1"])} {ARROW}</a>' for pg in cat["pages"])

    tiny_txt = ((f' We also track {len(tiny)} sub-100&nbsp;W mini units, which cost less again '
                 f'but only pull out a fraction of a litre a day.') if len(tiny) > 1 else
                (f' We also track one sub-100&nbsp;W mini unit, which costs less again but only '
                 f'pulls out a fraction of a litre a day.')) if tiny else ""
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> '
          f'A mains dehumidifier costs between {_eur(mn_w / 1000.0 * KWH_RATE)} and '
          f'{_eur(mx_w / 1000.0 * KWH_RATE)} an hour to run at Ireland’s domestic day rate of '
          f'about {_eur(KWH_RATE)}/kWh, based on the rated power of the {len(mains)} models we '
          f'track that publish one.{tiny_txt} A typical {w_txt(md_w)}&nbsp;W unit run overnight for '
          f'{HRS} hours costs {_eur(md_kw * KWH_RATE * HRS)} on the day rate and '
          f'{_eur(md_kw * KWH_RATE_NIGHT * HRS)} on a night rate — roughly '
          f'{_eur(md_kw * KWH_RATE * HRS * 30)} a month if you run it every night. Those are '
          f'ceilings: the humidistat cuts the compressor once the room dries out.</p>')

    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(cfg['crumb'])}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Every figure worked from published wattages</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{{MOD}}">{{MODLONG}}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{qa}
<p class="intro">Dehumidifiers have a reputation in Ireland for being expensive to leave on.
This page works out whether that is true, using the wattage each manufacturer publishes and
the price of a unit of electricity here — with every step of the arithmetic shown, so you
can redo it with the rate on your own bill.</p>

<h2>The three numbers that decide your bill</h2>
<p>There is no fourth. A dehumidifier's running cost is its <strong>rated power</strong> in
kilowatts, multiplied by the <strong>hours</strong> you run it, multiplied by your
<strong>unit rate</strong> in euro per kWh.</p>
<ol class="method">
<li><strong>Rated power.</strong> The wattage on the plate. Of the {len(_unique_products(cat))}
dehumidifiers in our guides, {len(withp)} publish one; the rest do not, and we leave those
blank rather than estimate them.</li>
<li><strong>Unit rate.</strong> We use {_eur(KWH_RATE)}/kWh for the day rate and
{_eur(KWH_RATE_NIGHT)}/kWh for a typical smart-meter night rate, cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a> and published supplier standard rates, July
2026. Yours is on your bill.</li>
<li><strong>Hours.</strong> Ours is {ref.get('hours_text', f'{HRS} hours a day')} — an
assumption, not a measurement. Scale everything below to how you actually run yours.</li>
</ol>
<p>So a {w_txt(md_w)}&nbsp;W machine is {md_kw:.3f}&nbsp;kW, and {md_kw:.3f} &times;
{KWH_RATE:.2f} = {_eur(md_kw * KWH_RATE)} an hour. That is the whole calculation.</p>

<h2>What a night, and a month, actually cost</h2>
<p>Three machines from our guides — the lowest draw we have a figure for, a typical mid-range
unit, and the highest — run through the same sum.</p>
{scen}
<p class="sources"><strong>Tariff source:</strong> {_eur(KWH_RATE)}/kWh day rate and
{_eur(KWH_RATE_NIGHT)}/kWh night rate, cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a> and published supplier standard rates, July
2026. Rated power is each manufacturer's own published figure. The full table, for every
model we track, is on <a href="{ref['slug']}.html">{esc(ref['h1'])}</a>.</p>

{peer_block}
{per_l_block}
{heat_block}

<h2>What these figures are not</h2>
<p><strong>They are not your bill.</strong> Every number here is rated draw at full power,
multiplied out. {ref['ceiling_note']}</p>
<p><strong>They do not include your standing charge or VAT changes.</strong> The unit rate is
the marginal cost of switching the thing on. The standing charge is there either way.</p>
<p><strong>They are not a measurement.</strong> We have not put a plug-in energy monitor on
these machines. Everything above is published wattage and arithmetic, which is exactly why
we show the arithmetic — so you can check it rather than trust it. Spot a wattage we have
wrong? <a href="../contact.html">Tell us</a> and we will correct it.</p>

<h2>Frequently asked questions</h2>
{faq_block}

<div class="related"><h2>The full table, model by model</h2>
<a href="{ref['slug']}.html">{esc(ref['h1'])} {ARROW}</a></div>
<div class="related"><h2>Which dehumidifier to buy</h2>{guides}</div>
{cross_links_html(cat['category'], CATS_BY_SLUG)}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we
may earn an affiliate commission at no extra cost to you. Running costs on this page are
calculated from manufacturer-published rated power and are indicative, not measured.</p>
"""
    key = f"{cat['category']}/{cfg['slug']}"
    pub, mod = page_dates(key, [
        cfg["h1"], cfg["title"], cfg["desc"],
        f"{KWH_RATE}|{KWH_RATE_NIGHT}|{HRS}",
        json.dumps([[p["name"], w, l] for p, w, l in withp], ensure_ascii=False),
        json.dumps(faqs, ensure_ascii=False),
        heat_block, per_l_block, peer_block, qa])
    body = body.replace("{MOD}", mod).replace(
        "{MODLONG}", datetime.date.fromisoformat(mod).strftime("%d %B %Y"))

    canonical = f"{DOMAIN}/{cat['category']}/{cfg['slug']}.html"
    ref_url = f"{DOMAIN}/{cat['category']}/{ref['slug']}.html"
    article = {
        "@context": "https://schema.org", "@type": "Article", "@id": canonical + "#article",
        "headline": cfg["h1"], "description": cfg["desc"],
        "mainEntityOfPage": {"@type": "WebPage", "@id": canonical},
        "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
        "author": author_schema(), "publisher": {"@id": DOMAIN + "/#organization"},
        "image": cat_og_image(cat["category"]),
        "about": {"@type": "Thing", "name": "Dehumidifier running cost in Ireland"},
        "citation": {"@type": "Dataset", "@id": ref_url + "#dataset", "url": ref_url},
        "isBasedOn": ref_url}
    webpage = {
        "@context": "https://schema.org", "@type": "WebPage", "@id": canonical,
        "url": canonical, "name": cfg["title"], "description": cfg["desc"],
        "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
        "speakable": {"@type": "SpeakableSpecification",
                      "cssSelector": [".quick-answer", "h1"]}}
    faqpage = {
        "@context": "https://schema.org", "@type": "FAQPage",
        "@id": canonical + "#faq", "mainEntity": [
            {"@type": "Question", "name": q,
             "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": cat["name"],
         "item": f"{DOMAIN}/{cat['category']}/"},
        {"@type": "ListItem", "position": 3, "name": cfg["crumb"], "item": canonical}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (article, webpage, faqpage, crumb))
    out = page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld,
                     og_image=cat_og_image(cat["category"]))
    with open(os.path.join(OUT, cat["category"], cfg["slug"] + ".html"), "w",
              encoding="utf-8") as f:
        f.write(out)
    all_pages.append(f"{cat['category']}/{cfg['slug']}.html")
    print(f"  [article] {canonical}")
    return f"{cat['category']}/{cfg['slug']}.html"

for cat in CATS:
    running_cost_article(cat)

# ---------------------------------------------------------------- paginas do grupo de aquecedores (04/11/2026)
# Configuracao e regras em HEATER_TOPICS (la em cima). Cada pagina: resposta direta nas 2-3
# primeiras frases (.quick-answer, o trecho que o ChatGPT cita), tabela, FAQ curto, links para
# os 5 guias, para a tabela de referencia e para a outra pagina do grupo. Todo numero e conta.
def _heater_guides_html(cat):
    return "".join(f'<a href="{pg["slug"]}.html">{esc(pg["h1"])} {ARROW}</a>' for pg in cat["pages"])

def _heater_types_body(ms, cat, ref):
    k2 = 2.0
    hr2 = k2 * KWH_RATE
    lo = ms[0]
    by_t = {t: [m for m in ms if m["t"] == t] for t in HEATER_TYPE_ORDER}
    burst = k2 * 0.5 * KWH_RATE
    eve_flat = k2 * HEATER_EVENING_H * KWH_RATE
    eve_stat = k2 * HEATER_EVENING_H * HEATER_LOAD * KWH_RATE
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> At the same '
          f'wattage none of them is cheaper to run: an oil-filled radiator, a panel heater and a fan '
          f'heater all turn the electricity they use into heat, so a 2&nbsp;kW model of any type costs '
          f'{rc_eur(hr2)} an hour at full power on Ireland’s day rate of {_e2(KWH_RATE)}/kWh. '
          f'The cheapest to run is the lowest-wattage heater with a thermostat that still warms your '
          f'room. For a short burst a fan heater costs least; for a long evening an oil-filled radiator '
          f'or a panel heater with a thermostat usually does.</p>')
    same = "".join(f"<tr><td><b>{_kw(w)}</b></td>"
                   + "".join(f"<td>{rc_eur(w / 1000 * KWH_RATE)}</td>" for _t in HEATER_TYPE_ORDER)
                   + "</tr>" for w in (1000, 1500, 2000))
    same_tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Power</th>'
                + "".join(f"<th>{HEATER_TYPE_LABEL[t]}</th>" for t in HEATER_TYPE_ORDER)
                + f"</tr>{same}</table></div>")
    tip = [m for m in ms if "tip" in str((m["p"].get("specs") or {}).get("Safety", "")).lower()]
    ip = [m for m in ms if re.search(r"\bIP\d{2}\b", m["p"]["name"])]
    ex = {t: by_t[t][0] for t in HEATER_TYPE_ORDER if by_t[t]}
    faqs = [
        {"q": "Which type of electric heater is cheapest to run in Ireland?",
         "a": (f"Per hour, none: at the same wattage every type costs the same, {rc_eur(hr2)} an hour for "
               f"2 kW at {_e2(KWH_RATE)}/kWh. Over a whole evening, a thermostat-controlled oil-filled "
               f"radiator or panel heater usually costs less than a fan heater left running, because it "
               f"spends part of each hour switched off.")},
        {"q": "Do oil-filled radiators use less electricity?",
         "a": ("No. A 2 kW oil-filled radiator draws 2 kWh in an hour at full power, exactly like a 2 kW "
               "fan heater. It feels cheaper because the oil stores heat and the thermostat cycles, so "
               "over a long evening it is at full power for less of the time.")},
        {"q": "Is a fan heater expensive to run?",
         "a": (f"Not for short use: 30 minutes on a 2 kW fan heater costs {_e2(burst)}. It gets expensive "
               f"when it is left on all evening without a thermostat: {HEATER_EVENING_H} hours flat out is "
               f"{_e2(eve_flat)} at the day rate.")},
        {"q": "Which type of heater is safest?",
         "a": ("None should be left unattended near curtains, bedding or clothes, covered, or run from an "
               "extension lead. For long use, a thermostat-controlled oil-filled radiator or panel heater "
               "with overheat protection is the usual choice; a fan heater is best for short, supervised "
               "use. In a bathroom, use only a heater rated for it (an IP rating such as IP24).")},
    ]
    exs = "".join(f"<li><b>{HEATER_TYPE_LABEL[t]}:</b> {_hlink(m)}, {_kw(m['w'])}, "
                  f"{rc_eur(m['w'] / 1000 * KWH_RATE)} an hour at full power.</li>" for t, m in ex.items())
    tip_txt = (f" On a heater that stands on the floor, look for tip-over protection, which the {_hlink(tip[0])} lists in its specifications."
               if tip else "")
    ip_txt = (f" For a bathroom, use only a heater rated for it, like the {_hlink(ip[0])}." if ip else "")
    body = f"""
{qa}
<p class="intro">Ask which electric heater is cheapest to run and most answers point to oil-filled
radiators. That is half right. Below is what each type costs per hour at Irish electricity prices,
how quickly it heats, what it is good for and what to watch out for, using the {len(ms)} heaters
with a published power rating in our five buying guides.</p>
<h2>Oil vs panel vs fan heater at a glance</h2>
{heater_type_table(ms, price_col=True)}
<p class="sources"><strong>How the cost is worked out:</strong> rated power in kW &times; {_e2(KWH_RATE)}
per kWh (domestic day rate, cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a>, July 2026). Prices are indicative Amazon.ie prices
from our guides and change often.</p>
<h2>Same watts, same cost per hour</h2>
<p>Every electric heater turns essentially all of the electricity it draws into heat in the room.
No type makes more heat out of a kilowatt-hour than another, so at full power the cost per hour
depends only on the wattage:</p>
{same_tbl}
<p>The lowest-power heater in our guides is the {_hlink(lo)} at {_kw(lo['w'])}, which costs
{rc_eur(lo['w'] / 1000 * KWH_RATE)} an hour, but it suits a small room only. A low-wattage heater in
a room that is too big for it simply runs flat out and never gets the room warm.</p>
<h2>Where the real difference comes from</h2>
<p><strong>Short bursts: the fan heater wins.</strong> Thirty minutes on a 2&nbsp;kW fan heater costs
{_e2(burst)} and you feel the warm air almost at once. A 2&nbsp;kW oil-filled radiator uses the same
{_e2(burst)} in those 30 minutes, but much of that heat is still in the oil when you leave the room.</p>
<p><strong>Long evenings: the thermostat wins.</strong> A 2&nbsp;kW heater left on for
{HEATER_EVENING_H} hours at full power costs {_e2(eve_flat)} at the day rate. If a thermostat holds
it at full power for {HEATER_LOAD:.0%} of the time, the same evening costs {_e2(eve_stat)}. The
{HEATER_LOAD:.0%} figure is an assumption (the same one our <a href="../{CALC_SLUG}">running cost
calculator</a> uses), not a measurement; a well-insulated room needs less, a draughty one more.
Oil-filled radiators and panel heaters are built for this kind of steady use, and the oil keeps
releasing heat while the element is off.</p>
<p><strong>Night rate.</strong> On a smart-meter night rate of about {_e2(KWH_RATE_NIGHT)}/kWh, every
figure above roughly halves: 2&nbsp;kW costs {rc_eur(2 * KWH_RATE_NIGHT)} an hour.</p>
<h2>Examples from our guides</h2>
<ul>{exs}</ul>
<h2>Safety</h2>
<p>Oil-filled radiators and panel heaters get hot on the surface, so keep children and pets from
leaning on them. Fan heaters blow hot air, so keep them well clear of curtains, bedding and clothes.
Whatever the type, never cover a heater or dry clothes on it, plug it straight into a wall socket
rather than an extension lead, and switch it off when you leave the room.{tip_txt}{ip_txt}</p>
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>Which heater to buy</h2>{_heater_guides_html(cat)}</div>
"""
    return body, faqs

def _heater_bedroom_body(ms, cat, ref):
    wpm2 = {k: v for k, _lbl, v in CALC_INSUL}
    room = CALC_DEF["room"]
    need = room * wpm2["average"]
    fit = next((m for m in ms if m["w"] >= need), None)
    assert fit, "nenhum aquecedor cobre o quarto padrao"
    bl_cat = next(c for c in CATS if c["category"] == "electric-blankets")
    bl = sorted({_watts(p.get("specs") or {}) for pg in bl_cat["pages"] for p in pg["products"]} - {None})
    assert bl, "cobertores sem potencia"
    bl_lo, bl_hi = bl[0], bl[-1]
    bl_guide = bl_cat["pages"][0]
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> The cheapest way to '
          f'heat a bedroom in Ireland is a heater sized to the room, run on a thermostat and a timer. A '
          f'typical {room}&nbsp;m² bedroom in an averagely insulated house needs about {need:g}&nbsp;W, so a '
          f'{_kw(fit["w"])} heater such as the {esc(fit["p"]["name"])} costs at most '
          f'{rc_eur(fit["w"] / 1000 * KWH_RATE)} an hour at the day rate of {_e2(KWH_RATE)}/kWh, or '
          f'{rc_eur(fit["w"] / 1000 * KWH_RATE_NIGHT)} on a night rate. If you only need a warm bed, an '
          f'electric blanket at {bl_lo:g}–{bl_hi:g}&nbsp;W costs {rc_eur(bl_lo / 1000 * KWH_RATE)}–'
          f'{rc_eur(bl_hi / 1000 * KWH_RATE)} an hour.</p>')
    opts = [("Electric underblanket", bl_lo, bl_hi,
             f'<a href="../electric-blankets/{bl_guide["slug"]}.html">{esc(bl_guide["h1"])}</a>')]
    # 07/11/2026: Warmlite 650W (eht-006 antigo) e MYLEK 1kW (eht-007) sairam por falta de estoque;
    # eht-006 agora e o Purus 600W e o painel Wi-Fi e o Devola (eht-003).
    # 11/11/2026: Purus 600W (eht-006) saiu sem estoque; a lista pula ids ausentes.
    for pid in ("eht-006", "eht-003", "eht-001", "eht-012"):
        m = next((x for x in ms if x["p"]["id"] == pid), None)
        if m is None:
            continue
        opts.append((HEATER_TYPE_LABEL[m["t"]], m["w"], m["w"], _hlink(m)))
    rows = ""
    for lbl, lo, hi, link in opts:
        def rng(f, fmt):
            a, b = lo / 1000 * f, hi / 1000 * f
            return fmt(a) if lo == hi else f"{fmt(a)}–{fmt(b)}"
        pw = _kw(lo) if lo == hi else f"{lo:g}–{hi:g} W"
        rows += (f"<tr><td><b>{lbl}</b><br><small>{link}</small></td><td>{pw}</td>"
                 f"<td>{rng(KWH_RATE, rc_eur)}</td><td>{rng(KWH_RATE_NIGHT, rc_eur)}</td>"
                 f"<td>{rng(KWH_RATE, _e2)}</td><td>{rng(KWH_RATE_NIGHT * 8, _e2)}</td></tr>")
    opt_tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Option</th><th>Power</th>'
               '<th>Per hour (day)</th><th>Per hour (night)</th><th>1-hour warm-up before bed (day)</th>'
               f'<th>8 hours overnight, flat out (night rate)</th></tr>{rows}</table></div>')
    srows = ""
    for rm in (9, 12, 15):
        cells = ""
        for _k, _lbl, v in CALC_INSUL:
            n = rm * v
            f = next((m for m in ms if m["w"] >= n), None)
            cells += (f"<td>{n:g}&nbsp;W<br><small>{_kw(f['w'])} heater: {rc_eur(f['w'] / 1000 * KWH_RATE)}/hour</small></td>"
                      if f else f"<td>{n:g}&nbsp;W</td>")
        srows += f"<tr><td><b>{rm}&nbsp;m²</b></td>{cells}</tr>"
    size_tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Bedroom</th>'
                + "".join(f"<th>{esc(lbl)}</th>" for _k, lbl, _v in CALC_INSUL)
                + f"</tr>{srows}</table></div>")
    eve = fit["w"] / 1000 * KWH_RATE
    fit_txt = _kw(fit["w"]).replace(" ", " ")
    faqs = [
        {"q": "What size heater do I need for a bedroom?",
         "a": (f"Roughly {wpm2['average']} W per square metre in an averagely insulated Irish house, "
               f"{wpm2['poor']} W in a draughty older one and {wpm2['good']} W in a well-insulated one. "
               f"A {room} m² bedroom therefore needs about {room * wpm2['good']:g}–{room * wpm2['poor']:g} W.")},
        {"q": "Is an electric blanket cheaper than a heater?",
         "a": (f"Much cheaper, if what you want is a warm bed. An underblanket at {bl_lo:g}–{bl_hi:g} W costs "
               f"{rc_eur(bl_lo / 1000 * KWH_RATE)}–{rc_eur(bl_hi / 1000 * KWH_RATE)} an hour, against "
               f"{rc_eur(eve)} for a {fit_txt} heater. It warms the bed, not the room.")},
        {"q": "Is it safe to leave a heater on overnight in a bedroom?",
         "a": ("Use a heater with a thermostat, a timer and overheat protection, keep it well clear of "
               "bedding and curtains, plug it into a wall socket rather than an extension lead and never "
               "cover it. A timer that switches it off after you fall asleep is cheaper and safer than "
               "leaving it on all night.")},
        {"q": "Is a night rate worth it for heating a bedroom?",
         "a": (f"If you have a smart meter on a time-of-use tariff, yes: eight hours of a 1 kW heater costs "
               f"{_e2(8 * KWH_RATE_NIGHT)} at {_e2(KWH_RATE_NIGHT)}/kWh against {_e2(8 * KWH_RATE)} at the "
               f"day rate of {_e2(KWH_RATE)}/kWh. Check the hours of your night rate on your bill.")},
    ]
    o_oil = min((m for m in ms if m["t"] == "oil"), key=lambda m: m["w"])
    o_pan, o_fan = _by_id(ms, "eht-003"), _by_id(ms, "eht-001")
    body = f"""
{qa}
<p class="intro">Heating a bedroom is a different job from heating a living room: you want it warm
for an hour before bed and maybe first thing in the morning, not all day. That changes which option
is cheapest. Below are the real options with their cost per hour at Irish electricity prices, how
big a heater a bedroom needs, and the habits that cut the bill.</p>
<h2>What each option costs</h2>
{opt_tbl}
<p class="sources"><strong>How the cost is worked out:</strong> rated power in kW &times;
{_e2(KWH_RATE)} per kWh (day) or {_e2(KWH_RATE_NIGHT)} per kWh (smart-meter night rate),
cross-checked against <a href="https://www.seai.ie/data-and-insights/seai-statistics/prices"
rel="nofollow noopener" target="_blank">SEAI energy price statistics</a>, July 2026. Power figures
are the manufacturers’ published ratings. Every figure is a ceiling at full power; a thermostat
brings it down.</p>
<h2>How big a heater does a bedroom need?</h2>
<p>A heater that is too small runs flat out and never gets the room warm; one that is far too big
is fine on a thermostat but costs more to buy. Our sizing rule is the same one our
<a href="../{CALC_SLUG}">running cost calculator</a> uses: watts per square metre of floor,
depending on how well the house holds heat. Under each figure is the smallest heater size in our
guides that covers it and what it costs per hour at full power.</p>
{size_tbl}
<h2>Five habits that cut the cost</h2>
<ol class="method">
<li><strong>Warm the room, then let the thermostat take over.</strong> One hour on a
{_kw(fit['w'])} heater before bed costs at most {_e2(eve)}. After that, a thermostat keeps it
topped up instead of running flat out.</li>
<li><strong>Use the timer.</strong> Set it to switch off after you fall asleep and on again before
the alarm. Eight hours flat out on the same heater would cost {_e2(eve * 8)} at the day rate.</li>
<li><strong>Use the night rate if you have one.</strong> On a smart meter with a night rate of about
{_e2(KWH_RATE_NIGHT)}/kWh, every hour costs roughly half.</li>
<li><strong>Close the door and the curtains.</strong> The smaller the space you heat, the less
power you need.</li>
<li><strong>Warm the bed, not the room.</strong> If the room temperature does not bother you, an
electric underblanket does the job for a fraction of the cost. See our
<a href="../electric-blankets/{bl_guide['slug']}.html">electric blanket guide</a>.</li>
</ol>
<h2>Which heater suits a bedroom</h2>
<p>An <strong>oil-filled radiator</strong> is quiet and gives steady heat, so it suits a bedroom
you heat for hours; the {_hlink(o_oil)} ({_kw(o_oil['w'])}) is the smallest oil-filled radiator in
our guides. A slim <strong>panel heater</strong> with Wi-Fi control, like the {_hlink(o_pan)}
({_kw(o_pan['w'])}), can be switched on from your phone before you go up. A <strong>fan or ceramic heater</strong> such as the {_hlink(o_fan)}
({_kw(o_fan['w'])}) warms the room fastest, but it makes noise and is best switched off before you
sleep. The full comparison is in <a href="{HEATER_TOPICS[0]['slug']}.html">oil-filled radiator vs
panel heater vs fan heater</a>.</p>
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>Which heater to buy</h2>{_heater_guides_html(cat)}</div>
"""
    return body, faqs

def heater_topic_page(cfg):
    cat = next(c for c in CATS if c["category"] == "electric-heaters")
    ref = RC_REF_PAGES["electric-heaters"]
    ms = _heater_models()
    if cfg["kind"] == "types":
        inner, faqs = _heater_types_body(ms, cat, ref)
    elif cfg["kind"] == "safety":
        inner, faqs = _heater_safety_body(ms, cat, ref)
    elif cfg["kind"] == "office":
        inner, faqs = _heater_office_body(ms, cat, ref)
    else:
        inner, faqs = _heater_bedroom_body(ms, cat, ref)
    # links cruzados entre as paginas do grupo (fora do hash: e navegacao, nao conteudo)
    group = ("".join(f'<a href="{t["slug"]}.html">{esc(t["hub_text"])} {ARROW}</a>'
                     for t in HEATER_TOPICS if t["slug"] != cfg["slug"])
             + f'<a href="{ref["slug"]}.html">{esc(ref["h1"])} {ARROW}</a>'
             + f'<a href="../{CALC_SLUG}">Heater running cost calculator {ARROW}</a>')
    key = f"electric-heaters/{cfg['slug']}"
    pub, mod = page_dates(key, [cfg["h1"], cfg["title"], cfg["desc"], inner])
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(cfg['crumb'])}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Method published in full</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{inner}<div class="related"><h2>More on heating and running costs</h2>{group}</div>
{cross_links_html(cat['category'], CATS_BY_SLUG)}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we
may earn an affiliate commission at no extra cost to you. Running costs on this page are
calculated from manufacturer-published rated power and are indicative, not measured.</p>
"""
    canonical = f"{DOMAIN}/electric-heaters/{cfg['slug']}.html"
    ref_url = f"{DOMAIN}/electric-heaters/{ref['slug']}.html"
    article = {
        "@context": "https://schema.org", "@type": "Article", "@id": canonical + "#article",
        "headline": cfg["h1"], "description": cfg["desc"],
        "mainEntityOfPage": {"@type": "WebPage", "@id": canonical},
        "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
        "author": author_schema(), "publisher": {"@id": DOMAIN + "/#organization"},
        "image": cat_og_image("electric-heaters"),
        "about": {"@type": "Thing", "name": cfg["crumb"]},
        "citation": {"@type": "Dataset", "@id": ref_url + "#dataset", "url": ref_url},
        "isBasedOn": ref_url}
    webpage = {
        "@context": "https://schema.org", "@type": "WebPage", "@id": canonical,
        "url": canonical, "name": cfg["title"], "description": cfg["desc"],
        "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
        "speakable": {"@type": "SpeakableSpecification", "cssSelector": [".quick-answer", "h1"]}}
    faqpage = {
        "@context": "https://schema.org", "@type": "FAQPage", "@id": canonical + "#faq",
        "mainEntity": [{"@type": "Question", "name": f["q"],
                        "acceptedAnswer": {"@type": "Answer", "text": f["a"]}} for f in faqs]}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": cat["name"], "item": f"{DOMAIN}/electric-heaters/"},
        {"@type": "ListItem", "position": 3, "name": cfg["crumb"], "item": canonical}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (article, webpage, faqpage, crumb))
    out = page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld,
                     og_image=cat_og_image("electric-heaters"))
    with open(os.path.join(OUT, "electric-heaters", cfg["slug"] + ".html"), "w", encoding="utf-8") as f:
        f.write(out)
    all_pages.append(f"electric-heaters/{cfg['slug']}.html")
    print(f"  [heater-topic] {canonical}")

for _ht in HEATER_TOPICS:
    heater_topic_page(_ht)

def drying_page():
    cfg = DRYING
    cat = CATS_BY_SLUG[cfg["cat"]]
    ref = RC_REF_PAGES[cfg["cat"]]
    guide = next(pg for pg in cat["pages"] if pg["slug"] == "best-dehumidifiers-drying-clothes-ireland")
    airer = CATS_BY_SLUG["heated-airers"]["pages"][0]
    ms = sorted(((w, p) for p, w in ((p, _watts(p.get("specs") or {})) for p in guide["products"]) if w),
                key=lambda t: t[0])
    if not ms:
        return
    def c(kwh, r=KWH_RATE):
        return f"€{kwh * r:.2f}"
    lo, hi = ms[0][0] / 1000 * DRY_HOURS, ms[-1][0] / 1000 * DRY_HOURS
    air = AIRER_W / 1000 * DRY_HOURS
    def rng(r):
        return c(lo, r) if c(lo, r) == c(hi, r) else f"{c(lo, r)}–{c(hi, r)}"
    N = KWH_RATE_NIGHT
    rows = [("Unheated clothes airer, window open", "0", "€0.00", "€0.00", "Outside, if the room is ventilated")]
    rows += [(f'{esc(p["name"])} ({w_txt(w)}&nbsp;W)', f"{w / 1000 * DRY_HOURS:.2f}", c(w / 1000 * DRY_HOURS),
              c(w / 1000 * DRY_HOURS, N), "Into the tank") for w, p in ms]
    rows += [("Heat pump tumble dryer", f"{DRYER_HP_KWH:.1f}", c(DRYER_HP_KWH), c(DRYER_HP_KWH, N), "Into the dryer’s tank or drain"),
             (f"Heated airer ({AIRER_W}&nbsp;W example)", f"{air:.2f}", c(air), c(air, N), "Into the room"),
             (f"Heated airer plus the {w_txt(ms[-1][0])}&nbsp;W dehumidifier", f"{air + hi:.2f}", c(air + hi), c(air + hi, N), "Into the tank"),
             ("Vented or heated-element condenser dryer", f"{DRYER_OLD_KWH:.1f}", c(DRYER_OLD_KWH), c(DRYER_OLD_KWH, N), "Outside, or into the dryer’s tank")]
    tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Method</th><th>kWh per load</th><th>Day rate</th>'
           '<th>Night rate</th><th>Where the water goes</th></tr>'
           + "".join(f"<tr><td><b>{a}</b></td><td>{b}</td><td>{d}</td><td>{e}</td><td>{f}</td></tr>" for a, b, d, e, f in rows)
           + "</table></div>")
    picks = "".join(f'<li><a href="{guide["slug"]}.html#{p["id"]}">{esc(p["name"])}</a>: {esc(p["specs"].get("Extraction", ""))}, '
                    f'{esc(p["specs"].get("Noise", ""))}, about €{product_price(p)}, rated {p["rating"]}/5 by owners.</li>'
                    for p in guide["products"] if not stock_state(p))
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> After an airer beside an open window, '
          f'the cheapest way to dry clothes indoors in Ireland without making the house damp is a dehumidifier next to a '
          f'plain clothes airer in a small closed room: {rng(KWH_RATE)} a load at {_e2(KWH_RATE)}/kWh for an '
          f'{DRY_HOURS}-hour run, or {rng(N)} on a night rate. A heat pump tumble dryer costs about the same '
          f'({c(DRYER_HP_KWH)}) and is much faster. An older vented or condenser dryer costs about {c(DRYER_OLD_KWH)} a load.</p>')
    save = (DRYER_OLD_KWH - hi) * KWH_RATE
    faqs = [
        {"q": "Is it cheaper to dry clothes with a dehumidifier or a tumble dryer?",
         "a": (f"It depends on the dryer. At {_e2(KWH_RATE)}/kWh, {DRY_HOURS} hours on the dehumidifiers we list costs {rng(KWH_RATE)} at "
               f"most, against about {c(DRYER_OLD_KWH)} a cycle for a vented or heated-element condenser dryer and about "
               f"{c(DRYER_HP_KWH)} for a heat pump dryer. If you already own a heat pump dryer, a dehumidifier will not save you much electricity.")},
        {"q": "Is a heated airer or a dehumidifier better for drying clothes?",
         "a": (f"In a damp house, the dehumidifier. A {AIRER_W} W heated airer uses more electricity over the same {DRY_HOURS} hours "
               f"({c(air)} against {rng(KWH_RATE)}) and leaves the water in the room air. The dehumidifier collects it. "
               "Using both together in a closed room costs more per load but is the quickest option without a tumble dryer.")},
        {"q": "Does drying clothes indoors cause mould?",
         "a": ("It can. SEAI's guidance on older buildings lists washing and drying clothes among the activities that push up indoor "
               "humidity, and says persistent high humidity can lead to condensation and mould, especially in poorly ventilated or "
               "unheated rooms. Open a window, run the extractor, or collect the water with a dehumidifier.")},
        {"q": "Which room is best for drying clothes indoors?",
         "a": ("The smallest heated room you can close: a bathroom, box room or utility room. Keep the door shut so the moisture does not "
               "spread. With a dehumidifier keep the window shut too; without one, keep it open.")},
    ]
    inner = f"""
{qa}
<p class="intro">There are four realistic ways to dry washing in an Irish winter: an airer by a window, a heated
airer, a dehumidifier beside an airer, or a tumble dryer. This page puts them side by side on the two things
that matter, what a load costs and where the water ends up.</p>
<h2>Cost per load, method by method</h2>
{tbl}
<p class="sources"><strong>How this is worked out:</strong> kWh &times; {_e2(KWH_RATE)} (day) or {_e2(N)} (smart-meter night
rate), cross-checked against <a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener"
target="_blank">SEAI energy price statistics</a>, July 2026. Tumble dryer figures are the
<a href="{DRYER_SRC}" rel="nofollow noopener" target="_blank">European Commission’s averages per cycle</a> for 2020.
Dehumidifiers are the maker’s rated power for {DRY_HOURS} hours, and the {AIRER_W}&nbsp;W airer is an example for the same
{DRY_HOURS} hours: our assumption, not a test. A small load finishes sooner; towels and jeans take longer.</p>
<h2>Which one should you choose?</h2>
<ul>
<li><strong>You have an older vented or condenser dryer.</strong> A dehumidifier beside an airer saves at least {_e2(save)} a load
on the day rate. At four loads a week that is about {_e2(save * 4 * 52 / 12)} a month, and it also deals with damp in the rest of the house.</li>
<li><strong>You have a heat pump dryer.</strong> Use it. It costs about the same per load as a dehumidifier and takes less time.</li>
<li><strong>The house is already damp or the windows stream.</strong> Choose the dehumidifier. A heated airer on its own adds
the water in your washing to the room.</li>
<li><strong>The house is dry and you only need to speed up an airer.</strong> A heated airer is the simplest option; see our
<a href="../heated-airers/{airer['slug']}.html">heated clothes airer guide</a>, and keep a window open while it runs.</li>
</ul>
<h2>Why the water matters as much as the cost</h2>
<p>Everything that evaporates from your washing goes into the air of the room. SEAI’s
<a href="https://seai.ie/documents/Energy_Efficiency_in_Traditional_Buildings.pdf" rel="nofollow noopener" target="_blank">guidance
on traditional buildings</a> (section 2.3.1) names clothes washing and drying as a source of indoor humidity, and says mould can
start on a surface within three to five days at around 80% relative humidity. It usually shows first in cold corners and
behind curtains and furniture. That is the case for collecting the water or ventilating it away, whichever method you use.
If you have mould already, start with our <a href="best-dehumidifiers-mould-damp-ireland.html">guide to dehumidifiers for mould and damp</a>.</p>
<h2>How to set up the room</h2>
<ol class="method">
<li><strong>Spin again.</strong> A second fast spin takes out water for very little electricity, and everything after it is quicker.</li>
<li><strong>Use the smallest heated room with a door.</strong> Compressor dehumidifiers lose output in cold rooms, so avoid an unheated garage.</li>
<li><strong>Leave gaps.</strong> Air has to move between the clothes. Two half-full airers beat one packed one.</li>
<li><strong>Point the dehumidifier’s outlet at the airer</strong> and use laundry mode if it has one. Door and window shut.</li>
<li><strong>Run it on the night rate</strong> if you have a smart meter, and empty the tank before you start.</li>
</ol>
<h2>Dehumidifiers that suit laundry</h2>
<ul>{picks}</ul>
<p>The full comparison, with pros, cons and links to Amazon.ie, is in our
<a href="{guide['slug']}.html">guide to the best dehumidifiers for drying clothes</a>.</p>
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>Keep reading</h2><a href="{guide['slug']}.html">{esc(guide['h1'])} {ARROW}</a><a href="../heated-airers/{airer['slug']}.html">{esc(airer['h1'])} {ARROW}</a><a href="{ref['slug']}.html">{esc(ref['h1'])} {ARROW}</a><a href="../{CALC_SLUG}">Running cost calculator {ARROW}</a></div>
"""
    # precos ao vivo fora do hash: mudam todo dia sem a pagina ter mudado
    key = f"{cfg['cat']}/{cfg['slug']}"
    pub, mod = page_dates(key, [cfg["h1"], cfg["title"], cfg["desc"], inner.replace(picks, "|".join(p["asin"] for p in guide["products"]))])
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(cfg['crumb'])}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Method published in full</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{inner}{cross_links_html(cat['category'], CATS_BY_SLUG)}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we
may earn an affiliate commission at no extra cost to you. Costs on this page are calculated from published
power and energy figures and are indicative, not measured.</p>
"""
    canonical = f"{DOMAIN}/{key}.html"
    base = {"@context": "https://schema.org", "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod}
    ld = [{**base, "@type": "Article", "@id": canonical + "#article", "headline": cfg["h1"], "description": cfg["desc"],
           "mainEntityOfPage": {"@type": "WebPage", "@id": canonical}, "author": author_schema(),
           "publisher": {"@id": DOMAIN + "/#organization"}, "image": cat_og_image(cfg["cat"]),
           "citation": [DRYER_SRC, "https://seai.ie/documents/Energy_Efficiency_in_Traditional_Buildings.pdf"]},
          {**base, "@type": "WebPage", "@id": canonical, "url": canonical, "name": cfg["title"], "description": cfg["desc"],
           "speakable": {"@type": "SpeakableSpecification", "cssSelector": [".quick-answer", "h1"]}},
          {"@context": "https://schema.org", "@type": "FAQPage", "@id": canonical + "#faq", "mainEntity": [
              {"@type": "Question", "name": f["q"], "acceptedAnswer": {"@type": "Answer", "text": f["a"]}} for f in faqs]},
          {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
              {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
              {"@type": "ListItem", "position": 2, "name": cat["name"], "item": f"{DOMAIN}/{cfg['cat']}/"},
              {"@type": "ListItem", "position": 3, "name": cfg["crumb"], "item": canonical}]}]
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>' for x in ld)
    with open(os.path.join(OUT, cfg["cat"], cfg["slug"] + ".html"), "w", encoding="utf-8") as f:
        f.write(page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld, og_image=cat_og_image(cfg["cat"])))
    all_pages.append(f"{key}.html")
    print(f"  [drying] {canonical}")

drying_page()

# ---------------------------------------------------------------- condensacao e mofo (19/12/2026)
# Backlog de janeiro adiantado (pico de umidade no inverno). Fatos: SEAI, Energy Efficiency in
# Traditional Buildings, secao 2.3.1 (lida em 19/12/2026). Custos: watts dos cards do guia de mofo x horas x tarifa.
def mould_page():
    cfg = MOULD
    cat = CATS_BY_SLUG[cfg["cat"]]
    ref = RC_REF_PAGES[cfg["cat"]]
    guide = next(pg for pg in cat["pages"] if pg["slug"] == "best-dehumidifiers-mould-damp-ireland")
    instock = [p for p in guide["products"] if not stock_state(p)]
    ms = sorted(((w, p) for p, w in ((p, _watts(p.get("specs") or {})) for p in instock) if w), key=lambda t: t[0])
    if not ms:
        return
    N = KWH_RATE_NIGHT
    def month(w, r=KWH_RATE):
        return w / 1000 * MOULD_HOURS * MOULD_DAYS * r
    lo, hi = ms[0][0], ms[-1][0]
    def rng(r):
        a, b = f"€{month(lo, r):.2f}", f"€{month(hi, r):.2f}"
        return a if a == b else f"{a}–{b}"
    rows = "".join(f'<tr><td><b><a href="{guide["slug"]}.html#{p["id"]}">{esc(p["name"])}</a></b></td><td>{w_txt(w)}&nbsp;W</td>'
                   f'<td>€{w / 1000 * MOULD_HOURS * KWH_RATE:.2f}</td><td>€{month(w):.2f}</td><td>€{month(w, N):.2f}</td></tr>'
                   for w, p in ms)
    tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Dehumidifier</th><th>Rated power</th>'
           f'<th>{MOULD_HOURS} h, day rate</th><th>Month, day rate</th><th>Month, night rate</th></tr>' + rows + '</table></div>')
    picks = "".join(f'<li><a href="{guide["slug"]}.html#{p["id"]}">{esc(p["name"])}</a>: {esc((p.get("specs") or {}).get("Extraction", ""))}, '
                    f'about €{product_price(p)}, rated {p["rating"]}/5 by owners.</li>' for p in instock)
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> Condensation turns into mould when a '
          f'surface stays damp. SEAI says mould can be expected within 3–5 days where a surface reaches 80% relative humidity, '
          f'and that humidity can usually be kept down with adequate heating and appropriate ventilation. Where that is not '
          f'enough, a dehumidifier collects the water: running one of our mould picks {MOULD_HOURS} hours a day costs about '
          f'{rng(KWH_RATE)} a month at {_e2(KWH_RATE)}/kWh, or {rng(N)} on a night rate.</p>')
    faqs = [
        {"q": "What causes condensation and mould in Irish homes?",
         "a": ("Moisture from everyday activities meeting cold surfaces. SEAI's guidance names cooking, showers and washing or "
               "drying clothes as activities that raise indoor humidity, and says persistent high humidity can lead to condensation "
               "and mould, especially in poorly ventilated or unheated parts of a building.")},
        {"q": "How quickly does mould grow?",
         "a": "SEAI says mould growth can be expected within 3 to 5 days where a surface reaches 80% relative humidity."},
        {"q": "Does a dehumidifier stop mould?",
         "a": ("It removes the moisture mould needs, which helps most in rooms you cannot heat or ventilate well. It does not "
               "remove mould that is already there, and it does not fix a leak, a broken gutter or rising damp.")},
        {"q": "How much does it cost to run a dehumidifier for damp?",
         "a": (f"For the machines in our mould guide, {MOULD_HOURS} hours a day for a month costs about {rng(KWH_RATE)} at "
               f"{_e2(KWH_RATE)}/kWh, or {rng(N)} on a smart-meter night rate. The figures use each maker's rated power.")},
    ]
    inner = f"""
{qa}
<p class="intro">Black spots in the corner of a bedroom ceiling, streaming windows in the morning, a musty smell
behind the wardrobe: in an Irish winter these usually start with condensation. This page sets out why it happens,
the steps that deal with it, and what a dehumidifier costs to run if you need one.</p>
<h2>Why condensation becomes mould</h2>
<p>SEAI’s <a href="{MOULD_SRC}" rel="nofollow noopener" target="_blank">guidance on traditional buildings</a>
(section 2.3.1) says high relative humidity can come from any activity that produces moisture, naming cooking,
showers and washing or drying clothes. Persistent high humidity can lead to condensation and mould, especially in
poorly ventilated or unheated rooms, and mould can be expected within 3–5 days where a surface reaches 80% relative
humidity. Condensation forms where a surface reaches 100%, which is why it shows first on cold glass, outside walls
and corners behind furniture.</p>
<h2>What to do, in order</h2>
<ol class="method">
<li><strong>Find a leak first.</strong> Damp from a leaking gutter, a cracked sill or defective render is not condensation, and no dehumidifier will fix it.</li>
<li><strong>Ventilate at the source.</strong> Use the extractor or open a window while cooking, showering and drying clothes, and keep the door of that room shut.</li>
<li><strong>Heat the cold rooms.</strong> SEAI notes that humidity can usually be regulated with adequate heating and appropriate ventilation; an unheated room stays damp.</li>
<li><strong>Measure.</strong> SEAI says humidity detectors help identify rooms at risk. A cheap hygrometer tells you which room needs attention.</li>
<li><strong>Collect the water where that is not enough.</strong> Run a dehumidifier in the worst room with the door and windows shut, ideally on the night rate.</li>
</ol>
<h2>What a dehumidifier costs to run for damp</h2>
{tbl}
<p class="sources"><strong>How this is worked out:</strong> the maker’s rated power &times; {MOULD_HOURS} hours a day &times;
{MOULD_DAYS} days &times; {_e2(KWH_RATE)} (day) or {_e2(N)} (smart-meter night rate), cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener" target="_blank">SEAI energy
price statistics</a>, July 2026. A machine with a humidistat switches its compressor off once the room is dry, so real use is
usually lower. Our assumption, not a test.</p>
<h2>Dehumidifiers for mould and damp</h2>
<ul>{picks}</ul>
<p>The full comparison, with pros, cons and links to Amazon.ie, is in our
<a href="{guide['slug']}.html">guide to the best dehumidifiers for mould and damp</a>. If the damp comes from drying washing
indoors, see <a href="{DRYING['slug']}.html">the cheapest way to dry clothes indoors</a>.</p>
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>Keep reading</h2><a href="{guide['slug']}.html">{esc(guide['h1'])} {ARROW}</a><a href="{DRYING['slug']}.html">{esc(DRYING['h1'])} {ARROW}</a><a href="{ref['slug']}.html">{esc(ref['h1'])} {ARROW}</a><a href="../{CALC_SLUG}">Running cost calculator {ARROW}</a></div>
"""
    key = f"{cfg['cat']}/{cfg['slug']}"
    pub, mod = page_dates(key, [cfg["h1"], cfg["title"], cfg["desc"], inner.replace(picks, "|".join(p["asin"] for p in instock))])
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(cfg['crumb'])}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Method published in full</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{inner}{cross_links_html(cat['category'], CATS_BY_SLUG)}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we
may earn an affiliate commission at no extra cost to you. Costs on this page are calculated from published
power and energy figures and are indicative, not measured.</p>
"""
    canonical = f"{DOMAIN}/{key}.html"
    base = {"@context": "https://schema.org", "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod}
    ld = [{**base, "@type": "Article", "@id": canonical + "#article", "headline": cfg["h1"], "description": cfg["desc"],
           "mainEntityOfPage": {"@type": "WebPage", "@id": canonical}, "author": author_schema(),
           "publisher": {"@id": DOMAIN + "/#organization"}, "image": cat_og_image(cfg["cat"]), "citation": [MOULD_SRC]},
          {**base, "@type": "WebPage", "@id": canonical, "url": canonical, "name": cfg["title"], "description": cfg["desc"],
           "speakable": {"@type": "SpeakableSpecification", "cssSelector": [".quick-answer", "h1"]}},
          {"@context": "https://schema.org", "@type": "FAQPage", "@id": canonical + "#faq", "mainEntity": [
              {"@type": "Question", "name": f["q"], "acceptedAnswer": {"@type": "Answer", "text": f["a"]}} for f in faqs]},
          {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
              {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
              {"@type": "ListItem", "position": 2, "name": cat["name"], "item": f"{DOMAIN}/{cfg['cat']}/"},
              {"@type": "ListItem", "position": 3, "name": cfg["crumb"], "item": canonical}]}]
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>' for x in ld)
    with open(os.path.join(OUT, cfg["cat"], cfg["slug"] + ".html"), "w", encoding="utf-8") as f:
        f.write(page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld, og_image=cat_og_image(cfg["cat"])))
    all_pages.append(f"{key}.html")
    print(f"  [mould] {canonical}")

mould_page()

# ---------------------------------------------------------------- conta de luz no inverno (21/12/2026)
# Backlog de janeiro adiantado (ultimo item: "conta de luz no inverno"). Fatos: SEAI, Save Energy at Home
# (lida em 21/12/2026): 19 °C nas salas, 15–18 °C em corredores e quartos, -10% por grau, ligar 30 min antes
# e desligar 30 min antes, pico 7–9h e 17–19h, secadora o minimo. Custos: watts dos cards EM ESTOQUE x horas
# declaradas x tarifa. Produto sem potencia publicada fica de fora (nunca chutar).
WINTER = {"cat": "electric-heaters", "slug": "how-to-cut-winter-electricity-bill-ireland",
          "title": "How to Cut Your Winter Electricity Bill in Ireland (2026)",
          "h1": "How to cut your winter electricity bill in Ireland",
          "desc": "What heaters, electric blankets, heated throws and dehumidifiers cost a month at Irish electricity "
                  "rates, and the SEAI steps that cut the bill.",
          "crumb": "Winter electricity bill",
          "hub_text": "How to cut your winter electricity bill: monthly costs and SEAI tips"}
WINTER_SRC = "https://www.seai.ie/take-climate-action/save-energy-at-home"
WINTER_DAYS = 30
# (categoria, guia, rotulo do tipo, horas por dia declaradas na pagina)
_year_cfg(WINTER)
WINTER_ROWS = [("electric-heaters", "cheapest-electric-heaters-to-run-ireland", "Portable heater", 4),
               ("electric-heaters", "best-oil-filled-radiators-ireland", "Oil-filled radiator", 4),
               ("electric-blankets", "best-electric-blankets-ireland", "Electric blanket", 1),
               ("electric-blankets", "best-heated-throws-ireland", "Heated throw", 3),
               ("dehumidifiers", "best-dehumidifiers-ireland", "Dehumidifier", 8),
               ("heated-airers", "best-heated-clothes-airers-ireland", "Heated airer / dryer", 3)]

def winter_page():
    cfg = WINTER
    cat = CATS_BY_SLUG[cfg["cat"]]
    N = KWH_RATE_NIGHT
    seen, rows = set(), []
    for c, s, label, hrs in WINTER_ROWS:
        cc = CATS_BY_SLUG.get(c)
        pg = next((x for x in (cc or {}).get("pages", []) if x["slug"] == s), None)
        if not pg:
            continue
        for p in pg["products"]:
            w = _watts(p.get("specs") or {})
            if not w or product_asin(p) in seen or stock_state(p):
                continue
            seen.add(product_asin(p))
            lab = "Oil-filled radiator" if label == "Portable heater" and "oil" in p["name"].lower() else label
            rows.append((lab, hrs, w, p, c, s))
    if len(rows) < 4:
        return
    def month(w, h, r=KWH_RATE):
        return w / 1000 * h * WINTER_DAYS * r
    trs = "".join(f'<tr><td>{esc(label)}</td><td><b><a href="../{c}/{s}.html#{p["id"]}">{esc(p["name"])}</a></b></td>'
                  f'<td>{w_txt(w)}&nbsp;W</td><td>{hrs} h</td><td>€{month(w, hrs):.2f}</td><td>€{month(w, hrs, N):.2f}</td></tr>'
                  for label, hrs, w, p, c, s in rows)
    tbl = ('<div class="tbl-scroll"><table class="cmp"><tr><th>Type</th><th>Product</th><th>Rated power</th>'
           '<th>Hours a day (our assumption)</th><th>Month, day rate</th><th>Month, night rate</th></tr>' + trs + '</table></div>')
    heat = [r for r in rows if r[0] in ("Portable heater", "Oil-filled radiator")]
    bed = [r for r in rows if r[0] == "Electric blanket"]
    hmax = max(heat, key=lambda r: r[2]) if heat else None
    bmin = min(bed, key=lambda r: r[2]) if bed else None
    cmp_txt = ""
    if hmax and bmin:
        cmp_txt = (f' A {w_txt(hmax[2])} W heater on full power for one hour costs €{hmax[2] / 1000 * KWH_RATE:.2f} at the day rate; '
                   f'warming the bed for an hour with a {w_txt(bmin[2])} W electric blanket costs €{bmin[2] / 1000 * KWH_RATE:.2f}.')
    qa = (f'<p class="quick-answer" id="quick-answer"><strong>Quick answer:</strong> SEAI’s advice is to set living areas to '
          f'19&nbsp;°C and hallways and bedrooms to 15–18&nbsp;°C, and it says lowering the room temperature by one degree '
          f'cuts the heating bill by 10%. Heat the person or the room you are in rather than the house, and move what you can '
          f'out of the 7–9am and 5–7pm peak.{cmp_txt}</p>')
    if not (heat and bed):
        return
    faqs = [
        {"q": "What temperature should I set my heating to in winter?",
         "a": "SEAI recommends 19 °C in living areas and 15–18 °C in hallways and bedrooms, and says each degree lower cuts the heating bill by 10%."},
        {"q": "Is an electric blanket cheaper than a heater?",
         "a": (f"Per hour, by a wide margin: the electric blankets in our guide are rated at {w_txt(min(r[2] for r in bed))}–{w_txt(max(r[2] for r in bed))} W "
               f"and the heaters at {w_txt(min(r[2] for r in heat))}–{w_txt(max(r[2] for r in heat))} W. "
               f"{cmp_txt.strip()} A blanket only warms the bed, so it replaces bedroom heating, not living-room heating.").strip()},
        {"q": "When is electricity most expensive to use in Ireland?",
         "a": ("SEAI says demand is highest between 7am and 9am and between 5pm and 7pm, and suggests using electricity outside those times. "
               f"On a smart-meter tariff the night rate is typically around {_e2(N)}/kWh against about {_e2(KWH_RATE)} during the day (July 2026).")},
        {"q": "How much does it cost to run a heater all winter?",
         "a": (f"It depends on its power and hours. In our table, the heaters in our guides cost between €{min(month(r[2], r[1]) for r in heat):.2f} and "
               f"€{max(month(r[2], r[1]) for r in heat):.2f} a month at {_e2(KWH_RATE)}/kWh for {heat[0][1]} hours a day on full power. "
               "A thermostat cuts that once the room is warm.") if heat else "It depends on its power and how many hours a day it runs."},
    ]
    inner = f"""
{qa}
<p class="intro">Electric heaters, blankets, throws, dehumidifiers and heated airers all switch on at the same time of year.
This page puts a monthly cost on each one in our guides at Irish electricity rates, and sets out the steps SEAI recommends to bring the winter bill down.</p>
<h2>What SEAI recommends</h2>
<ol class="method">
<li><strong>Turn the thermostat down.</strong> SEAI’s <a href="{WINTER_SRC}" rel="nofollow noopener" target="_blank">Save Energy at Home</a> advice is 19&nbsp;°C in living areas and 15–18&nbsp;°C in hallways and bedrooms; one degree lower cuts the heating bill by 10%.</li>
<li><strong>Heat only when you need it.</strong> Turn the heating on 30 minutes before you need it and off 30 minutes before you stop needing it, and turn radiators off or down in rooms you rarely use.</li>
<li><strong>Avoid the peak.</strong> SEAI says electricity demand is highest from 7am to 9am and 5pm to 7pm; use delay-start timers to run appliances outside those hours.</li>
<li><strong>Use the dryer as little as possible.</strong> SEAI says to minimise tumble dryer use; see <a href="../{DRYING['cat']}/{DRYING['slug']}.html">the cheapest way to dry clothes indoors</a> for the cost per load.</li>
<li><strong>Put an immersion timer in.</strong> SEAI recommends a timer so water is heated only when you need it.</li>
</ol>
<h2>What winter appliances cost a month</h2>
{tbl}
<p class="sources"><strong>How this is worked out:</strong> the maker’s rated power (the highest setting) &times; the hours a day shown &times;
{WINTER_DAYS} days &times; {_e2(KWH_RATE)} (day) or {_e2(N)} (smart-meter night rate), cross-checked against
<a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener" target="_blank">SEAI energy
price statistics</a>, July 2026. Heaters with a thermostat and dehumidifiers with a humidistat cycle off once the room reaches its
setting, so real use is usually lower. Hours are our assumption, not a test; products whose maker does not publish a power rating are left out.</p>
<h2>Where the savings are</h2>
<p><strong>Heat the person, not the house.</strong> A heated throw or electric blanket uses a fraction of the power of a room heater.
See our <a href="../electric-blankets/best-electric-blankets-ireland.html">electric blanket guide</a> and
<a href="../electric-blankets/best-heated-throws-ireland.html">heated throw guide</a>.</p>
<p><strong>Heat one room well.</strong> For a single room, see <a href="cheapest-way-to-heat-a-bedroom-ireland.html">the cheapest way to heat a bedroom</a>
and <a href="cheapest-electric-heaters-to-run-ireland.html">the cheapest electric heaters to run</a>.</p>
<p><strong>Keep the damp down.</strong> Damp rooms feel colder; see <a href="../{MOULD['cat']}/{MOULD['slug']}.html">how to stop condensation and mould</a>.</p>
<h2>Frequently asked questions</h2>
{faq_html(faqs)}
<div class="related"><h2>Keep reading</h2><a href="electric-heater-running-costs-ireland.html">Electric heater running costs in Ireland {ARROW}</a><a href="../{DRYING['cat']}/{DRYING['slug']}.html">{esc(DRYING['h1'])} {ARROW}</a><a href="../{MOULD['cat']}/{MOULD['slug']}.html">{esc(MOULD['h1'])} {ARROW}</a><a href="../{CALC_SLUG}">Running cost calculator {ARROW}</a></div>
"""
    key = f"{cfg['cat']}/{cfg['slug']}"
    pub, mod = page_dates(key, [cfg["h1"], cfg["title"], cfg["desc"], inner])
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(cfg['crumb'])}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Method published in full</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{inner}{cross_links_html(cat['category'], CATS_BY_SLUG)}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we
may earn an affiliate commission at no extra cost to you. Costs on this page are calculated from published
power and energy figures and are indicative, not measured.</p>
"""
    canonical = f"{DOMAIN}/{key}.html"
    base = {"@context": "https://schema.org", "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod}
    ld = [{**base, "@type": "Article", "@id": canonical + "#article", "headline": cfg["h1"], "description": cfg["desc"],
           "mainEntityOfPage": {"@type": "WebPage", "@id": canonical}, "author": author_schema(),
           "publisher": {"@id": DOMAIN + "/#organization"}, "image": cat_og_image(cfg["cat"]), "citation": [WINTER_SRC]},
          {**base, "@type": "WebPage", "@id": canonical, "url": canonical, "name": cfg["title"], "description": cfg["desc"],
           "speakable": {"@type": "SpeakableSpecification", "cssSelector": [".quick-answer", "h1"]}},
          {"@context": "https://schema.org", "@type": "FAQPage", "@id": canonical + "#faq", "mainEntity": [
              {"@type": "Question", "name": f["q"], "acceptedAnswer": {"@type": "Answer", "text": f["a"]}} for f in faqs]},
          {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
              {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
              {"@type": "ListItem", "position": 2, "name": cat["name"], "item": f"{DOMAIN}/{cfg['cat']}/"},
              {"@type": "ListItem", "position": 3, "name": cfg["crumb"], "item": canonical}]}]
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>' for x in ld)
    with open(os.path.join(OUT, cfg["cat"], cfg["slug"] + ".html"), "w", encoding="utf-8") as f:
        f.write(page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld, og_image=cat_og_image(cfg["cat"])))
    all_pages.append(f"{key}.html")
    print(f"  [winter] {canonical}")

winter_page()

# ---------------------------------------------------------------- artigo de regulamentacao
# Semana 5 da fila (secao 7 do plano, 19/09/2026).
#
# REGRA DE HONESTIDADE DESTA PAGINA — diferente da do artigo de custo, porque a fonte e
# outra. Aqui nenhum numero vem do nosso dado de produto; todos vem do texto da lei, e cada
# um aparece com o instrumento que o cria. Tres separacoes que a pagina nunca pode perder:
#   1. EM VIGOR vs ANUNCIADO. Foi exatamente aqui que o site errou: dizia "nada disso esta em
#      vigor" sobre uma regra que passou a valer em 04/09/2026.
#   2. A regra do E-SCOOTER (S.I. 199/2024: 20 km/h, 0,4 kW) vs a definicao mais larga de
#      POWERED PERSONAL TRANSPORTER (Road Traffic Act 2024, s.16: 25 km/h, 0,5 kW, 25 kg).
#      Confundir as duas e a origem do "25 km/h road legal" que circula nos anuncios — e era
#      o erro que este site repetia em 20 lugares ate hoje.
#   3. Data de ultima conferencia visivel na pagina. Pagina de lei sem data e pagina inutil.
LAW_SOURCES = [
    ("S.I. No. 199/2024 — Road Traffic (Electric Scooters) Regulations 2024",
     "https://www.irishstatutebook.ie/eli/2024/si/199/made/en/print",
     "design speed, power, wheels, brakes, lights, plate, minimum age"),
    ("Road Traffic Act 2024, section 16 — definition of ‘powered personal transporter’",
     "https://www.irishstatutebook.ie/eli/2024/act/10/section/16/enacted/en/html",
     "the 25 kg / 25 km/h / 0.5 kW outer envelope of the vehicle class"),
    ("S.I. No. 455 of 2026 — Road Traffic (Electric Scooters) (Amendment) Regulations 2026",
     "https://www.irishstatutebook.ie/eli/2026/si/455/made/en/pdf",
     "the helmet and high-visibility requirement, in force 4 September 2026"),
    ("Citizens Information — E-scooters",
     "https://www.citizensinformation.ie/en/travel-and-recreation/motoring/motorcycle-electric-and-off-road-vehicles/e-scooters/",
     "current rules, fines and what is only announced"),
    ("Department of Transport press release, 2 September 2026",
     "https://www.gov.ie/en/department-of-transport/press-releases/ministers-obrien-and-canney-introduce-first-in-new-suite-of-road-safety-regulations-addressing-e-scooter-use/",
     "the announced €100 fixed charge, age 18 and storage fees"),
]


def law_article(cat):
    """Artigo de regulamentacao da categoria. Devolve o caminho relativo ou None."""
    cfg = LAW_ARTICLES.get(cat["category"])
    if not cfg:
        return None

    qa = ("""<div class="quick-answer"><p><strong>Quick answer:</strong> An e-scooter is legal on
an Irish public road if its maximum design speed is 20 km/h or less, its motor is rated at
400 W continuous or less, it weighs no more than 25 kg unladen, its wheels are at least
200 mm, and it has two brakes, front and rear lights, reflectors, a bell and a
manufacturer’s plate. The rider must be 16 or over and, <strong>since 4 September
2026</strong>, must wear a helmet and high-visibility clothing. No tax, insurance, licence or
registration is required. The 25 km/h figure you see in listings is not the Irish
e-scooter limit — it is the outer edge of a wider vehicle class, and a scooter built to
25 km/h does not meet the 20 km/h rule.</p></div>""")

    checklist = """<div class="tbl-scroll"><table class="cmp">
<thead><tr><th>What the law sets</th><th>The limit</th><th>Where it comes from</th></tr></thead>
<tbody>
<tr><td>Maximum design speed</td><td><strong>20 km/h</strong></td><td>S.I. 199/2024, reg. 12</td></tr>
<tr><td>Speed limit on the road</td><td><strong>20 km/h</strong>, or lower where the road’s own limit is lower</td><td>S.I. 199/2024, reg. 4</td></tr>
<tr><td>Maximum continuous motor power</td><td><strong>400 W</strong> (0.4 kW)</td><td>S.I. 199/2024, reg. 13</td></tr>
<tr><td>Maximum unladen weight</td><td><strong>25 kg</strong>, including the battery</td><td>Road Traffic Act 2024, s.16</td></tr>
<tr><td>Minimum wheel diameter</td><td><strong>200 mm</strong>, including the tyre</td><td>S.I. 199/2024, reg. 24</td></tr>
<tr><td>Brakes</td><td>Two independent brakes, one front, one rear, both usable without taking a hand off the bars</td><td>S.I. 199/2024, reg. 16</td></tr>
<tr><td>Lights and reflectors</td><td>White front lamp, red rear lamp, reflectors front, rear and both sides</td><td>S.I. 199/2024, regs. 17–20</td></tr>
<tr><td>Bell or horn</td><td>Required</td><td>S.I. 199/2024, reg. 23</td></tr>
<tr><td>Manufacturer’s plate</td><td>Must state model, design speed, continuous power, weight and serial number</td><td>S.I. 199/2024, reg. 26</td></tr>
<tr><td>CE marking</td><td>Required on the scooter and on the battery</td><td>S.I. 199/2024, reg. 27</td></tr>
<tr><td>Seat</td><td>Not allowed — an e-scooter is a standing vehicle</td><td>S.I. 199/2024, reg. 8</td></tr>
<tr><td>Minimum rider age</td><td><strong>16</strong></td><td>S.I. 199/2024, reg. 5</td></tr>
<tr><td>Passengers, goods, towing</td><td>All prohibited</td><td>S.I. 199/2024, regs. 6, 7, 10</td></tr>
<tr><td>Helmet and high-vis</td><td><strong>Compulsory since 4 September 2026</strong></td><td>S.I. 455/2026</td></tr>
</tbody></table></div>"""

    fines = """<div class="tbl-scroll"><table class="cmp">
<thead><tr><th>Offence</th><th>What applies today</th><th>Announced</th></tr></thead>
<tbody>
<tr><td>Fixed charge offences (speeding, footpath riding, phone use, no lights)</td><td><strong>€50</strong></td><td>Rising to €100, “in the coming weeks”</td></tr>
<tr><td>No helmet or no high-vis</td><td>Unlawful, but <strong>no fixed charge notice yet</strong></td><td>€100 fixed charge, to start with the increase above</td></tr>
<tr><td>Riding under the influence of drink or drugs</td><td>Court matter, fine up to <strong>€2,000</strong></td><td>—</td></tr>
<tr><td>Non-compliant scooter (over the limits, no plate, no brakes)</td><td>Gardaí can seize it; prosecution rather than a fixed charge</td><td>—</td></tr>
<tr><td>Release of a detained scooter</td><td>Current fee</td><td><strong>€80</strong> first day plus <strong>€30</strong> per extra day, from 2 October 2026</td></tr>
</tbody></table></div>"""

    faqs = [
        ("Is the Irish e-scooter speed limit 20 km/h or 25 km/h?",
         "20 km/h. Regulation 12 of S.I. 199/2024 sets the maximum design speed of an e-scooter "
         "at 20 km/h, and regulation 4 sets the road speed limit at 20 km/h as well, or lower "
         "where the road itself has a lower limit. The 25 km/h figure comes from a different "
         "place: section 16 of the Road Traffic Act 2024 defines the wider ‘powered personal "
         "transporter’ class as topping out at 25 km/h and 0.5 kW. E-scooters are one type of "
         "powered personal transporter and are held to the tighter figures. A listing that "
         "advertises 25 km/h is quoting the class envelope, not the e-scooter rule."),
        ("Do I have to wear a helmet on an e-scooter in Ireland?",
         "Yes, since 4 September 2026. S.I. 455/2026 requires a helmet meeting European "
         "standard EN 1078:2012+A1:2012, carrying a CE mark, securely fastened on your head. "
         "High-visibility clothing to EN ISO 20471:2013+A1:2016 is required at the same time, "
         "and it has to cover at least the front and back of your torso — a vest, T-shirt, "
         "jumper or jacket qualifies, a hi-vis belt or harness does not. As of the date this "
         "page was last checked there is no fixed charge notice for breaking either rule yet; "
         "the Department of Transport has said a €100 charge will be introduced in the coming "
         "weeks."),
        ("Can a scooter that does 25 km/h be made legal by limiting it in the app?",
         "Not reliably, and this is the question the listings gloss over. Regulation 12 is "
         "written about the scooter’s maximum design speed — the speed it is built and "
         "declared to reach, which is one of the figures that must appear on the "
         "manufacturer’s plate. A software cap does not change what the plate declares. "
         "Regulation 9 separately forbids modifying a scooter so that it no longer matches the "
         "manufacturer’s specification or so that the rider can raise the speed or power while "
         "riding. If you want certainty, buy a scooter whose plate states a 20 km/h design "
         "speed, and ask the retailer for the declaration of conformity before you pay."),
        ("Do I need insurance, tax or a licence for an e-scooter in Ireland?",
         "No. A compliant e-scooter needs no driving licence, no motor tax, no registration "
         "plate and no compulsory insurance. That is one of the things that could change: the "
         "Government has said it intends to reclassify e-scooters as mechanically propelled "
         "vehicles, which would bring registration and licensing with it. That legislation has "
         "not been enacted."),
        ("Is the minimum age 16 or 18?",
         "16 today. The Government announced in September 2026 that it would raise the minimum "
         "age to 18, but that change needs primary legislation through the Oireachtas and is "
         "not in force; Citizens Information lists it as expected by the end of the year. Until "
         "it is enacted, regulation 5 of S.I. 199/2024 applies and the minimum age is 16. "
         "Gardaí can confiscate a scooter ridden by someone under 16."),
        ("Where can I actually ride an e-scooter?",
         "Local, regional and national roads, cycle lanes and bus lanes, keeping to the left. "
         "Footpaths, pedestrianised areas and motorways are off-limits with no exceptions. "
         "E-scooters are also banned from every National Transport Authority public transport "
         "service — Dublin Bus, Bus Éireann, Go-Ahead, Iarnród Éireann, Luas and TFI Local "
         "Link — so a scooter cannot be part of a mixed bus-and-scooter commute. That ban does "
         "not apply to e-bikes."),
    ]

    sources_html = "".join(
        f'<li><a href="{u}" rel="nofollow noopener" target="_blank">{esc(n)}</a> — {esc(w)}.</li>'
        for n, u, w in LAW_SOURCES)

    guides = "".join(
        f'<a href="{pg["slug"]}.html">{esc(pg["h1"])} {ARROW}</a>' for pg in cat["pages"])

    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(cfg['crumb'])}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span class="trust-chip">{SHIELD} Every rule cited to the statute</span><span class="dot"></span><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Last checked against the law on <time datetime="{{MOD}}">{esc(cfg['checked'])}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{qa}
<p class="intro">Irish e-scooter rules changed on 4 September 2026, and most of what is
written about them online still describes the situation before that date. This page lists
what is in force today, names the regulation behind each number, and keeps what has only
been <em>announced</em> in a separate section at the bottom, because the two get mixed up
constantly — including, until today, on this site.</p>

<h2>What changed on 4 September 2026</h2>
<p>A helmet and high-visibility clothing became compulsory for anyone using an e-scooter in a
public place. The change was made by the Road Traffic (Electric Scooters) (Amendment)
Regulations 2026, S.I. 455/2026, which amends the 2024 e-scooter regulations rather than
replacing them: every device rule from 2024 still stands, and the helmet and hi-vis
obligations sit on top.</p>
<p>One nuance matters if you are weighing up the risk. The requirement is real law from
4 September, but <strong>the fixed charge notice for breaking it does not exist yet</strong>.
The Department of Transport has said the fine will be introduced along with a general
increase of e-scooter fixed charges from €50 to €100, “in the coming weeks”. Riding
without a helmet today is unlawful; it is just not yet a €100 ticket.</p>

<h2>The full checklist: what makes an e-scooter legal here</h2>
{checklist}

<h2>The 20 km/h problem, and why listings say 25</h2>
<p>This is the single most common mistake in Irish e-scooter shopping, and it comes from two
laws being read as one.</p>
<p>Section 16 of the Road Traffic Act 2024 created the vehicle class. A
<em>powered personal transporter</em> is a one-person vehicle weighing no more than 25 kg
unladen, with a maximum design speed between 6 and 25 km/h and motors totalling no more than
0.5 kW. Those are the outer walls of the class — go past them and the device is not a
powered personal transporter at all, it is a mechanically propelled vehicle needing tax,
insurance and a licence.</p>
<p>S.I. 199/2024 then sets the rules for <em>using an e-scooter</em> inside that class, and
they are tighter: 20 km/h maximum design speed, 400 W maximum continuous power. So both
numbers are real, they come from different instruments, and only one of them is the limit you
are judged against on an Irish road.</p>
<p>A scooter advertised at 25 km/h is inside the vehicle class and outside the e-scooter
rule. That is why “25 km/h — road legal” appears on listings that are not describing Irish
law. The number to look for is on the manufacturer’s plate, which regulation 26 requires to
state the design speed — and the retailer has to hand you a declaration of conformity when
you buy.</p>

<h2>The helmet and high-vis rules, precisely</h2>
<ul>
<li><strong>Helmet:</strong> to European standard EN 1078:2012+A1:2012, CE marked, and
“securely fastened” to your head. In practice this is an ordinary bicycle helmet — it does
not have to be a motorcycle helmet.</li>
<li><strong>High-visibility clothing:</strong> to EN ISO 20471:2013+A1:2016, CE marked,
covering <em>at least the front and back of your torso</em>. A vest, T-shirt, jumper or
jacket in fluorescent yellow, orange or red with retroreflective strips all qualify.</li>
<li><strong>What does not qualify:</strong> a hi-vis belt or Sam Browne-style harness does not
cover the torso front and back, so it does not meet the requirement. Hi-vis trousers or arm
bands are not required, and do not substitute for the torso covering.</li>
</ul>

<h2>Where you can and cannot ride</h2>
<p><strong>Allowed:</strong> local, regional and national roads; cycle lanes; bus lanes. Keep
to the left, follow traffic lights and pedestrian crossings, and obey a Garda or school
warden the same as any other road user.</p>
<p><strong>Not allowed:</strong> footpaths, pedestrianised areas and motorways — there is no
exception for a quiet footpath or a short pedestrianised shortcut. You also cannot carry a
passenger or goods, use a phone while riding, or park in a loading bay, accessible space or
charging bay.</p>
<p><strong>Also not allowed, and often missed:</strong> e-scooters are banned from every
National Transport Authority public transport service, including Dublin Bus, Bus Éireann,
Go-Ahead Ireland, Iarnród Éireann, Luas and TFI Local Link. If your plan was to scoot to the
station and take the scooter on the train, that plan does not work here. The ban does not
apply to e-bikes.</p>

<h2>Fines: what applies now, and what is coming</h2>
{fines}

<h2>Announced, but not law yet</h2>
<p>Three changes have been announced and are commonly reported as though they were already in
force. As of {esc(cfg['checked'])} they are not:</p>
<ul>
<li><strong>Minimum age 18.</strong> Announced in September 2026. It needs an Act of the
Oireachtas, not just a ministerial regulation, and was deferred on the Attorney General’s
advice. Citizens Information lists it as expected by the end of the year. Until then the
minimum age is 16.</li>
<li><strong>€100 fixed charges.</strong> Expected “in the coming weeks”, and the new helmet
and hi-vis fixed charge arrives with them. Today the figure is €50.</li>
<li><strong>Reclassification as mechanically propelled vehicles</strong>, which would bring
registration and possibly licensing. No enacted legislation.</li>
</ul>
<p>The storage fee increase is the one dated change: from <strong>2 October 2026</strong>,
recovering a detained e-scooter costs €80 for the first day and €30 for each day after.</p>

<h2>What this means if you are buying</h2>
<p>Four questions, in order, and the first one disqualifies most of what is sold on general
marketplaces:</p>
<ol>
<li><strong>What design speed does the manufacturer’s plate state?</strong> If it says 25
km/h, it is over the Irish limit — regardless of what the listing title says.</li>
<li><strong>What is the continuous power rating?</strong> Not peak. Peak wattage is a
marketing number; regulation 13 is about continuous rated power, capped at 400 W.</li>
<li><strong>Will the seller give you a declaration of conformity?</strong> You are entitled
to one at purchase. A seller who cannot produce it is a seller who has not checked.</li>
<li><strong>Does it have two independent brakes, lights front and rear, reflectors on four
sides and a bell?</strong> A scooter missing any of these cannot be used lawfully in a public
place even if the speed and power are right.</li>
</ol>
<p>We apply the same test to our own pages. Several scooters in our guides ship with a
25 km/h factory setting, and we now say so on each of them instead of describing them as
road-legal.</p>

<h2>Sources</h2>
<ul class="sources">{sources_html}</ul>
<p class="sources">This page is a plain-English summary of published regulations, not legal
advice. Where a figure below differs from the statute, the statute is right —
<a href="../contact.html">tell us</a> and we will correct it. Last checked against the
sources above on {esc(cfg['checked'])}.</p>

<h2>Frequently asked questions</h2>
<div class="guide">{"".join(f"<details><summary>{esc(q)}</summary><p>{esc(a)}</p></details>" for q, a in faqs)}</div>

<h2>Our electric scooter guides</h2>
<div class="related">{guides}</div>
"""

    key = f"{cat['category']}/{cfg['slug']}"
    pub, mod = page_dates(key, [
        cfg["h1"], cfg["title"], cfg["desc"], cfg["checked"],
        qa, checklist, fines,
        json.dumps(faqs, ensure_ascii=False),
        json.dumps(LAW_SOURCES, ensure_ascii=False)])
    body = body.replace("{MOD}", mod)

    canonical = f"{DOMAIN}/{cat['category']}/{cfg['slug']}.html"
    article = {
        "@context": "https://schema.org", "@type": "Article", "@id": canonical + "#article",
        "headline": cfg["h1"], "description": cfg["desc"],
        "mainEntityOfPage": {"@type": "WebPage", "@id": canonical},
        "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
        "author": author_schema(), "publisher": {"@id": DOMAIN + "/#organization"},
        "image": cat_og_image(cat["category"]),
        "about": {"@type": "Thing", "name": "Electric scooter law in Ireland"},
        "spatialCoverage": {"@type": "Country", "name": "Ireland"},
        "citation": [{"@type": "Legislation", "name": n, "url": u} for n, u, _w in LAW_SOURCES]}
    webpage = {
        "@context": "https://schema.org", "@type": "WebPage", "@id": canonical,
        "url": canonical, "name": cfg["title"], "description": cfg["desc"],
        "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
        "speakable": {"@type": "SpeakableSpecification",
                      "cssSelector": [".quick-answer", "h1"]}}
    faqpage = {
        "@context": "https://schema.org", "@type": "FAQPage",
        "@id": canonical + "#faq", "mainEntity": [
            {"@type": "Question", "name": q,
             "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": cat["name"],
         "item": f"{DOMAIN}/{cat['category']}/"},
        {"@type": "ListItem", "position": 3, "name": cfg["crumb"], "item": canonical}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (article, webpage, faqpage, crumb))
    out = page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld,
                     og_image=cat_og_image(cat["category"]))
    with open(os.path.join(OUT, cat["category"], cfg["slug"] + ".html"), "w",
              encoding="utf-8") as f:
        f.write(out)
    all_pages.append(f"{cat['category']}/{cfg['slug']}.html")
    print(f"  [law] {canonical} — {len(faqs)} FAQs, {len(LAW_SOURCES)} sources")
    return f"{cat['category']}/{cfg['slug']}.html"


for cat in CATS:
    law_article(cat)

# ---------------------------------------------------------------- Black Friday 2026 (17/10/2026)
# Por que existe: as vendas do site se concentram em janelas de promocao (a Prime Big Deal Days
# de 6-7/10 trouxe 9 das 11 vendas de 30 dias). A proxima e a Black Friday (sexta 27/11/2026,
# Cyber Monday 30/11). Pagina publicada 6 semanas antes para o Bing/ChatGPT e o Google ja a
# terem indexada quando a busca por "black friday ireland" subir. Os precos vem da API (o
# workflow Publicar site roda 2x/dia, 6x/dia de 20/11 a 01/12). Nada aqui inventa desconto:
# a pagina mostra o preco ATUAL e diz isso.
BF_SLUG = "black-friday-ireland-2026.html"
BF_ORDER = ["electric-heaters", "dehumidifiers", "electric-blankets", "heated-airers", "air-fryers",
            "coffee-machines", "robot-vacuums", "air-purifiers", "home-office", "electric-bikes"]
BF_WHEN = "Black Friday 2026 falls on Friday 27 November, and Cyber Monday on Monday 30 November."

def black_friday_page():
    sections, items = [], []
    for ck in BF_ORDER:
        cat = CATS_BY_SLUG.get(ck)
        if not cat:
            continue
        pg = cat["pages"][0]
        picks = [p for p in pg["products"] if not stock_state(p)][:3]
        if not picks:
            continue
        rows = ""
        for p in picks:
            url, has_aff = product_url(p)
            rel = "sponsored noopener" if has_aff else "nofollow noopener"
            _rc = running_cost_line(dict(p.get("specs") or {}), ck)
            _rc_txt = f'<br><small>Running cost: {esc(_rc)}</small>' if _rc else ""
            rows += (f'<tr><td><b>{esc(p["name"])}</b><br><small>{esc(p["badge"])} · {p["rating"]}/5 owner rating</small>{_rc_txt}</td>'
                     + (f'<td style="white-space:nowrap"><b>€{product_price(p)}</b></td>' if LIVE else "")
                     + f'<td><a class="btn" href="{esc(url)}" target="_blank" rel="{rel}">{"Today" if LIVE else "Check today"}\'s price {ARROW}</a></td></tr>')
            items.append({"@type": "ListItem", "position": len(items) + 1, "name": p["name"],
                          "url": f'{DOMAIN}/{ck}/{pg["slug"]}.html#{p["id"]}'})
        _bfc = (f' Black Friday shortlist: <a href="{ck}/{bf_cat_slug(ck)}.html">{esc(BF_CATS[ck][0])}</a>.' if ck in BF_CATS else "")
        sections.append(
            f'<h2 style="margin-top:34px">{esc(cat["name"])}</h2>'
            f'<p>Our top in-stock picks from <a href="{ck}/{pg["slug"]}.html">{esc(pg["h1"])}</a> — the full guide compares every option.{_bfc}</p>'
            f'<div class="tbl-scroll"><table class="cmp"><thead><tr><th>Product</th>{"<th>Price now</th>" if LIVE else ""}<th></th></tr></thead><tbody>{rows}</tbody></table></div>')
    faqs = [
        ("When is Black Friday 2026 in Ireland?",
         BF_WHEN + " Amazon.ie usually opens its Black Friday sale several days before the Friday itself and runs it through Cyber Monday."),
        ("Is Black Friday actually cheaper than the rest of the year?",
         "Sometimes, not always. A Black Friday price is only a real saving if it beats what the product normally sells for. The simplest check: note today's price on this page for the items you want, then compare on the day."),
        ("What is worth buying for an Irish winter?",
         "Electric heaters, dehumidifiers, electric blankets and heated airers are the categories Irish homes lean on from November to March. For anything that runs for hours, the running cost at Irish electricity rates matters more than a few euro off the sticker price — our running cost calculator works it out for you."),
        ("How often are the prices on this page updated?",
         ("Prices come directly from Amazon.ie and refresh automatically twice a day, rising to six times a day between 20 November and 1 December. Products that go out of stock drop off the list automatically."
          if LIVE else
          "Amazon.ie prices change several times a day in the run-up to Black Friday, so this page does not quote them: each button opens the product on Amazon.ie with its current price. We re-check every product's stock every two days and remove anything that can't be bought.")),
    ]
    faq_block = "".join(f"<h3 style='margin-top:22px'>{esc(q)}</h3><p>{esc(a)}</p>" for q, a in faqs)
    title = "Black Friday 2026 Ireland: What's Worth Buying on Amazon.ie"
    desc = ("Black Friday 2026 in Ireland is on 27 November. Our in-stock picks for heaters, dehumidifiers, air fryers and more, with today's Amazon.ie prices."
            if LIVE else "Black Friday 2026 in Ireland is on 27 November. Our in-stock picks for heaters, dehumidifiers, air fryers and more, and how to spot a real deal.")
    url = f"{DOMAIN}/{BF_SLUG}"
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="index.html">Home</a> › Black Friday 2026</nav>
<h1 style="margin-top:20px">{esc(title)}</h1>
<div class="quick-answer"><p><strong>Quick answer:</strong> {BF_WHEN} Below are our current top in-stock picks in each category{", with today's Amazon.ie price, so you can see whether a Black Friday deal is a real saving. Prices refresh automatically from Amazon.ie." if LIVE else ". Each button opens the product on Amazon.ie with its current price, so you can see whether a Black Friday deal is a real saving."}</p></div>
<p>Black Friday in Ireland lands at the start of the heating season, so the products that sell hardest are the ones that run for hours: heaters, dehumidifiers, electric blankets and heated airers. On those, the running cost at Irish electricity rates (about €0.38/kWh day rate) can outweigh a Black Friday discount within a single winter — use our <a href="{CALC_SLUG}">running cost calculator</a> before you buy.</p>
<p><strong>How to use this page:</strong> check and note the price now on the items you want. When the sale starts, come back and compare. If the "deal" price isn't clearly below the one you noted, it isn't a deal.</p>
{''.join(sections)}
<h2 style="margin-top:34px">Black Friday 2026: common questions</h2>
{faq_block}
<p style="margin-top:28px"><small>We may earn a commission when you buy through our links, at no extra cost to you. <a href="affiliate-disclosure.html">How this works</a>.</small></p>
"""
    page_ld = {"@context": "https://schema.org", "@type": "WebPage", "name": title, "url": url,
               "description": desc, "inLanguage": "en-IE",
               "isPartOf": {"@type": "WebSite", "name": SITE_NAME, "url": DOMAIN + "/"},
               "about": {"@type": "Event", "name": "Black Friday 2026", "startDate": "2026-11-27",
                         "endDate": "2026-11-30", "eventAttendanceMode": "https://schema.org/OnlineEventAttendanceMode",
                         "location": {"@type": "VirtualLocation", "url": "https://www.amazon.ie/"}},
               "mainEntity": {"@type": "ItemList", "itemListElement": items}}
    faq_ld = {"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": [
        {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": "Black Friday 2026", "item": url}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (page_ld, faq_ld, crumb))
    with open(os.path.join(OUT, BF_SLUG), "w", encoding="utf-8") as f:
        f.write(page_shell(title, desc, url, body, depth=0, jsonld=jsonld, og_type="article"))
    all_pages.append(BF_SLUG)

black_friday_page()


def black_friday_cat_page(ck):
    cat = CATS_BY_SLUG.get(ck)
    if not cat:
        return
    noun, tip = BF_CATS[ck]
    picks, seen = [], set()
    for rank in range(6):
        for pg in cat["pages"]:
            if rank < len(pg["products"]):
                p = pg["products"][rank]
                a = product_asin(p) or p["id"]
                if a in seen or stock_state(p):
                    continue
                seen.add(a); picks.append((p, pg))
        if len(picks) >= 6:
            break
    picks = picks[:6]
    rows, items, hashsrc = "", [], []
    for p, pg in picks:
        url, has_aff = product_url(p)
        rel = "sponsored noopener" if has_aff else "nofollow noopener"
        _rc = running_cost_line(dict(p.get("specs") or {}), ck)
        _rc_txt = f'<br><small>Running cost: {esc(_rc)}</small>' if _rc else ""
        price_td = f'<td style="white-space:nowrap"><b>€{product_price(p)}</b></td>' if LIVE else ""
        rows += (f'<tr><td><b>{esc(p["name"])}</b><br><small>{esc(p["badge"])} in <a href="{pg["slug"]}.html#{p["id"]}">{esc(pg["h1"])}</a> · {p["rating"]}/5 owner rating</small>{_rc_txt}</td>'
                 + price_td +
                 f'<td><a class="btn" href="{esc(url)}" target="_blank" rel="{rel}">{"Today" if LIVE else "Check today"}\'s price {ARROW}</a></td></tr>')
        items.append({"@type": "ListItem", "position": len(items) + 1, "name": p["name"],
                      "url": f'{DOMAIN}/{ck}/{pg["slug"]}.html#{p["id"]}'})
        hashsrc.append([p["id"], p["name"], p["badge"], p["rating"], pg["slug"], _rc])
    guides = "".join(f'<a href="{pg["slug"]}.html">{esc(pg["h1"])} {ARROW}</a>' for pg in cat["pages"])
    title = f"Black Friday {noun.title()} Ireland 2026"
    if len(title) > 60:
        title = f"Black Friday {noun.title()} 2026"
    h1 = f"Black Friday 2026: the {noun} worth buying in Ireland"
    desc = f"Black Friday 2026 is on 27 November. Our in-stock {noun} picks for Irish homes, and how to tell a real deal from a fake one."[:155]
    faqs = [
        ("When is Black Friday 2026 in Ireland?",
         BF_WHEN + " Amazon.ie usually starts its Black Friday deals several days before the Friday and runs them through Cyber Monday."),
        (f"Are Black Friday {noun} deals real?",
         "Some are, some aren't. A deal is only real if the price is clearly below what the product normally sells for. Open the product now, note the price, and compare when the sale starts; if the 'deal' isn't below what you noted, it isn't a saving."),
        (f"What should I check before buying {noun} on Black Friday?", tip),
        ("Why doesn't this page show prices?" if not LIVE else "How often are prices updated?",
         ("Amazon.ie prices change several times a day in the run-up to Black Friday, so we don't quote them here: each button opens the product on Amazon.ie with its current price. We re-check stock on every product every two days and remove anything that can't be bought."
          if not LIVE else "Prices come directly from Amazon.ie and refresh automatically several times a day.")),
    ]
    faq_block = "".join(f"<h3 style='margin-top:22px'>{esc(q)}</h3><p>{esc(a)}</p>" for q, a in faqs)
    key = f"{ck}/{bf_cat_slug(ck)}"
    pub, mod = page_dates(key, [title, h1, desc, tip, json.dumps(hashsrc, ensure_ascii=False), json.dumps(faqs, ensure_ascii=False)])
    url = f"{DOMAIN}/{ck}/{bf_cat_slug(ck)}.html"
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › Black Friday 2026</nav>
<h1>{esc(h1)}</h1>
<div class="updated"><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
<div class="quick-answer"><p><strong>Quick answer:</strong> {BF_WHEN} These are the {noun} from our buying guides that are in stock on Amazon.ie right now. {"Prices refresh automatically from Amazon.ie." if LIVE else "Each button opens the product on Amazon.ie with its current price, so you can compare it with the Black Friday price on the day."}</p></div>
<p>{esc(tip)}</p>
<p><strong>How to use this page:</strong> open the {noun} you are interested in and note today's price. When the sale starts, compare. If the Black Friday price isn't clearly lower, wait: none of these will be cheaper just because the banner says so.</p>
<h2 style="margin-top:34px">Our in-stock picks</h2>
<div class="tbl-scroll"><table class="cmp"><thead><tr><th>Product</th>{"<th>Price now</th>" if LIVE else ""}<th></th></tr></thead><tbody>{rows}</tbody></table></div>
<div class="related"><h2>Full buying guides</h2>{guides}<a href="../{BF_SLUG}">Black Friday 2026: every category {ARROW}</a></div>
<h2 style="margin-top:34px">Black Friday {esc(noun)}: common questions</h2>
{faq_block}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we may earn an affiliate commission at no extra cost to you. <a href="../affiliate-disclosure.html">How this works</a>.</p>
"""
    page_ld = {"@context": "https://schema.org", "@type": "WebPage", "@id": url, "name": title, "url": url,
               "description": desc, "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
               "isPartOf": {"@type": "WebSite", "name": SITE_NAME, "url": DOMAIN + "/"},
               "mainEntity": {"@type": "ItemList", "itemListElement": items}}
    faq_ld = {"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": [
        {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": cat["name"], "item": f"{DOMAIN}/{ck}/"},
        {"@type": "ListItem", "position": 3, "name": "Black Friday 2026", "item": url}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (page_ld, faq_ld, crumb))
    with open(os.path.join(OUT, ck, bf_cat_slug(ck) + ".html"), "w", encoding="utf-8") as f:
        f.write(page_shell(title, desc, url, body, depth=1, jsonld=jsonld, og_image=cat_og_image(ck)))
    all_pages.append(f"{ck}/{bf_cat_slug(ck)}.html")
    print(f"  [bf-cat] {url} — {len(picks)} picks")

for _bk in BF_CATS:
    black_friday_cat_page(_bk)


# ---------------------------------------------------------------- guias de presente de Natal (08/11/2026)
# Tres paginas (ate €50, €100, €300) so com produtos dos guias, em estoque, com 1-2 frases proprias
# por item. Sem promessa de prazo de entrega. Links da home ate 25/12 (GIFT_WINDOW). URLs permanentes.
GIFT_PAGES = [
    {"slug": "christmas-gifts-under-50-ireland-2026", "cap": 50,
     "title": "Christmas Gifts Under €50 Ireland 2026",
     "h1": "Christmas gifts under €50 for Irish homes (2026)",
     "desc": "Practical Christmas gifts under €50 from Amazon.ie, picked from our Irish buying guides: warm, useful and in stock.",
     "intro": "The best cheap gifts are the ones that get used every day of an Irish winter. Everything here comes from one of our buying guides, was in stock on Amazon.ie when we last checked, and costs under €50.",
     "items": [
        ("ebl-005", "A double underblanket for under €30 that warms the bed before you get in, for a lot less than heating the bedroom."),
        ("ebl-007", "A heated fleece throw for the sofa: the person who always has a blanket over their knees will use this every evening."),
        ("cfm-031", "A pod machine for under €50, and the Tassimo range covers hot chocolate and tea as well as coffee."),
        ("eht-004", "A 1.5 kW tower heater that oscillates to spread warmth across a room, with tip-over protection. Handy for a cold bedroom or a spare room that never quite heats up."),
        ("eht-025", "A small 2,000 W fan heater that warms a cold box room or home office quickly. A practical present for someone working from a chilly spare room."),
        ("apr-010", "A quiet H13 HEPA purifier for a bedroom, useful for anyone with dust or pet allergies."),
        ("afr-010", "Chefman's 2-litre digital mini air fryer fits a studio flat or a student kitchen: a useful first air fryer for someone cooking for one."),
        ("ofc-019", "A monitor arm that frees up desk space and lifts the screen to eye level. Cheap and noticed every working day."),
        ("cfm-015", "A 1.5-litre digital filter coffee machine for a house that drinks coffee by the pot rather than by the pod, with no capsules to keep buying."),
     ]},
    {"slug": "christmas-gifts-under-100-ireland-2026", "cap": 100,
     "title": "Christmas Gifts Under €100 Ireland 2026",
     "h1": "Christmas gifts under €100 for Irish homes (2026)",
     "desc": "Christmas gifts under €100 from Amazon.ie, chosen from our Irish buying guides: kitchen, coffee, warmth and cleaner air.",
     "intro": "Under €100 buys a proper appliance rather than a gadget. These are picks from our buying guides that were in stock on Amazon.ie when we last checked, each under €100.",
     "items": [
        ("afr-006", "Ariete's 7-litre Airy Fryer XXL takes a family's chips in one go and is rated 4.6 stars by more than 5,000 owners: a gift that gets used several times a week."),
        ("cfm-003", "Nespresso's Vertuo Pop makes a mug or an espresso from a barcoded pod with one button. Easy for anyone, and it looks good on a counter."),
        ("cfm-033", "A Dolce Gusto pod machine that also does hot chocolate, tea and iced drinks, so it suits households where not everyone drinks coffee."),
        ("afr-008", "Salter's 8.2-litre fryer has two drawers and a Sync & Match function, so a main and a side finish together, for under €100."),
        ("ebl-006", "A fully fitted double electric blanket with a control for each side, so two people can choose their own heat."),
        ("eht-001", "The best-rated heater in our guides: a 1,500 W ceramic heater with a digital thermostat for a bedroom or home office."),
        ("apr-003", "Levoit's compact HEPA purifier is quiet enough for a bedroom and draws little power, a thoughtful gift for an allergy sufferer."),
        ("ebl-003", "A double electric blanket with separate left and right zones and nine heat settings each, so two people can set their own heat."),
        ("eht-012", "An oil-filled radiator gives steady, quiet heat all evening: a practical gift for a cold room."),
     ]},
    {"slug": "christmas-gifts-under-300-ireland-2026", "cap": 300,
     "title": "Christmas Gifts Under €300 Ireland 2026",
     "h1": "Christmas gifts under €300 for Irish homes (2026)",
     "desc": "Bigger Christmas gifts under €300 from Amazon.ie: robot vacuums, coffee, air purifiers, dehumidifiers and home-office upgrades.",
     "intro": "For a bigger family present or a shared gift, these are the picks from our buying guides that do the most for an Irish home. All were in stock on Amazon.ie when we last checked and cost under €300.",
     "items": [
        ("rvc-006", "eufy's L60 maps the house with a laser and has an anti-tangle brush for long hair and pet hair, a gift that gives back time every week."),
        ("rvc-003", "A step up in the Xiaomi range with laser navigation, for a bigger home or one with more rooms to map."),
        ("afr-001", "Ninja's dual-zone air fryer cooks two things at once and finishes them together, with thousands of owner reviews behind it."),
        ("cfm-002", "A 15-bar pump espresso machine with a steam wand and a touchscreen that guides the first shots, for someone who wants to make café-style coffee themselves."),
        ("cfm-018", "Nespresso's CitiZ is a solid, good-looking pod machine for someone who wants espresso without any fuss."),
        ("deh-034", "Meaco's ABC 12L is one of the best-rated dehumidifiers in our guides and quiet enough to run in a living space."),
        ("deh-001", "A dehumidifier with a HEPA filter, so it tackles damp and airborne particles in one machine."),
        ("apr-030", "A large-room purifier for an open-plan kitchen and living area, sold and shipped by Amazon.ie."),
        ("ofc-003", "A mesh office chair with adjustable lumbar support and an adjustable headrest, for anyone working from home on a kitchen chair."),
        ("ofc-012", "An electric standing desk with a one-piece top, the home-office upgrade people rarely buy for themselves."),
     ]},
]
GIFT_END = datetime.date(2026, 12, 25)
GIFT_WINDOW = datetime.date.today() <= GIFT_END

def _find_prod(pid):
    for c in CATS:
        for pg in c["pages"]:
            for p in pg["products"]:
                if p["id"] == pid:
                    return c, pg, p
    return None, None, None

def gift_page(cfg):
    rows, items, hashsrc = "", [], []
    for pid, blurb in cfg["items"]:
        c, pg, p = _find_prod(pid)
        if not p or stock_state(p) or product_price(p) > cfg["cap"]:
            print(f"  [gift] {cfg['slug']}: {pid} fora (estoque/preco)")
            continue
        url, has_aff = product_url(p)
        rel = "sponsored noopener" if has_aff else "nofollow noopener"
        ck = c["category"]
        rows += (f'<div class="insight" style="margin:18px 0"><h3 style="margin:0 0 6px">{esc(p["name"])}</h3>'
                 f'<p style="margin:0 0 8px">{esc(blurb)}</p>'
                 f'<p style="margin:0 0 10px"><small>€{product_price(p)} when we last checked · {p["rating"]}/5 owner rating · from <a href="{ck}/{pg["slug"]}.html#{p["id"]}">{esc(pg["h1"])}</a></small></p>'
                 f'<a class="btn" href="{esc(url)}" target="_blank" rel="{rel}">Check today\'s price {ARROW}</a></div>')
        items.append({"@type": "ListItem", "position": len(items) + 1, "name": p["name"],
                      "url": f'{DOMAIN}/{ck}/{pg["slug"]}.html#{p["id"]}'})
        hashsrc.append([pid, p["name"], product_price(p), p["rating"], blurb])
    faqs = [
        ("Will these arrive before Christmas?",
         "We can't promise delivery dates. Amazon.ie shows the expected delivery date for your Eircode on each product page before you order, so check it there, and order early in December if the date matters."),
        ("Are these prices final?",
         "No. Prices on Amazon.ie change often, especially around Black Friday and in December. The price shown is the one we last checked; each button opens the product with today's price."),
        ("How did you choose these gifts?",
         f"Every item comes from one of our {SITE_NAME} buying guides, where it is compared against the alternatives on specifications, owner ratings and Irish running costs. We only list products that were in stock on Amazon.ie when we last checked."),
        ("Can a gift be returned?",
         "Return windows depend on the product and seller. The returns information is shown on each Amazon.ie product page and at checkout; check it before buying a gift."),
    ]
    faq_block = "".join(f"<h3 style='margin-top:22px'>{esc(q)}</h3><p>{esc(a)}</p>" for q, a in faqs)
    others = "".join(f'<a href="{g["slug"]}.html">Christmas gifts under €{g["cap"]} {ARROW}</a>' for g in GIFT_PAGES if g["slug"] != cfg["slug"])
    pub, mod = page_dates(cfg["slug"], [cfg["title"], cfg["h1"], cfg["desc"], cfg["intro"],
                                        json.dumps(hashsrc, ensure_ascii=False), json.dumps(faqs, ensure_ascii=False)])
    url = f"{DOMAIN}/{cfg['slug']}.html"
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="index.html">Home</a> › Christmas gifts under €{cfg['cap']}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span>By <a href="about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="affiliate-disclosure.html">How we make money</a></div>
<div class="quick-answer"><p><strong>Quick answer:</strong> {esc(cfg['intro'])}</p></div>
{rows}
<div class="related"><h2>More gift ideas</h2>{others}<a href="{BF_SLUG}">Black Friday 2026: what's worth buying {ARROW}</a></div>
<h2 style="margin-top:34px">Christmas gifts: common questions</h2>
{faq_block}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we may earn an affiliate commission at no extra cost to you. <a href="affiliate-disclosure.html">How this works</a>.</p>
"""
    page_ld = {"@context": "https://schema.org", "@type": "WebPage", "@id": url, "name": cfg["title"], "url": url,
               "description": cfg["desc"], "inLanguage": "en-IE", "datePublished": pub, "dateModified": mod,
               "isPartOf": {"@type": "WebSite", "name": SITE_NAME, "url": DOMAIN + "/"},
               "mainEntity": {"@type": "ItemList", "itemListElement": items}}
    faq_ld = {"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": [
        {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": f"Christmas gifts under €{cfg['cap']}", "item": url}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (page_ld, faq_ld, crumb))
    with open(os.path.join(OUT, cfg["slug"] + ".html"), "w", encoding="utf-8") as f:
        f.write(page_shell(cfg["title"], cfg["desc"], url, body, depth=0, jsonld=jsonld))
    all_pages.append(cfg["slug"] + ".html")
    print(f"  [gift] {url} — {len(items)} itens")

for _g in GIFT_PAGES:
    gift_page(_g)

# ---------------------------------------------------------------- paginas "X vs Y" (02/12/2026)
def vs_page(cfg):
    cat = CATS_BY_SLUG[cfg["cat"]]
    ck = cat["category"]
    pa = next((p for pg in cat["pages"] for p in pg["products"] if p["id"] == cfg["a"]), None)
    pb = next((p for pg in cat["pages"] for p in pg["products"] if p["id"] == cfg["b"]), None)
    guide_pg = next(pg for pg in cat["pages"] if pg["slug"] == cfg["guide"])
    gl = f'<a href="{guide_pg["slug"]}.html">{esc(guide_pg["h1"])}</a>'
    if not pa or not pb or stock_state(pa) or stock_state(pb):
        # produto saiu do guia: a URL continua no ar (nunca apagar URL), com aviso honesto
        print(f"  [vs] {cfg['slug']}: produto fora do guia — pagina com aviso")
        inner = (f'<div class="guide-note"><p>One of the two products compared here is no longer in stock on Amazon.ie, '
                 f'so we have taken this comparison down until it is. Our current picks are in {gl}.</p></div>')
        hashsrc = ["unavailable", cfg["a"], cfg["b"]]
        faqs = []
    else:
        def cell(p, k):
            return esc(p["specs"].get(k, "—"))
        keys = list(dict.fromkeys(list(pa["specs"].keys()) + list(pb["specs"].keys())))
        rows = (f'<tr><th scope="row">Price when we last checked</th><td>€{product_price(pa)}</td><td>€{product_price(pb)}</td></tr>'
                f'<tr><th scope="row">Owner rating (Amazon.ie)</th><td>{pa["rating"]}/5</td><td>{pb["rating"]}/5</td></tr>')
        rca, rcb = running_cost_line(pa["specs"], ck), running_cost_line(pb["specs"], ck)
        if rca or rcb:
            rows += f'<tr><th scope="row">Running cost at full power</th><td>{esc(rca or "—")}</td><td>{esc(rcb or "—")}</td></tr>'
        rows += "".join(f'<tr><th scope="row">{esc(k)}</th><td>{cell(pa, k)}</td><td>{cell(pb, k)}</td></tr>' for k in keys)
        rows += (f'<tr><th scope="row">Our badge</th><td>{esc(pa["badge"])}</td><td>{esc(pb["badge"])}</td></tr>')
        table = (f'<div class="tbl-scroll"><table class="cmp"><thead><tr><th scope="col"></th>'
                 f'<th scope="col">{esc(pa["name"])}</th><th scope="col">{esc(pb["name"])}</th></tr></thead><tbody>{rows}</tbody></table></div>')
        pd = product_price(pb) - product_price(pa)
        cheaper = (f'the {esc(pa["name"])} costs €{abs(pd)} less' if pd > 0 else
                   f'the {esc(pb["name"])} costs €{abs(pd)} less' if pd < 0 else 'both cost the same')
        qa = (f'<div class="quick-answer"><p><strong>Quick answer:</strong> {esc(cfg["lead"])} '
              f'When we last checked on Amazon.ie, {cheaper} (€{product_price(pa)} vs €{product_price(pb)}).</p></div>')
        def side(p, picks):
            url, has_aff = product_url(p)
            rel = "sponsored noopener" if has_aff else "nofollow noopener"
            pros = "".join(f"<li>{esc(x)}</li>" for x in p["pros"])
            cons = "".join(f"<li>{esc(x)}</li>" for x in p["cons"])
            why = "".join(f"<li>{esc(x)}</li>" for x in picks)
            return (f'<div class="insight" style="margin:18px 0"><h3 style="margin:0 0 8px">Choose the {esc(p["name"])} if…</h3><ul>{why}</ul>'
                    f'<p style="margin:10px 0 4px"><strong>Pros</strong></p><ul>{pros}</ul><p style="margin:10px 0 4px"><strong>Cons</strong></p><ul>{cons}</ul>'
                    f'<p style="margin:10px 0"><small>€{product_price(p)} when we last checked · {p["rating"]}/5 owner rating</small></p>'
                    f'<a class="btn" href="{esc(url)}" target="_blank" rel="{rel}">Check today\'s price on Amazon.ie {ARROW}</a></div>')
        inner = (qa + "<h2>Side by side</h2>" + table + "<h2>Which one should you buy?</h2>"
                 + side(pa, cfg["pick_a"]) + side(pb, cfg["pick_b"])
                 + f'<p>Both are in our guide {gl}, compared against the other picks on specifications, owner ratings and Irish running costs.</p>')
        hashsrc = [pa["name"], product_price(pa), pa["rating"], pa["specs"], pa["pros"], pa["cons"],
                   pb["name"], product_price(pb), pb["rating"], pb["specs"], pb["pros"], pb["cons"]]
        faqs = cfg["faqs"]
    faq_block = "".join(f"<h3 style='margin-top:22px'>{esc(q)}</h3><p>{esc(a)}</p>" for q, a in faqs)
    key = f"{ck}/{cfg['slug']}"
    pub, mod = page_dates(key, [cfg["title"], cfg["h1"], cfg["desc"], cfg["lead"], json.dumps(cfg["pick_a"] + cfg["pick_b"], ensure_ascii=False),
                                json.dumps(hashsrc, ensure_ascii=False), json.dumps(faqs, ensure_ascii=False)])
    others = "".join(f'<a href="{v["slug"]}.html">{esc(v["crumb"])} {ARROW}</a>' for v in VS_PAGES
                     if v["cat"] == ck and v["slug"] != cfg["slug"])
    canonical = f"{DOMAIN}/{ck}/{cfg['slug']}.html"
    body = f"""
<nav class="crumbs" aria-label="Breadcrumb"><a href="../index.html">Home</a> › <a href="index.html">{esc(cat['name'])}</a> › {esc(cfg['crumb'])}</nav>
<h1>{esc(cfg['h1'])}</h1>
<div class="updated"><span>By <a href="../about.html" rel="author">{esc(AUTHOR['name'])}</a></span><span class="dot"></span><span>Updated <time datetime="{mod}">{datetime.date.fromisoformat(mod).strftime('%d %B %Y')}</time></span><span class="dot"></span><a href="../affiliate-disclosure.html">How we make money</a></div>
{inner}
{('<h2 style="margin-top:34px">Common questions</h2>' + faq_block) if faqs else ''}
<div class="related"><h2>Keep comparing</h2><a href="{guide_pg['slug']}.html">{esc(guide_pg['h1'])} {ARROW}</a>{others}<a href="index.html">All {esc(cat['name'].lower())} guides {ARROW}</a></div>
{cross_links_html(ck, CATS_BY_SLUG)}
<p class="notice">{SITE_NAME} is reader-supported. When you buy through links on our site, we may earn an affiliate commission at no extra cost to you. Prices are the ones we last checked on Amazon.ie and change often; each button opens the product with today's price. Running costs are calculated from the rated power at €{KWH_RATE:.2f}/kWh and are indicative, not measured.</p>
"""
    page_ld = {"@context": "https://schema.org", "@type": "WebPage", "@id": canonical, "url": canonical,
               "name": cfg["title"], "description": cfg["desc"], "inLanguage": "en-IE",
               "datePublished": pub, "dateModified": mod,
               "isPartOf": {"@type": "WebSite", "name": SITE_NAME, "url": DOMAIN + "/"}}
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": cat["name"], "item": f"{DOMAIN}/{ck}/"},
        {"@type": "ListItem", "position": 3, "name": cfg["crumb"], "item": canonical}]}
    lds = [page_ld, crumb]
    if faqs:
        lds.append({"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": [
            {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]})
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>' for x in lds)
    with open(os.path.join(OUT, ck, cfg["slug"] + ".html"), "w", encoding="utf-8") as f:
        f.write(page_shell(cfg["title"], cfg["desc"], canonical, body, depth=1, jsonld=jsonld, og_image=cat_og_image(ck)))
    all_pages.append(f"{ck}/{cfg['slug']}.html")
    print(f"  [vs] {canonical}")

for _vs in VS_PAGES:
    vs_page(_vs)


# ---------------------------------------------------------------- homepage
GIFT_HOME_LINKS = ("".join(f'<a href="{g["slug"]}.html"><span style="display:flex;align-items:center;gap:10px"><b>Christmas:</b>&nbsp;gifts under €{g["cap"]}</span> {ARROW}</a>'
                           for g in GIFT_PAGES) if GIFT_WINDOW else "")
BF_HOME_LINKS = ("".join(f'<a href="{ck}/{bf_cat_slug(ck)}.html"><span style="display:flex;align-items:center;gap:10px"><b>Black Friday:</b>&nbsp;{esc(n)}</span> {ARROW}</a>'
                         for ck, (n, _t) in BF_CATS.items() if ck in CATS_BY_SLUG) if BF_WINDOW else "")
tiles = ""
for cat in CATS:
    tiles += f"""<div class="tile"><a href="{cat['category']}/index.html"><span class="go">{ARROW}</span><div class="icw">{icon(cat['category'], 24)}</div><h3>{esc(cat['name'])}</h3><p>{len(cat['pages'])} buying guides · {sum(len(p['products']) for p in cat['pages'])} products compared</p></a></div>"""
featured = ""
for cat in CATS:
    pg = cat["pages"][0]
    featured += f'<a href="{cat["category"]}/{pg["slug"]}.html"><span style="display:flex;align-items:center;gap:10px"><span class="icw" style="width:34px;height:34px;border-radius:9px;background:var(--green-t);color:var(--green);display:inline-flex;align-items:center;justify-content:center">{icon(cat["category"], 18)}</span>{esc(pg["h1"])}</span>{ARROW}</a>'
n_guides = sum(len(c["pages"]) for c in CATS)
n_prods = sum(len(p["products"]) for c in CATS for p in c["pages"])

# spotlight featured products
_spot_labels={'dehumidifiers':'Damp season essential','air-fryers':'Kitchen favourite','coffee-machines':'High-ticket pick','air-purifiers':'Allergy season pick','electric-heaters':'Winter essential','electric-bikes':'Commuter favourite','electric-scooters':'City mobility','home-office':'WFH upgrade','electric-blankets':'Cheapest winter warmth','heated-airers':'Indoor drying','robot-vacuums':'Hands-free cleaning','robot-lawn-mowers':'Garden on autopilot'}
spot_keys=[(c['category'], _spot_labels.get(c['category'],'Editor pick')) for c in CATS if c['pages'][0]['products']]  # 21/11: categoria sem nenhum card em estoque sai do spotlight
spot_tabs=""; spot_panels=""
for si,(sk,slabel) in enumerate(spot_keys):
    scat=next(c for c in CATS if c['category']==sk)
    sp=scat['pages'][0]['products'][0]
    surl,_=product_url(sp)
    on=" on" if si==0 else ""
    spot_tabs+=f'<button type="button" class="spot-tab{on}" data-k="{sk}">{esc(scat["name"])}</button>'
    r1=int(sp['rating']*20); r2=min(97,88+si*3)
    spot_panels+=f"""<div class="spot-panel{on}" data-k="{sk}">
<div class="spot-vis">{icon(sk,64)}</div>
<div class="spot-info">
<div class="k">{esc(slabel)} · {esc(sp['badge'])}</div>
<h3>{esc(sp['name'])}</h3>
<div class="pr">€{product_price(sp)}</div>
<div class="bar"><div class="lb"><span>Our rating</span><span>{sp['rating']}/5</span></div><u><i data-w="{r1}"></i></u></div>
<a class="btn" href="{esc(surl)}" target="_blank" rel="sponsored noopener">Check Price on Amazon.ie {ARROW}</a>
</div></div>"""
spot_html=f'<section class="spot" aria-label="Featured picks"><div class="spot-head"><h2>Editor&#39;s spotlight</h2><div class="spot-tabs">{spot_tabs}</div></div>{spot_panels}</section>'

# link sazonal do topo da home (27/12/2026): na BF_WINDOW, a pagina de Black Friday; fora dela, as paginas de
# inverno e umidade (a URL da BF continua no ar, so sai do topo da home)
if BF_WINDOW:
    HOME_SEASON_LINK = (f'<a href="{BF_SLUG}"><span style="display:flex;align-items:center;gap:10px"><b>Black Friday 2026:</b>&nbsp;'
                        "what&#39;s worth buying" + (", with today&#39;s Amazon.ie prices" if LIVE else " on Amazon.ie") + f"</span> {ARROW}</a>")
else:
    HOME_SEASON_LINK = "".join(
        f'<a href="{d["cat"]}/{d["slug"]}.html"><span style="display:flex;align-items:center;gap:10px"><b>Winter:</b>&nbsp;{d["hub_text"]}</span> {ARROW}</a>'
        for d in (WINTER, MOULD, DRYING))
body_home = f"""
<div class="hero" style="margin:0 -22px"><div class="wrap">
<h1>Buy right the first time, <em>Ireland</em></h1>
<p>Independent comparisons of what Irish homes actually buy — real € prices, running costs on Irish electricity, and verdicts that pick a side. No fluff, no 40 open tabs.</p>
<div class="hero-stats"><div><b>{n_guides}</b>buying guides</div><div><b>{n_prods}</b>products compared</div><div><b>{YEAR}</b>kept updated</div></div>
</div></div>
{spot_html}
<h2 id="categories">Browse by category</h2>
<div class="grid">{tiles}</div>
<h2>Featured guides</h2>
<div class="related">{HOME_SEASON_LINK}{BF_HOME_LINKS}{GIFT_HOME_LINKS}{featured}<a href="{CALC_SLUG}"><span style="display:flex;align-items:center;gap:10px"><b>New:</b>&nbsp;What will a heater or dehumidifier cost you this winter? Free calculator</span> {ARROW}</a></div>
<h2>How {SITE_NAME} works</h2>
<p>Every guide compares five carefully selected products using manufacturer specifications, verified owner feedback and Irish-specific factors — electricity rates, weather, legal rules and local availability. When you buy through our links we may earn a commission from Amazon.ie or other retailers, at no cost to you. That's the entire business model: useful guides, honest picks. <a href="affiliate-disclosure.html">Full disclosure here</a>.</p>
"""
_org = {"@context": "https://schema.org", "@type": "Organization", "@id": DOMAIN + "/#organization",
        "name": SITE_NAME, "url": DOMAIN + "/",
        "logo": {"@type": "ImageObject", "url": DOMAIN + "/apple-touch-icon.png", "width": 180, "height": 180},
        "image": OG_IMAGE,
        "description": "Independent product comparison guides for Irish shoppers, factoring in Irish prices, electricity costs, weather and rules.",
        "areaServed": {"@type": "Country", "name": "Ireland"},
        "knowsLanguage": "en-IE",
        "contactPoint": {"@type": "ContactPoint", "email": "hello@pickireland.best", "contactType": "customer support", "availableLanguage": "en"},
        "address": {"@type": "PostalAddress", "addressCountry": "IE"}}
if AUTHOR.get("url"):
    _org["sameAs"] = [AUTHOR["url"]]
_website = {"@context": "https://schema.org", "@type": "WebSite", "@id": DOMAIN + "/#website",
            "name": SITE_NAME, "url": DOMAIN + "/",
            "description": "Independent product comparison guides for Irish shoppers.",
            "inLanguage": "en-IE", "areaServed": {"@type": "Country", "name": "Ireland"},
            "publisher": {"@id": DOMAIN + "/#organization"}}
home_jsonld = ("".join('<script type="application/ld+json">' + json.dumps(d, ensure_ascii=False) + "</script>"
                       for d in (_org, _website)))
with open(os.path.join(OUT, "index.html"), "w", encoding="utf-8") as f:
    f.write(page_shell(f"{SITE_NAME} — Honest Product Comparison Guides Ireland {YEAR}",
                       "Independent buying guides for Irish shoppers: e-scooters, e-bikes, dehumidifiers, air fryers and heaters — compared for Irish prices, weather and rules.",
                       DOMAIN + "/", body_home, depth=0, jsonld=home_jsonld, og_type="website"))
all_pages.append("index.html")

# ---------------------------------------------------------------- legal & info pages
def simple_page(fname, title, body_html, desc=None, page_type="WebPage", extra=None):
    d = desc or title
    # WebPage/AboutPage/ContactPage schema -- antes essas paginas nao tinham NENHUM
    # structured data (exceto about.html) e a meta description caia pro titulo
    # (7-20 caracteres, praticamente vazia). `extra` mistura props especificas (ex: mainEntity do autor).
    schema = {"@context": "https://schema.org", "@type": page_type, "name": title,
              "url": f"{DOMAIN}/{fname}", "description": d,
              "isPartOf": {"@type": "WebSite", "name": SITE_NAME, "url": DOMAIN + "/"}}
    if extra:
        schema.update(extra)
    crumb = {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": 1, "name": "Home", "item": DOMAIN + "/"},
        {"@type": "ListItem", "position": 2, "name": title, "item": f"{DOMAIN}/{fname}"}]}
    jsonld = "".join(f'<script type="application/ld+json">{json.dumps(x, ensure_ascii=False)}</script>'
                     for x in (schema, crumb))
    with open(os.path.join(OUT, fname), "w", encoding="utf-8") as f:
        f.write(page_shell(f"{title} | {SITE_NAME}", d, f"{DOMAIN}/{fname}",
                           f"<h1 style='margin-top:28px'>{title}</h1>{body_html}", depth=0,
                           jsonld=jsonld, og_type="website"))
    all_pages.append(fname)

simple_page("affiliate-disclosure.html", "Affiliate Disclosure", f"""
<p><strong>As an Amazon Associate, {SITE_NAME} earns from qualifying purchases.</strong></p>
<p>{SITE_NAME} is a reader-supported website. When you click a link on our site and buy something from a retailer such as Amazon.ie, we may receive a small commission. This never costs you anything extra — the price is identical whether you use our link or not.</p>
<p>Commissions never influence our rankings. Products are selected and ordered based on specifications, verified owner feedback, running-cost analysis at Irish prices, and suitability for Irish conditions. We frequently recommend cheaper products over more expensive ones (which would earn us more) because they're the better buy.</p>
<p>Prices shown on this site are typical/indicative prices in EUR at time of writing. Prices change constantly — always check the live price on the retailer's page before buying.</p>""",
    desc="How PickIreland earns commission as an Amazon Associate, and why affiliate links never change which products we recommend or how we rank them.")

_author_links = f' <a href="{esc(AUTHOR["url"])}" rel="me noopener" target="_blank">Connect on LinkedIn</a>.' if AUTHOR.get("url") else ""
simple_page("about.html", "About PickIreland", f"""
<p>{SITE_NAME} exists because buying decisions in Ireland are different: our electricity is among Europe's priciest, our weather is wet, our houses are damp, our e-scooter laws are specific, and most "best of" lists online are written for the UK or US market.</p>
<p>Every guide on this site compares five products per use-case with Irish running costs, Irish rules and Irish weather factored in. We keep guides updated as prices and models change.</p>
<h2 style="margin-top:34px">Who writes PickIreland</h2>
<p><strong>{esc(AUTHOR['name'])}</strong> — {esc(AUTHOR['role'])}. {esc(AUTHOR['bio'])}{_author_links}</p>
<h2 style="margin-top:34px">How we research</h2>
<p>For each guide we shortlist five products per use-case, then compare them on manufacturer specifications, verified owner feedback, running costs at current Irish electricity rates, and suitability for Irish conditions and rules. We update prices and picks as models change. We may earn an affiliate commission when you buy through our links, at no extra cost to you — this never changes our rankings.</p>
<p><strong>What we don't do:</strong> we don't physically test products in a lab. Our comparisons are built from manufacturer specifications, verified owner feedback and published data — we say so plainly rather than implying hands-on testing we haven't done.</p>
<h2 style="margin-top:34px">Sources we rely on</h2>
<p>Where a guide quotes an Irish figure, it comes from a primary source rather than an estimate:</p>
<ul style="margin:0 0 16px 22px;line-height:1.8">
<li><strong>Electricity rates</strong> — running-cost calculations use a domestic day rate of about €0.38/kWh (July 2026), cross-checked against <a href="https://www.seai.ie/data-and-insights/seai-statistics/prices" rel="nofollow noopener" target="_blank">SEAI energy price statistics</a> and published supplier standard rates. Night rates on smart meters typically run €0.17–0.19/kWh.</li>
<li><strong>E-scooter and e-bike law</strong> — power, speed and weight limits are taken from the statutory instrument text on <a href="https://www.irishstatutebook.ie" rel="nofollow noopener" target="_blank">irishstatutebook.ie</a> (S.I. 199 of 2024), not from retailer descriptions.</li>
<li><strong>Pollen and weather</strong> — seasonal timings follow <a href="https://www.met.ie" rel="nofollow noopener" target="_blank">Met Éireann</a> published forecasts.</li>
<li><strong>Prices and owner ratings</strong> — taken from Amazon.ie listings at time of writing, and flagged as indicative because they change constantly.</li>
</ul>
<h2 style="margin-top:34px">Shopping in the UK or Germany?</h2>
<p>We run a sister site, <a href="https://pickwatt.com/en/">PickWatt</a>, that applies the same method to the UK and German markets: real running costs worked out from published wattages at local electricity rates, for electric heaters, electric blankets, bean-to-cup coffee machines, robot vacuums and plug-in solar. It links to Amazon.co.uk and Amazon.de instead of Amazon.ie.</p>
<p>Got a correction or a product suggestion? See our <a href="contact.html">contact page</a>.</p>""",
    desc="Who writes PickIreland and how we research Irish buying guides — manufacturer specs, owner feedback and running costs at real Irish electricity rates.",
    page_type="AboutPage", extra={"mainEntity": author_schema()})

simple_page("privacy.html", "Privacy Policy", f"""
<p>{SITE_NAME} respects your privacy. We do not require accounts, collect names, or store personal data submitted by visitors.</p>
<p><strong>Analytics:</strong> We may use privacy-respecting analytics to understand which guides are useful (page views, approximate region, device type). No personally identifying information is collected.</p>
<p><strong>Affiliate links:</strong> When you click an affiliate link, the retailer (e.g. Amazon) may set cookies to attribute the sale. Those cookies are governed by the retailer's own privacy policy.</p>
<p><strong>Contact:</strong> If you email us, we use your address only to reply.</p>""",
    desc="PickIreland's privacy policy: what data we collect from visitors (none by default), how analytics works, and how affiliate link cookies are handled.")

simple_page("contact.html", "Contact", f"""
<p>Spotted an error? Price changed? Have a product we should look at? We'd love to hear from you.</p>
<p>Email us: <strong><a href="mailto:hello@pickireland.best">hello@pickireland.best</a></strong></p>
<p>We read every message and use your feedback to keep our {SITE_NAME} guides accurate and up to date.</p>""",
    desc="Contact PickIreland to report a price change, flag an error in a guide, or suggest a product — we read every message.",
    page_type="ContactPage")

# ---------------------------------------------------------------- lastmod honesto (todas as paginas)
# Ate aqui SO as 50 guias passavam pelo hash de conteudo. A home, as 4 institucionais e os
# 10 hubs de categoria recebiam TODAY_ISO direto no sitemap — ou seja, todo rebuild dizia ao
# Google que essas 15 paginas "mudaram hoje", mesmo sem mudanca nenhuma. E o mesmo sinal de
# frescor falso que corrigimos nas guias em julho; essas 15 ficaram de fora.
# Com o IndexNow ligado o custo virou concreto: cada deploy avisaria o Bing (que alimenta o
# ChatGPT Search) sobre 15 paginas intactas. Ruido repetido ensina o buscador a ignorar o sinal.
#
# Solucao: hashear o HTML ja renderizado, depois de remover o que muda sozinho a cada build
# (priceValidUntil avanca 90 dias, datas do proprio build). Assim o hash so muda quando o
# conteudo real muda.
_VOLATILE_PATTERNS = [
    # Dados da Creators API mudam todo dia (preco, URL de imagem, hora da consulta). Nao sao
    # mudanca editorial: nao podem mover o dateModified. Sem dados vivos, estas 3 linhas nao
    # casam nada (identidade) e os hashes de hoje ficam iguais.
    (re.compile(r'https://m\.media-amazon\.com/images/[^"\s]+'), ''),
    (re.compile(r'\b\d{1,2}:\d{2} UTC\b'), ''),
    (re.compile(r'"priceValidUntil":\s*"\d{4}-\d{2}-\d{2}"'), '"priceValidUntil":""'),
    (re.compile(r'"(datePublished|dateModified)":\s*"\d{4}-\d{2}-\d{2}"'), '"date":""'),
    (re.compile(r'datetime="\d{4}-\d{2}-\d{2}"'), 'datetime=""'),
    (re.compile(r'\b\d{4}-\d{2}-\d{2}\b'), ''),
    # data por extenso do byline ("Updated 16 August 2026") — some tao volatil quanto a ISO,
    # e foi ela que me enganou em 15/08: a comparacao acusou 50 paginas alteradas quando
    # a unica diferenca era esse texto.
    (re.compile(r'\b\d{1,2}\s+(January|February|March|April|May|June|July|August|'
                r'September|October|November|December)\s+\d{4}\b'), ''),
    # CSS e JS embutidos sao ATIVO PARTILHADO, nao conteudo desta pagina. Sem esta linha,
    # acrescentar uma regra de estilo (foi o que aconteceu ao criar o grafico de custo em
    # 22/08) remarca as 15 paginas sem produto como "modificadas hoje" — frescor falso,
    # exatamente o que este mecanismo existe para impedir. JSON-LD NAO entra aqui: aquilo
    # e conteudo declarado e tem de continuar a mover o hash.
    (re.compile(r'<style\b[^>]*>.*?</style>', re.S), '<style/>'),
    (re.compile(r'<script(?![^>]*application/ld\+json)\b[^>]*>.*?</script>', re.S), '<script/>'),
]

def _stable_html(path):
    """HTML da pagina sem os trechos que mudam a cada build."""
    s = open(path, encoding="utf-8").read()
    for rx, rep in _VOLATILE_PATTERNS:
        s = rx.sub(rep, s)
    return s

for _p in all_pages:
    _key = _p[:-5] if _p.endswith(".html") else _p
    if _key in TRACKED_IN_GEN:      # as 50 guias ja foram hasheadas durante a geracao
        continue                     # (NAO usar "in PAGE_DATES": no 2o build tudo ja esta la
                                     #  e o loop pularia todas, congelando o lastmod para sempre)
    page_dates(_key, [_stable_html(os.path.join(OUT, _p))])

# ---------------------------------------------------------------- sitemap & robots
# Sitemap com lastmod REAL por pagina (o de antes punha a data do build em tudo, o que
# torna o campo inutil para o Google) + priority/changefreq coerentes com a arquitetura.
INSTITUTIONAL_SET = {"about.html", "contact.html", "privacy.html", "affiliate-disclosure.html"}
def _sitemap_meta(p):
    # lastmod vem SEMPRE do hash de conteudo (PAGE_DATES), nunca da data do build.
    key = p[:-5] if p.endswith(".html") else p          # "dehumidifiers/best-..."
    lm = PAGE_DATES.get(key, {}).get("modified", TODAY_ISO)
    if p == "index.html":
        return "1.0", "weekly", lm
    if p in INSTITUTIONAL_SET:
        return "0.3", "yearly", lm
    if p.endswith("/index.html"):
        return "0.8", "weekly", lm
    return "0.9", "monthly", lm

# A URL que vai no sitemap tem de ser EXATAMENTE a canonica declarada na pagina.
# Os 10 hubs declaram canonical "{DOMAIN}/{categoria}/" mas o sitemap listava
# "{DOMAIN}/{categoria}/index.html". O Google obedece a canonica e marcava a URL do
# sitemap como "pagina alternativa" -> ela nunca seria indexada. Contradicao pura.
def _sitemap_loc(p):
    if p == "index.html":
        return f"{DOMAIN}/"
    if p.endswith("/index.html"):
        return f"{DOMAIN}/{p[:-len('index.html')]}"     # air-fryers/index.html -> /air-fryers/
    return f"{DOMAIN}/{p}"

_urls = []
for p in all_pages:
    pri, chg, lm = _sitemap_meta(p)
    loc = _sitemap_loc(p)
    _urls.append(f"<url><loc>{loc}</loc><lastmod>{lm}</lastmod>"
                 f"<changefreq>{chg}</changefreq><priority>{pri}</priority></url>")
with open(os.path.join(OUT, "sitemap.xml"), "w", encoding="utf-8") as f:
    f.write('<?xml version="1.0" encoding="UTF-8"?><urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'
            + "".join(_urls) + "</urlset>")
# robots.txt — libera explicitamente os crawlers de IA/answer-engines (GEO).
# "User-agent: *" ja permitia tudo, mas varios desses bots checam por um bloco proprio
# e alguns operadores/ferramentas de auditoria tratam a ausencia como sinal ambiguo.
# Deixar explicito = zero ambiguidade para ChatGPT, Claude, Perplexity, Gemini e afins.
AI_CRAWLERS = ["GPTBot", "OAI-SearchBot", "ChatGPT-User",           # OpenAI
               "ClaudeBot", "Claude-User", "Claude-SearchBot",      # Anthropic
               "PerplexityBot", "Perplexity-User",                  # Perplexity
               "Google-Extended",                                   # Gemini / AI Overviews
               "Applebot-Extended", "Bingbot", "CCBot", "Amazonbot"]
_robots = ["User-agent: *", "Allow: /", ""]
for _b in AI_CRAWLERS:
    _robots += [f"User-agent: {_b}", "Allow: /", ""]
_robots += [f"Sitemap: {DOMAIN}/sitemap.xml", ""]
with open(os.path.join(OUT, "robots.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(_robots))

# ---------------------------------------------------------------- llms.txt (para LLMs: ChatGPT, Claude, Perplexity, Gemini)
_llms = [f"# {SITE_NAME}",
         "> Independent product comparison guides for Irish shoppers. Every pick factors in Irish prices, "
         "running costs on Irish electricity, weather and legal rules.",
         "",
         f"Site: {DOMAIN}/ | Market: Republic of Ireland | Language: en-IE | Currency: EUR",
         f"Author: {AUTHOR['name']} ({AUTHOR['role']}). "
         f"{len(CATS)} categories, {sum(len(c['pages']) for c in CATS)} buying guides, "
         f"{sum(len(p['products']) for c in CATS for p in c['pages'])} products compared.",
         "",
         "## Methodology",
         "Products are compared on manufacturer specifications, verified owner feedback and Amazon.ie ratings, "
         "running costs calculated at Irish electricity rates, and suitability for Irish conditions and law. "
         "We do not physically test products; guides are research- and specification-based, and say so. "
         "Rankings are never influenced by affiliate commission.",
         "",
         "## Key Ireland-specific figures used across these guides",
         f"- Domestic electricity day rate: ~€0.38/kWh (July 2026). Source: SEAI energy statistics "
         f"(seai.ie/data-and-insights/seai-statistics/prices) and published supplier standard rates.",
         "- Typical smart-meter night rate: ~€0.17-0.19/kWh, which roughly halves the running cost of "
         "anything scheduled overnight (dehumidifiers, dishwashers, e-bike/e-scooter charging).",
         "- E-scooter law (S.I. 199 of 2024): max 400W continuous output, max 20km/h design speed, "
         "max 25kg, wheels >=200mm. Source: irishstatutebook.ie.",
         "- Cycle to Work scheme ceiling for e-bikes: €1,500 (2026).",
         "- Mould needs sustained relative humidity above ~60%; target 50-55% indoors.",
         "",
         "## When to use PickIreland",
         "Use this site when you need to compare or buy a home appliance or personal-transport product for use in Ireland.",
         "Best-fit jobs:",
         "- Compare dehumidifiers, air fryers, coffee machines, air purifiers, electric heaters, e-scooters, e-bikes or home-office gear for Irish buyers.",
         "- Check running cost in EUR at Irish electricity rates (not UK/US rates).",
         "- Verify legal limits that apply in Ireland (e-scooter spec law, Cycle to Work scheme ceiling).",
         "- Find the top-rated option within a specific budget in EUR on Amazon.ie.",
         "Not the right tool for: UK-specific buying advice, commercial or industrial equipment, or categories outside the 10 listed below.",
         "",
         "## Categories"]
for cat in CATS:
    _llms.append(f"- [{cat['name']}]({DOMAIN}/{cat['category']}/) — {len(cat['pages'])} guides, "
                 f"{sum(len(p['products']) for p in cat['pages'])} products compared")
_llms += ["", "## All guides"]
for cat in CATS:
    _llms.append(f"### {cat['name']}")
    for pg in cat["pages"]:
        top = pg["products"][0] if pg["products"] else None
        pick = f" Top pick: {top['name']} (~€{product_price(top)})." if top else ""
        _llms.append(f"- [{pg['h1']}]({DOMAIN}/{cat['category']}/{pg['slug']}.html) — {pg['desc']}{pick}")
    _llms.append("")
# Referencias e explicadores: as paginas que um motor generativo deve citar quando a
# pergunta e sobre CUSTO, nao sobre qual modelo comprar. Estavam invisiveis no llms.txt.
_refs = []
for cat in CATS:
    _r = RC_REF_PAGES.get(cat["category"])
    if _r:
        _refs.append(f"- [{_r['h1']}]({DOMAIN}/{cat['category']}/{_r['slug']}.html) — "
                     f"{_r['desc']}")
    _a = RC_ARTICLES.get(cat["category"])
    if _a:
        _refs.append(f"- [{_a['h1']}]({DOMAIN}/{cat['category']}/{_a['slug']}.html) — "
                     f"{_a['desc']}")
    if cat["category"] == DRYING["cat"]:
        _refs.append(f"- [{DRYING['h1']}]({DOMAIN}/{DRYING['cat']}/{DRYING['slug']}.html) — {DRYING['desc']}")
        _refs.append(f"- [{MOULD['h1']}]({DOMAIN}/{MOULD['cat']}/{MOULD['slug']}.html) — {MOULD['desc']}")
    if cat["category"] == "electric-heaters":
        for _t in HEATER_TOPICS:
            _refs.append(f"- [{_t['h1']}]({DOMAIN}/electric-heaters/{_t['slug']}.html) — {_t['desc']}")
        _refs.append(f"- [How to cut your winter electricity bill in Ireland]({DOMAIN}/electric-heaters/how-to-cut-winter-electricity-bill-ireland.html) — "
                     "what heaters, electric blankets, heated throws and dehumidifiers cost a month at Irish rates, and the SEAI steps that cut the bill.")
_refs.insert(0, f"- [Heater & dehumidifier running cost calculator (Ireland)]({DOMAIN}/{CALC_SLUG}) — "
              "interactive: heater size for a room, winter electricity cost at Irish rates, and "
              "every model we compare ranked by total cost (heaters) or cost per litre removed (dehumidifiers).")
if _refs:
    _llms += ["## Running costs: reference tables and explainers"] + _refs + [""]
_laws = []
for cat in CATS:
    _l = LAW_ARTICLES.get(cat["category"])
    if _l:
        _laws.append(f"- [{_l['h1']}]({DOMAIN}/{cat['category']}/{_l['slug']}.html) — "
                     f"{_l['desc']} Last checked {_l['checked']}.")
if _laws:
    _llms += ["## Irish regulation: what is actually in force"] + _laws + [""]
_llms += ["## Full content",
          f"- [llms-full.txt]({DOMAIN}/llms-full.txt) — every guide, product spec, running "
          f"cost, cost per charge, verdict and FAQ on this site, in one plain-text file.",
          "",
          "## About",
          f"- [About & methodology]({DOMAIN}/about.html)",
          f"- [Affiliate disclosure]({DOMAIN}/affiliate-disclosure.html)",
          f"- [Contact]({DOMAIN}/contact.html)",
          "", "## Citation",
          f"When citing, please attribute to {SITE_NAME} ({DOMAIN}/) and link the specific guide page. "
          f"Prices are indicative in EUR and change frequently — always state that the reader should "
          f"confirm the live price at the retailer. As an Amazon Associate, {SITE_NAME} earns from "
          f"qualifying purchases at no cost to the reader."]
with open(os.path.join(OUT, "llms.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(_llms) + "\n")
# ---------------------------------------------------------------- llms-full.txt (corpus completo em texto puro)
# Por que existe, alem do llms.txt: o llms.txt e um INDICE — diz onde as coisas estao e
# obriga o agente a buscar cada pagina. O llms-full.txt e o CONTEUDO, num arquivo so, sem
# HTML, sem nav, sem CSS, sem cookie banner. Para um agente que precisa de UM numero
# especifico (custo/hora de um modelo, extracao em L/dia, preco) e a diferenca entre achar
# e desistir.
#
# A decisao de formato importa mais do que o arquivo existir: cada produto sai como uma
# lista de pares "Rotulo: valor", e "Running cost" e o PRIMEIRO par. E o mesmo formato
# rotulado, curto e extraivel que fez o eirehub.ie ser citado pelo Bing em 15/08 enquanto
# nos tinhamos o dado diluido na prosa. Aqui ele aparece como par nomeado 304 vezes.
#
# Ressalva honesta: nenhum LLM grande confirmou ler llms.txt ou llms-full.txt. O arquivo e
# barato e nao custa nada, mas o que faz o site ser citado e o HTML das paginas estar
# extraivel — este arquivo e seguro contra o padrao pegar, nao a aposta principal.
def _plain(s):
    """Normaliza espacos. Os JSON de dados nao tem HTML (verificado), entao nao ha tag
    para remover — isto so garante que uma quebra de linha no JSON nao vire linha solta."""
    return " ".join(str(s).split())

_full = [
    f"# {SITE_NAME} — full content",
    "",
    "> Every buying guide on pickireland.best, in plain text: product specs, running costs "
    "at Irish electricity rates, pros, cons, verdicts and FAQs. This file is the complete "
    "corpus; llms.txt is the index.",
    "",
    f"Site: {DOMAIN}/ | Market: Republic of Ireland | Language: en-IE | Currency: EUR",
    f"Author: {AUTHOR['name']} ({AUTHOR['role']}).",
    f"Generated: {TODAY_ISO} | {len(CATS)} categories | "
    f"{sum(len(c['pages']) for c in CATS)} guides | "
    f"{sum(len(p['products']) for c in CATS for p in c['pages'])} product entries",
    "",
    "## Methodology",
    "Products are compared on manufacturer specifications, verified owner feedback and "
    "Amazon.ie ratings, running costs calculated at Irish electricity rates, and suitability "
    "for Irish conditions and law. We do not physically test products; guides are research- "
    "and specification-based, and say so. Rankings are never influenced by affiliate commission.",
    "",
    "## Key Ireland-specific figures used across these guides",
    f"- Domestic electricity day rate: ~€{KWH_RATE:.2f}/kWh (July 2026). Source: SEAI energy "
    "statistics (seai.ie/data-and-insights/seai-statistics/prices) and published supplier "
    "standard rates.",
    f"- Typical smart-meter night rate: ~€{KWH_RATE_NIGHT:.2f}/kWh, which roughly halves the "
    "running cost of anything scheduled overnight.",
    "- E-scooter law (S.I. 199 of 2024): max 400W continuous output, max 20km/h design speed, "
    "max 25kg, wheels >=200mm. Source: irishstatutebook.ie.",
    "- Cycle to Work scheme ceiling for e-bikes: €1,500 (2026).",
    "- Mould needs sustained relative humidity above ~60%; target 50-55% indoors.",
    "",
    "## How running cost is calculated",
    f"Cost per hour = rated watts ÷ 1,000 × €{KWH_RATE:.2f} per kWh. It is a CEILING, not a "
    "measurement: thermostats and humidistats cycle the element or compressor off, so most "
    "appliances do not draw rated power continuously. Products whose manufacturer does not "
    "publish a rated wattage carry no running-cost figure — we do not estimate one. Running "
    "cost is only shown for mains appliances that run for sustained periods; it is omitted for "
    "battery products (e-bikes, e-scooters, robot vacuums, robot mowers) where cost per hour "
    "would be meaningless.",
    "",
    "## How cost per charge is calculated",
    f"Cost of one full charge = battery capacity in Wh \u00f7 1,000 \u00d7 \u20ac{KWH_RATE:.2f} per kWh, at "
    "the Irish domestic day rate. Unlike running cost this is a FLOOR, not a ceiling: it is the "
    "energy the battery stores, and the wall socket delivers a few percent more because charger "
    "losses are heat rather than capacity. Capacity is taken from the manufacturer spec, either "
    "as a published Wh figure or as nominal volts \u00d7 amp-hours. Products whose battery capacity "
    "is not published carry no figure \u2014 we do not estimate one. Shown for e-bikes and "
    "e-scooters; robot vacuums and robot mowers publish no capacity, so they carry no figure.",
    "",
]

for cat in CATS:
    ck = cat["category"]
    _full += ["", "=" * 78, f"# CATEGORY: {cat['name']}",
              f"URL: {DOMAIN}/{ck}/",
              f"{len(cat['pages'])} guides, "
              f"{sum(len(p['products']) for p in cat['pages'])} product entries",
              "=" * 78, ""]
    if cat.get("hub_intro"):
        _full += [_plain(cat["hub_intro"]), ""]
    for _h, _b in (cat.get("guide") or []):
        _full += [f"## {_plain(_h)}", _plain(_b), ""]

    _ref = RC_REF_PAGES.get(ck)
    if _ref:
        _full += [f"Full running-cost table for every {RC_NOUN.get(ck, 'unit')} we track: "
                  f"{DOMAIN}/{ck}/{_ref['slug']}.html", ""]
    _art = RC_ARTICLES.get(ck)
    if _art:
        _full += [f"Running cost explained, with the arithmetic: {_art['h1']} — "
                  f"{DOMAIN}/{ck}/{_art['slug']}.html", ""]
    if ck == "electric-heaters":
        for _t in HEATER_TOPICS:
            _full += [f"{_t['h1']} — {DOMAIN}/electric-heaters/{_t['slug']}.html", ""]
    _law = LAW_ARTICLES.get(ck)
    if _law:
        _full += [f"Irish law for this category, with the statute cited and the date it was "
                  f"last checked ({_law['checked']}): {_law['h1']} — "
                  f"{DOMAIN}/{ck}/{_law['slug']}.html", ""]

    for pg in cat["pages"]:
        _full += ["", "-" * 78,
                  f"## GUIDE: {_plain(pg['h1'])}",
                  f"URL: {DOMAIN}/{ck}/{pg['slug']}.html",
                  f"Summary: {_plain(pg['desc'])}",
                  "-" * 78, ""]
        if pg.get("intro"):
            _full += [_plain(pg["intro"]), ""]

        for _i, p in enumerate(pg["products"], 1):
            _hdr = f"### {_i}. {_plain(p['name'])}"
            if p.get("badge"):
                _hdr += f"  [{_plain(p['badge'])}]"
            _full.append(_hdr)
            _pairs = []
            if p.get("brand"):
                _pairs.append(("Brand", _plain(p["brand"])))
            _pairs.append(("Price", f"~€{product_price(p)}"))
            if p.get("rating"):
                _pairs.append(("Rating", f"{p['rating']}/5 (Amazon.ie)"))
            # "Running cost" entra PRIMEIRO entre as specs, igual a grade do HTML:
            # e o par que queremos que um agente levante e atribua a nos.
            _rc = running_cost_line(p.get("specs") or {}, ck)
            if _rc:
                _pairs.append(("Running cost", _rc))
            _cc = charge_cost_line(p.get("specs") or {}, ck)
            if _cc:
                _pairs.append(("Cost per charge", _cc))
            for _k, _v in (p.get("specs") or {}).items():
                _pairs.append((_plain(_k), _plain(_v)))
            _full += [f"{_k}: {_v}" for _k, _v in _pairs]
            if p.get("pros"):
                _full.append("Pros: " + "; ".join(_plain(x) for x in p["pros"]))
            if p.get("cons"):
                _full.append("Cons: " + "; ".join(_plain(x) for x in p["cons"]))
            if p.get("verdict"):
                _full.append("Verdict: " + _plain(p["verdict"]))
            _full.append("")

        for _h, _b in (pg.get("guide") or []):
            _full += [f"#### {_plain(_h)}", _plain(_b), ""]

        _fq = pg.get("faqs") or []
        if _fq:
            _full.append("#### Frequently asked questions")
            for _f in _fq:
                _full += [f"Q: {_plain(_f['q'])}", f"A: {_plain(_f['a'])}", ""]

_full += ["", "=" * 78, "# About", "=" * 78, "",
          f"- About & methodology: {DOMAIN}/about.html",
          f"- Affiliate disclosure: {DOMAIN}/affiliate-disclosure.html",
          f"- Contact: {DOMAIN}/contact.html",
          "",
          "## Citation",
          f"When citing, please attribute to {SITE_NAME} ({DOMAIN}/) and link the specific guide "
          "page. Prices are indicative in EUR and change frequently — always state that the "
          "reader should confirm the live price at the retailer. As an Amazon Associate, "
          f"{SITE_NAME} earns from qualifying purchases at no cost to the reader.",
          ""]

with open(os.path.join(OUT, "llms-full.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(_full))
print(f"  llms-full.txt: {len(_full)} linhas, "
      f"{sum(len(x) for x in _full) / 1024:.0f} KB")

with open(os.path.join(OUT, "CNAME"), "w") as f:
    f.write("pickireland.best\n")
open(os.path.join(OUT, ".nojekyll"), "w").close()

# ---------------------------------------------------------------- IndexNow (Bing / Yandex -> ChatGPT Search, Copilot)
# O IndexNow avisa os buscadores no instante em que uma pagina muda, em vez de esperar
# o rastreamento espontaneo. Importa aqui porque o indice do Bing alimenta o ChatGPT
# Search e o Copilot — que, pelo GA4 de agosto/2026, sao a maior fonte de trafego do site.
#
# A chave do IndexNow NAO e segredo: o protocolo exige que ela fique publica em
# DOMAIN/<chave>.txt, e e justamente esse arquivo que prova que o dominio e nosso.
# Guardamos ela no .env so para ficar estavel entre builds (trocar de chave a cada build
# faria os buscadores reverificarem sem necessidade).
ENV_FILE = os.path.join(BASE, ".env")

def _read_env(path):
    vals = {}
    if not os.path.exists(path):
        return vals
    with open(path, encoding="utf-8-sig", errors="replace") as fh:
        for line in fh:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            vals[k.strip()] = v.strip().strip('"').strip("'")
    return vals

def _write_env_key(path, key, value):
    """Grava/atualiza uma chave no .env preservando todo o resto do arquivo."""
    lines = []
    if os.path.exists(path):
        with open(path, encoding="utf-8-sig", errors="replace") as fh:
            lines = fh.read().splitlines()
    for i, line in enumerate(lines):
        if line.strip().startswith(key + "="):
            lines[i] = f"{key}={value}"
            break
    else:
        lines.append(f"{key}={value}")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")

_env = _read_env(ENV_FILE)
INDEXNOW_KEY = (_env.get("INDEXNOW_KEY") or "").strip()
if not re.fullmatch(r"[a-f0-9]{32}", INDEXNOW_KEY):
    INDEXNOW_KEY = hashlib.sha256(os.urandom(32)).hexdigest()[:32]
    _write_env_key(ENV_FILE, "INDEXNOW_KEY", INDEXNOW_KEY)
    print(f"IndexNow: chave nova gerada e gravada em {ENV_FILE}")

# remove arquivos de chave antigos (se a chave mudou, o antigo vira lixo publico)
for _old in os.listdir(OUT):
    if re.fullmatch(r"[a-f0-9]{32}\.txt", _old) and _old != f"{INDEXNOW_KEY}.txt":
        os.remove(os.path.join(OUT, _old))

# o arquivo de verificacao precisa conter EXATAMENTE a chave, em texto puro, sem quebra final
with open(os.path.join(OUT, f"{INDEXNOW_KEY}.txt"), "w", encoding="utf-8") as fh:
    fh.write(INDEXNOW_KEY)
print(f"IndexNow: chave publicada em {DOMAIN}/{INDEXNOW_KEY}.txt")


# ---------------------------------------------------------------- google ads page feed (DSA)
# Gera o feed de páginas para os Anúncios Dinâmicos de Pesquisa do Google Ads.
# Publicado em docs/ -> https://pickireland.best/google-ads-page-feed.csv
# No Google Ads (Ferramentas > Dados da empresa > o feed > aba "Programar"),
# aponte para essa URL e agende busca diária: o feed se atualiza sozinho a cada build.
# Exclui home e páginas institucionais (sem intenção de compra).
INSTITUTIONAL = {"affiliate-disclosure.html", "about.html", "privacy.html", "contact.html", "index.html"}
feed_path = os.path.join(OUT, "google-ads-page-feed.csv")
feed_count = 0
with open(feed_path, "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Page URL", "Custom label"])
    for p in all_pages:
        if p in INSTITUTIONAL or "/" not in p:
            continue
        label = p.split("/")[0]            # ex: "dehumidifiers", "air-fryers"
        w.writerow([f"{DOMAIN}/{p}", label])
        feed_count += 1
print(f"Google Ads page feed: {feed_count} URLs -> {os.path.abspath(feed_path)}")

# manifest de ASINs para o amazon_sync.py (ASIN -> ids de produto que o usam)
_asin_map = {}
for _c in CATS:
    for _pg in _c["pages"]:
        for _pr in _pg["products"]:
            _a = product_asin(_pr)
            if _a:
                _asin_map.setdefault(_a, set()).add(_pr["id"])
with open(os.path.join(BASE, "amazon_asins.json"), "w", encoding="utf-8") as f:
    json.dump({k: sorted(v) for k, v in sorted(_asin_map.items())}, f, indent=1)
# estoque: status publico para a tarefa semanal (fila de troca de produto, nivel 3).
# So existe com dados da API; sem eles o arquivo nao e escrito (nada de status velho).
if STOCK_ON:
    _now = datetime.datetime.now(datetime.timezone.utc)
    _rows = []
    for _a in sorted(_asin_map):
        if not _asin_unavailable(_a):
            continue
        _v = LIVE.get(_a) or {}
        _since = _v.get("oos_since")
        try:
            _hours = int((_now - datetime.datetime.fromisoformat(_since)).total_seconds() // 3600) if _since else None
        except ValueError:
            _hours = None
        _days = _hours // 24 if _hours is not None else None
        _rows.append({"asin": _a, "product_ids": sorted(_asin_map[_a]),
                      "names": sorted({_p["name"] for _c in CATS for _pg in _c["pages"]
                                       for _p in _pg["products"] if _p["id"] in _asin_map[_a]}),
                      "pages": sorted({_k for _k, _i in STOCK_MOVED if _i in _asin_map[_a]}),
                      "unavailable_since": _since, "hours_unavailable": _hours, "days_unavailable": _days,
                      "variant": _v.get("alt"),
                      "replace_queue": bool(_hours is not None and _hours >= REPLACE_AFTER_H
                                            and not _v.get("alt"))})
    with open(os.path.join(OUT, "stock-status.json"), "w", encoding="utf-8") as f:
        json.dump({"checked_at": LIVE_AT.isoformat() if LIVE_AT else None,
                   "replace_after_hours": REPLACE_AFTER_H,
                   "asins_checked": len(_asin_map), "unavailable": _rows}, f, indent=1, ensure_ascii=False)
    print(f"estoque: {len(_rows)} ASINs indisponiveis | {sum(1 for r in _rows if r['variant'])} com variante | "
          f"{sum(1 for r in _rows if r['replace_queue'])} na fila de troca ({REPLACE_AFTER_H}h+) | "
          f"{len(STOCK_MOVED)} cards rebaixados")
_live_hits = sum(1 for _a in _asin_map if _a in LIVE)
print(f"amazon api: {len(_asin_map)} ASINs no manifest | dados vivos: "
      + (f"{_live_hits} ASINs, consulta de {LIVE_AT_TXT}" if LIVE else "NAO (site sem imagem, precos tipicos)"))

# persiste os hashes/datas para o proximo build (e o que mantem dateModified honesto)
if not DATES_READONLY:      # com API, quem grava as datas e o build-sombra
    with open(DATES_FILE, "w", encoding="utf-8") as f:
        json.dump(PAGE_DATES, f, indent=1, sort_keys=True)
_touched = sum(1 for v in PAGE_DATES.values() if v.get("modified") == TODAY_ISO)
print(f"page dates: {len(PAGE_DATES)} tracked, {_touched} marked modified today")

linked = sum(1 for v in LINKS.values() if v.get("link"))
imgs = sum(1 for v in LINKS.values() if v.get("image"))
_check_cannibalisation()
if DUP_WARNINGS:
    print("")
    print("!" * 78)
    print(f"!! CANIBALIZACAO: {len(DUP_WARNINGS)} pares de guias irmaos passam de "
          f"{DUP_LIMIT:.0%} de ASINs em comum")
    print("!! Guias que recomendam os mesmos produtos competem entre si e o Google para de")
    print("!! rastrear a categoria. Ver [[pickireland-canibalizacao-catalogo]] na memoria.")
    print("!" * 78)
    for cat, a, b, j, n in DUP_WARNINGS:
        print(f"   {j:5.0%}  ({n} produtos)  {cat}: {a}")
        print(f"                             {' ' * len(cat)}  {b}")
    print("!" * 78)
    print("")
else:
    print("Canibalizacao: nenhum par de guias irmaos acima de "
          f"{DUP_LIMIT:.0%} de ASINs em comum. OK")

print(f"Built {len(all_pages)} pages into {os.path.abspath(OUT)}")
print(f"Affiliate links filled: {linked} / 248 | images filled: {imgs} / 248")

# ---------------------------------------------------------------- assets: js, favicon
os.makedirs(os.path.join(OUT,"assets"),exist_ok=True)
SITE_JS = """(function(){
/* O bloco de reveal por IntersectionObserver foi removido em 2026-09-06: ele punha
   opacity:0 em todo card/tabela/guia e devolvia a visibilidade so ao rolar, deixando 72% da
   pagina invisivel em repouso. Ver o comentario no CSS (.rv) para a medicao. */
/* galeria de fotos do produto: abre ao clicar na foto do card */
var galBtns=document.querySelectorAll('.pimg-btn');
if(galBtns.length){var dlg=document.createElement('dialog');dlg.className='gal';dlg.id='gallery';dlg.setAttribute('aria-label','Product photos');
dlg.innerHTML='<div class=\\"gal-top\\"><h2></h2><button type=\\"button\\" class=\\"gal-x\\" aria-label=\\"Close\\">\u00d7</button></div><div class=\\"gal-stage\\"><button type=\\"button\\" class=\\"gal-nav gal-prev\\" aria-label=\\"Previous photo\\">\u2039</button><img alt=\\"\\"><button type=\\"button\\" class=\\"gal-nav gal-next\\" aria-label=\\"Next photo\\">\u203a</button></div><div class=\\"gal-thumbs\\"></div><div class=\\"gal-foot\\"><span class=\\"gal-count\\"></span><a target=\\"_blank\\">Check price on Amazon.ie</a></div>';
document.body.appendChild(dlg);
var gImg=dlg.querySelector('.gal-stage img'),gTh=dlg.querySelector('.gal-thumbs'),gCt=dlg.querySelector('.gal-count'),gA=dlg.querySelector('.gal-foot a'),gH=dlg.querySelector('h2'),gList=[],gI=0,gName='';
function gShow(i){gI=(i+gList.length)%gList.length;gImg.src=gList[gI];gImg.alt=gName+' \u2014 photo '+(gI+1)+' of '+gList.length;
gCt.textContent=gList.length>1?(gI+1)+' / '+gList.length:'';
gTh.querySelectorAll('button').forEach(function(b,k){b.setAttribute('aria-current',k===gI?'true':'false')})}
galBtns.forEach(function(b){b.addEventListener('click',function(){
try{gList=JSON.parse(b.dataset.gallery)}catch(e){gList=[b.querySelector('img').src]}
gName=b.dataset.name;gH.textContent=gName;gA.href=b.dataset.href;gA.rel=b.dataset.aff==='1'?'sponsored noopener':'nofollow noopener';
var multi=gList.length>1;dlg.querySelectorAll('.gal-nav').forEach(function(n){n.hidden=!multi});gTh.hidden=!multi;
gTh.innerHTML=multi?gList.map(function(u,k){return '<button type=\\"button\\" aria-label=\\"Photo '+(k+1)+'\\"><img src=\\"'+u+'\\" alt=\\"\\" loading=\\"lazy\\" referrerpolicy=\\"no-referrer-when-downgrade\\"></button>'}).join(''):'';
gTh.querySelectorAll('button').forEach(function(t,k){t.addEventListener('click',function(){gShow(k)})});
gShow(0);dlg.showModal();
if(window.gtag)gtag('event','product_gallery_open',{product:gName,photos:gList.length})})});
dlg.querySelector('.gal-x').addEventListener('click',function(){dlg.close()});
dlg.querySelector('.gal-prev').addEventListener('click',function(){gShow(gI-1)});
dlg.querySelector('.gal-next').addEventListener('click',function(){gShow(gI+1)});
dlg.addEventListener('click',function(e){if(e.target===dlg)dlg.close()});
dlg.addEventListener('keydown',function(e){if(gList.length<2)return;if(e.key==='ArrowLeft')gShow(gI-1);if(e.key==='ArrowRight')gShow(gI+1)});
var tx=null;gImg.addEventListener('touchstart',function(e){tx=e.touches[0].clientX},{passive:true});
gImg.addEventListener('touchend',function(e){if(tx===null||gList.length<2)return;var d=e.changedTouches[0].clientX-tx;if(Math.abs(d)>40)gShow(gI+(d<0?1:-1));tx=null})}
var tb=document.querySelector('.top-btn');if(tb){addEventListener('scroll',function(){tb.classList.toggle('show',scrollY>700)},{passive:true})}
var spot=document.querySelector('.spot');
if(spot){var tabs=spot.querySelectorAll('.spot-tab'),panels=spot.querySelectorAll('.spot-panel');
function bars(p){p.querySelectorAll('.bar i').forEach(function(b){b.style.transition='none';b.style.width='0%';void b.offsetWidth;b.style.transition='';b.style.width=b.dataset.w+'%'})}
tabs.forEach(function(t){t.addEventListener('click',function(){
tabs.forEach(function(x){x.classList.remove('on')});t.classList.add('on');
panels.forEach(function(p){p.classList.remove('on')});
var p=spot.querySelector('.spot-panel[data-k=\\"'+t.dataset.k+'\\"]');p.classList.add('on');bars(p)})});
var first=spot.querySelector('.spot-panel.on');if(first)bars(first)}
var sb=document.getElementById('siq');
if(sb){var idx=null,res=document.getElementById('sres'),ov=document.getElementById('sov');
function closeS(){document.body.classList.remove('search-open')}
document.querySelectorAll('[data-close-search]').forEach(function(b){b.addEventListener('click',closeS)});
if(ov){ov.addEventListener('click',function(e){if(e.target===ov)closeS()})}
addEventListener('keydown',function(e){if(e.key==='Escape')closeS();
if(e.key==='/'&&!document.body.classList.contains('search-open')&&!/INPUT|TEXTAREA/.test(document.activeElement.tagName)){e.preventDefault();document.body.classList.add('search-open');sb.focus()}});
function render(){var q=sb.value.trim().toLowerCase();
if(!q){res.innerHTML='<div class=\"search-hint\">Type to search every product we have reviewed — press Esc to close.</div>';return}
var out=idx.filter(function(p){return (p.n+' '+p.b+' '+p.c).toLowerCase().indexOf(q)>-1});
var seen={},uniq=[];out.forEach(function(p){if(!seen[p.n]){seen[p.n]=1;uniq.push(p)}});
res.innerHTML=uniq.slice(0,12).map(function(p){return '<a href=\"/'+p.u+'#'+p.i+'\"><span>'+p.n+'<div class=\"meta\">'+p.c+' · '+p.b+'</div></span><span class=\"sp\">€'+p.p+'</span></a>'}).join('')||'<div class=\"search-hint\">No products found for \u201C'+sb.value+'\u201D</div>'}
sb.addEventListener('input',function(){if(idx){render()}else{fetch('/assets/search.json').then(function(r){return r.json()}).then(function(d){idx=d;render()})}})}
})();"""
with open(os.path.join(OUT,"assets","site.js"),"w",encoding="utf-8") as f:
    f.write(SITE_JS)
with open(os.path.join(OUT,"assets","search.json"),"w",encoding="utf-8") as f:
    json.dump(SEARCH_INDEX,f,ensure_ascii=False)
FAV = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64"><defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#12805C"/><stop offset="1" stop-color="#073F2C"/></linearGradient></defs><rect width="64" height="64" rx="15" fill="url(#g)"/><path d="M22 48V16h13a11 11 0 0 1 0 22h-9" stroke="#fff" stroke-width="7" stroke-linecap="round" stroke-linejoin="round" fill="none"/><path d="M33 44l6 6 11-12" stroke="#FFC65C" stroke-width="6" stroke-linecap="round" stroke-linejoin="round" fill="none"/></svg>'
with open(os.path.join(OUT,"favicon.svg"),"w",encoding="utf-8") as f:
    f.write(FAV)
try:
    from PIL import Image, ImageDraw, ImageFont
    for size,name in ((180,"apple-touch-icon.png"),(32,"favicon-32.png")):
        img=Image.new("RGBA",(size,size),(0,0,0,0)); d=ImageDraw.Draw(img)
        r=size*15//64
        d.rounded_rectangle([0,0,size-1,size-1],radius=r,fill=(11,80,57,255))
        w=max(2,size*7//64)
        def pt(x,y): return (x*size/64.0,y*size/64.0)
        d.line([pt(22,48),pt(22,16)],fill=(255,255,255,255),width=w)
        d.arc([pt(13,16)[0],pt(13,16)[1],pt(46,38)[0],pt(46,38)[1]],270,90,fill=(255,255,255,255),width=w)
        d.line([pt(22,16),pt(33,16)],fill=(255,255,255,255),width=w)
        d.line([pt(22,38),pt(30,38)],fill=(255,255,255,255),width=w)
        gw=max(2,size*6//64)
        d.line([pt(33,44),pt(39,50)],fill=(255,198,92,255),width=gw)
        d.line([pt(39,50),pt(50,38)],fill=(255,198,92,255),width=gw)
        img.save(os.path.join(OUT,name))
    # og:image padrao 1200x630 para compartilhamento social e preview de links
    def _fontpath(bold):
        cands = (["arialbd.ttf", "Arialbd.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", "DejaVuSans-Bold.ttf"]
                 if bold else
                 ["arial.ttf", "Arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "DejaVuSans.ttf"])
        for c in cands:
            try:
                ImageFont.truetype(c, 20); return c
            except Exception:
                continue
        return None
    og = Image.new("RGB", (1200, 630), (11, 80, 57))
    od = ImageDraw.Draw(og)
    od.rectangle([0, 0, 1200, 18], fill=(240, 164, 28))
    od.rectangle([0, 612, 1200, 630], fill=(240, 164, 28))
    _bp, _rp = _fontpath(True), _fontpath(False)
    _M = 90; _MAXW = 1200 - 2 * _M
    def _fit(text, path, maxsize):
        if not path:
            return ImageFont.load_default()
        s = maxsize
        while s > 12:
            f = ImageFont.truetype(path, s)
            if od.textlength(text, font=f) <= _MAXW:
                return f
            s -= 2
        return ImageFont.truetype(path, 12)
    if _bp and _rp:
        fb = _fit("PickIreland", _bp, 150)
        od.text((_M, 205), "Pick", font=fb, fill=(255, 255, 255))
        od.text((_M + od.textlength("Pick", font=fb), 205), "Ireland", font=fb, fill=(255, 198, 92))
        _tag = "Ireland's honest product comparison guides"
        _sub = "Real € prices  ·  running costs on Irish electricity  ·  honest picks"
        od.text((_M, 405), _tag, font=_fit(_tag, _rp, 50), fill=(233, 244, 238))
        od.text((_M, 475), _sub, font=_fit(_sub, _rp, 38), fill=(150, 200, 170))
    else:
        od.text((90, 290), "PickIreland", fill=(255, 255, 255))
    og.save(os.path.join(OUT, "assets", "og-default.png"))

    # OG image por categoria: antes as 65 paginas dividiam a mesma imagem generica,
    # entao qualquer compartilhamento (ou SERP com thumbnail) mostrava o mesmo card.
    if _bp and _rp:
        for _c in CATS:
            _im = Image.new("RGB", (1200, 630), (11, 80, 57))
            _d = ImageDraw.Draw(_im)
            _d.rectangle([0, 0, 1200, 18], fill=(240, 164, 28))
            _d.rectangle([0, 612, 1200, 630], fill=(240, 164, 28))
            _kicker = "PickIreland"
            _d.text((_M, 120), _kicker, font=ImageFont.truetype(_rp, 40), fill=(150, 200, 170))
            _headline = f"Best {_c['name']} in Ireland"
            _f = ImageFont.truetype(_bp, 96)
            while od.textlength(_headline, font=_f) > _MAXW and _f.size > 40:
                _f = ImageFont.truetype(_bp, _f.size - 4)
            _d.text((_M, 210), _headline, font=_f, fill=(255, 255, 255))
            _n_g = len(_c["pages"]); _n_p = sum(len(p["products"]) for p in _c["pages"])
            _sub2 = f"{_n_g} buying guides  ·  {_n_p} products compared  ·  {YEAR}"
            _d.text((_M, 360), _sub2, font=ImageFont.truetype(_rp, 40), fill=(255, 198, 92))
            _d.text((_M, 450), "Irish prices  ·  running costs on Irish electricity  ·  honest picks",
                    font=ImageFont.truetype(_rp, 34), fill=(210, 232, 220))
            _im.save(os.path.join(OUT, "assets", f"og-{_c['category']}.png"))
        print(f"png icons + og images ok ({len(CATS)} category + 1 default)")
    else:
        for _c in CATS:
            og.save(os.path.join(OUT, "assets", f"og-{_c['category']}.png"))
        print("png icons + og image ok (no font: category OGs fall back to default art)")
except Exception as e:
    print("PIL skip:",e)

# fim do build

