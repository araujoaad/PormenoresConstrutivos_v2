"""Gera pormenores construtivos (DXF, escala 1:10) a partir de um Excel .xls.

Uso no computador:  python gerador.py projecto.xls [saida.dxf]
A página index.html usa este mesmo ficheiro.

Unidades do desenho: 1 unidade = 1 cm no papel = 10 cm reais (escala 1:10).
"""
import os
import re
import sys

import ezdxf
import xlrd
from ezdxf.enums import TextEntityAlignment as Al

U = 10.0                      # unidades de desenho por metro
W, H = 11.0336, 12.348        # quadro de cada pormenor
COLUNAS = 4
MIN_ESP = 0.027               # espessura mínima desenhada (chapas)
R = 0.165                     # raio das bolas de numeração
HT, HL = 0.233, 0.181         # altura do texto: título, legenda
CAMADA = {"layer": "Térmica"}

# ------------------------------------------------------------------ Excel


def _num(v):
    if isinstance(v, float):
        return v
    try:
        return float(str(v).replace(",", "."))
    except ValueError:
        return None


def ler_excel(caminho=None, conteudo=None):
    livro = xlrd.open_workbook(caminho, file_contents=conteudo)
    folhas = sorted(livro.sheets(), key=lambda s: s.name != "Projecto")
    for s in folhas:
        elems = _ler_folha(s)
        if elems:
            return elems
    raise ValueError("Não encontrei nenhum elemento: procuro linhas com 'U=' na coluna D.")


def _ler_folha(s):
    def cel(r, c):
        return s.cell_value(r, c) if r < s.nrows and c < s.ncols else ""

    elems, r = [], 0
    while r < s.nrows:
        if str(cel(r, 3)).strip() != "U=":
            r += 1
            continue
        e = {"codigo": str(cel(r, 0)).strip(), "titulo": str(cel(r, 1)).strip(),
             "u": _num(cel(r, 4)), "desc": "", "extra": str(cel(r, 9)), "camadas": [],
             "avisos": []}
        r += 2                                   # salta a linha dos cabeçalhos
        e["desc"] = str(cel(r - 1, 7)).strip()
        while r < s.nrows and (str(cel(r, 1)).strip() or str(cel(r, 0)).strip()):
            if str(cel(r, 3)).strip() == "U=":
                break
            mat = str(cel(r, 1)).strip()
            if mat and not mat.lower().startswith("resistência térmica superficial"):
                e["camadas"].append((mat, _num(cel(r, 2))))
            r += 1
        elems.append(e)
    return elems


# ------------------------------------------------------------------ materiais


def material(nome):
    n = nome.lower()

    def tem(*p):
        return any(x in n for x in p)

    if "laje" in n and tem("aligeirad", "vigota", "bloco"):
        return "laje"
    if tem("caixa de ar", "caixa-de-ar", "espaço de ar"):
        return "ar"
    if tem("betão leve", "betão de inertes de eps", "betão de inertes leves", "leca", "argila expandida"):
        return "betaoleve"
    if "betão" in n and "betonilha" not in n:
        return "betao"
    if tem("tijolo", "bloco térmico", "bloco cerâmico", "bloco de"):
        return "tijolo_t" if tem("térmico", "termico") else "tijolo"
    if tem("brita", "enrocamento", "godo", "pedra", "granito", "xisto"):
        return "brita"
    if tem("gesso cartonado"):
        return "gesso"
    if tem("estuque", "gesso"):
        return "estuque"
    if tem("argamassa não tradicional"):
        return "argext"
    if tem("argamassa", "reboco", "betonilha"):
        return "argamassa"
    if tem("poliestireno", "xps", "eps", "lã ", "poliuretano", "cortiça", "isolamento", "pir", "pur "):
        return "isol"
    if tem("madeira", "aglomerado", "osb", "parquet", "contraplacado", "mdf", "cerâmico", "ladrilho", "mosaico"):
        return "madeira"
    if re.search(r"\b(aço|alumínio|zinco|chapa|metal|ferro|cobre)\b", n):
        return "aco"
    return None


def cm(t):
    return f"{t * 100:.1f}".rstrip("0").rstrip(".").replace(".", ",") + "cm"


def legenda(nome, t):
    """Descrição adaptada, no estilo do desenho de exemplo."""
    tipo = material(nome)
    base = re.sub(r"\(\s*ρ\s*=\s*([^)]*)\)", r"\1", nome).replace("ρ=", "")
    base = re.sub(r"\s+MV\s.*$", "", base).replace("Blocos Blocos", "Blocos")
    base = re.sub(r"\s+", " ", base).replace("Cerâmicos Blocos", "Cerâmicos").strip()
    esp = f" ({cm(t)})" if t else ""
    dim = re.search(r"\d+\s*[xX]\s*\d+\s*[xX]\s*\d+", nome)
    n = nome.lower()
    if tipo == "isol":
        for chave, txt in (("xps", "XPS"), ("eps", "EPS"), ("lã de rocha", "lã de rocha"),
                           ("lã de vidro", "lã de vidro"), ("poliuretano", "PUR"),
                           ("cortiça", "em cortiça")):
            if chave in n:
                return f"Isolamento térmico {txt} em placas{esp}"
    if tipo in ("tijolo", "tijolo_t") and "tijolo" in n:
        q = ' "Térmico"' if tipo == "tijolo_t" else " furado"
        d = " " + dim.group(0) if dim else esp
        return f"Pano de alvenaria em tijolo cerâmico{q}{d}"
    if tipo == "ar":
        return f"Caixa de ar não ventilada{esp}" if "não vent" in n else f"Caixa de ar{esp}"
    if tipo == "betao" and "armado" in n:
        return f"Betão armado de inertes correntes c/{cm(t)}" if t else base
    return base + esp


def tipo_elemento(e):
    cod = e["codigo"].lower()
    txt = f"{e['titulo']} {e['extra']} {e['desc'][:60]}".lower()
    if cod.startswith("ee") or "envidra" in txt or e["titulo"].lower().startswith("env"):
        return "env"
    if "estore" in f"{e['titulo']} {e['extra']}".lower() or "ptce" in cod:
        return "estore"
    if "ponte térmica" in txt or "ptp" in cod or "pilar" in txt:
        return "ponte"
    if "porta" in txt or cod.startswith(("pt-", "prt")):
        return "porta"
    if "cobertura" in txt or cod.startswith("cob"):
        return "cobertura"
    if "pavimento" in txt or cod.startswith("pav"):
        return "pavimento"
    return "parede"


# ------------------------------------------------------------------ desenho


class Desenho:
    def __init__(self, biblioteca):
        self.lib = ezdxf.readfile(biblioteca)
        self.doc = ezdxf.new("R2007")
        self.doc.header["$INSUNITS"] = 5
        self.doc.header["$MEASUREMENT"] = 1
        self.doc.layers.add("Térmica", color=7)
        self.doc.styles.add("ROMANS", font="romans.shx", dxfattribs={"width": 1.2})
        nomes = self.lib.blocks.get("TPL_TRAMAS").block.dxf.description.split(",")
        self.tramas = dict(zip(nomes, self.lib.blocks.get("TPL_TRAMAS")))

    # primitivas
    def linha(self, a, b):
        self.blk.add_line(a, b, dxfattribs=CAMADA)

    def poligono(self, pts):
        for i, p in enumerate(pts):
            self.linha(p, pts[(i + 1) % len(pts)])

    def texto(self, s, p, h=HL, al=Al.LEFT):
        t = self.blk.add_text(s, height=h, dxfattribs={"style": "ROMANS", **CAMADA})
        t.set_placement(p, align=al)

    def bola(self, s, x, y):
        self.blk.add_circle((x, y), R, dxfattribs=CAMADA)
        self.texto(str(s), (x, y), HL, Al.MIDDLE_CENTER)

    def trama(self, chave, pts, rodar=0):
        if chave is None or chave == "ar":
            return
        h = self.tramas[chave].copy()
        h.paths.clear()
        h.seeds = []
        h.paths.add_polyline_path(pts, is_closed=True, flags=1)
        if rodar:
            h.set_pattern_angle(h.dxf.pattern_angle + rodar)
        self.blk.add_entity(h)

    def copiar(self, nome, dx=0.0, dy=0.0):
        for ent in self.lib.blocks.get(nome):
            n = ent.copy()
            n.translate(dx, dy, 0)
            self.blk.add_entity(n)

    def chave(self, e, mat, horizontal=False):
        k = material(mat)
        if k == "estuque" and horizontal:
            return "madeira"                        # no exemplo: riscos verticais
        if k is None:
            e["avisos"].append(f"material sem trama definida, usei a do estuque: {mat}")
            k = "estuque"
        if k == "isol" and horizontal:
            k = "isol_h"
        return k

    # tipos de pormenor
    def parede(self, e):
        cam = list(reversed(e["camadas"]))          # exterior à esquerda
        larg = [max((t or 0) * U, MIN_ESP) for _, t in cam]
        x = x0 = (W - sum(larg)) / 2
        y0, y1 = 4.49, 9.431
        cx = []
        for (mat, t), w in zip(cam, larg):
            k = self.chave(e, mat)
            if k == "laje":
                k = "betao"
            pts = [(x, y0), (x + w, y0), (x + w, y1), (x, y1)]
            self.poligono(pts)
            self.trama(k, pts, rodar=90 if k == "madeira" else 0)
            cx.append(x + w / 2)
            x += w
        for y in (y0, y1):
            self.linha((x0 - 0.18, y), (x + 0.18, y))
        for i, px in enumerate(_afastar(cx), 1):
            self.bola(i, px, 4.0)
        return [(i, legenda(m, t)) for i, (m, t) in enumerate(cam, 1)]

    def ponte(self, e):
        cam = list(reversed(e["camadas"]))          # exterior à esquerda
        ic = next((i for i, (m, _) in enumerate(cam) if material(m) == "betao"), None)
        if ic is None:
            return self.parede(e)
        enu = "enu" in e["codigo"].lower()
        larg = [max((t or 0) * U, MIN_ESP) for _, t in cam]
        nucleo = larg[ic]
        degrau = min(0.7 if enu else 0.5, nucleo * 0.3)
        xl = (W - sum(larg)) / 2 + sum(larg[:ic])
        xr = xl + nucleo
        y0, ym, y1 = 4.49, 6.961, 9.431
        cx = [0.0] * len(cam)
        # núcleo de betão e alvenaria por baixo
        betao = [(xl, ym), (xr, ym), (xr, y1), (xl, y1)]
        self.poligono(betao)
        self.trama("betao", betao)
        a, b = (xl + degrau, xr) if enu else (xl, xr - degrau)
        tij = [(a, y0), (b, y0), (b, ym), (a, ym)]
        self.poligono(tij)
        self.trama("tijolo_t", tij)
        cx[ic] = (xl + xr) / 2
        minx, maxx = xl, xr
        for lado, idx in ((-1, range(ic - 1, -1, -1)), (1, range(ic + 1, len(cam)))):
            ac = 0.0
            for i in idx:
                t = larg[i]
                k = self.chave(e, cam[i][0])
                xc, xt = (xl, a) if lado < 0 else (xr, b)
                em_l = (lado < 0) if enu else (lado > 0)     # contorna o pilar/viga
                if em_l:
                    pts = [(xc + lado * ac, y1), (xc + lado * (ac + t), y1),
                           (xc + lado * (ac + t), ym - ac - t), (xt + lado * (ac + t), ym - ac - t),
                           (xt + lado * (ac + t), y0), (xt + lado * ac, y0),
                           (xt + lado * ac, ym - ac), (xc + lado * ac, ym - ac)]
                else:
                    pts = [(xc + lado * ac, y0), (xc + lado * (ac + t), y0),
                           (xc + lado * (ac + t), y1), (xc + lado * ac, y1)]
                self.poligono(pts)
                self.trama(k, pts)
                cx[i] = xc + lado * (ac + t / 2)
                ac += t
                minx, maxx = min(minx, xc + lado * ac), max(maxx, xc + lado * ac)
        for y in (y0, y1):
            self.linha((minx - 0.18, y), (maxx + 0.18, y))
        for i, px in enumerate(_afastar(cx), 1):
            self.bola(i, px, 9.7)
        return [(i, legenda(m, t)) for i, (m, t) in enumerate(cam, 1)]

    def horizontal(self, e, tipo):
        cam = e["camadas"]                          # 1.ª linha do Excel em cima
        laje = any(material(m) == "laje" for m, _ in cam)
        larg = 9.658 if laje else (7.9 if tipo == "porta" else 8.69)
        x0 = (W - larg) / 2 + 0.3
        x0 = min(x0, W - larg - 0.15)
        x1 = x0 + larg
        alt = [2.8 if material(m) == "laje" else max((t or 0) * U, MIN_ESP) for m, t in cam]
        total = sum(alt)
        topo = min(max(6.8 + total / 2, 7.3), 9.6)
        y = topo
        cy = []
        for (mat, t), h in zip(cam, alt):
            k = self.chave(e, mat, horizontal=True)
            pts = [(x0, y - h), (x1, y - h), (x1, y), (x0, y)]
            if k == "laje":
                self.copiar("TPL_LAJE", x0, y - h)  # laje copiada tal como está
            else:
                self.poligono(pts)
                self.trama(k, pts)
            cy.append(y - h / 2)
            y -= h
        for x in (x0, x1):
            self.linha((x, topo + 0.25), (x, y - 0.25))
        # bolas à esquerda, em duas colunas quando as camadas são finas
        ultimo = {}
        col_x = [x0 - 0.27, x0 - 0.63]
        for i, py in enumerate(cy, 1):
            for c in (0, 1):
                if ultimo.get(c, 1e9) - py >= 2 * R:
                    break
            else:
                c = 0 if ultimo[0] >= ultimo[1] else 1
                py = ultimo[c] - 2 * R
            ultimo[c] = py
            self.bola(i, col_x[c], py)
        if y < 3.6:
            e["avisos"].append("elemento muito espesso: confirme que não se sobrepõe à legenda")
        return [(i, legenda(m, t)) for i, (m, t) in enumerate(cam, 1)]

    def estore(self, e):
        self.copiar("TPL_ESTORE")
        acab = caixa = isol = None
        for m, t in e["camadas"]:
            k = material(m)
            if k in ("gesso", "estuque", "argamassa", "argext") and acab is None:
                acab = legenda(m, t)
            elif "caixa" in m.lower() or ("eps" in m.lower() and caixa is None):
                ref = re.sub(r"\s*\([^)]*\)", "", m.split(" - ")[-1]).strip()
                caixa = f"Caixa de estore em {ref}" + (f" ({cm(t)})" if t else "")
            elif k == "isol":
                isol = legenda(m, t)
        leg = [("A", "Caixilharia em alumínio anodizado acetinado de cor e série a definir com corte térmico"),
               ("B", "Protecção exterior em estore metálico termolacado")]
        leg += [(i, s) for i, s in ((1, acab), (2, caixa), (3, isol)) if s]
        e["avisos"].append("caixa de estore: desenho fixo copiado do exemplo (espessuras não variam)")
        return leg

    def envidracado(self, e):
        self.copiar("TPL_ENV")
        d = e["desc"]
        mats = " ".join(m for m, _ in e["camadas"])

        def achar(padrao, txt=d):
            r = re.search(padrao, txt, re.I)
            return r.group(1).strip() if r else None

        vd = re.search(r"(\d+)\+(\d+)\+(\d+)", mats)
        g = list(vd.groups()) if vd else ["6", "16", "6"]
        for i, p in enumerate((r"vidro exterior de (\d+)\s*mm", r"c[âa]mara de (\d+)\s*mm",
                               r"vidro interior de (\d+)\s*mm")):
            g[i] = achar(p) or g[i]
        caix = achar(r"caixilharia ser[áa] em ([^,.;]+)") or "alumínio"
        leg = [(1, f"Vidro exterior de {g[0]} mm"), (2, f"Caixa de ar de {g[1]} mm"),
               (3, f"Vidro interior de {g[2]} mm"),
               (4, f"Caixilharia em {caix} e série a definir"),
               (5, "Vedantes e juntas aconselhadas pela série a aplicar")]
        umax = achar(r"U m[áa]ximo de (\d+[,.]?\d*)")
        if not umax and e["u"]:
            umax = f"{e['u']:.2f}".replace(".", ",")
        fs = achar(r"factor solar m[áa]ximo (?:de )?(\d+[,.]?\d*)")
        prot = achar(r"protec[çc][ãa]o solar constitu[íi]da por (.+?)(?: sem | de cor |,|\.|;)")
        e["notas"] = [s for s in (
            umax and f"COEF. TRANSM. TÉRMICO MÁXIMO: U={umax}",
            fs and f"FACTOR SOLAR MÁXIMO: g={fs}",
            prot and f"PROTECÇÃO SOLAR: {prot.upper()}") if s]
        e["avisos"].append("envidraçado: desenho fixo copiado do exemplo; confirme a legenda")
        return leg

    def elemento(self, e, nome):
        self.blk = self.doc.blocks.new(nome)
        e["tipo"] = tipo = tipo_elemento(e)
        self.blk.add_lwpolyline([(0, 0), (W, 0), (W, H), (0, H)], close=True, dxfattribs=CAMADA)
        y = 11.55
        if tipo_elemento(e) == "estore":
            y = 11.95
        for s in [e["codigo"]] + _partir(e["titulo"].upper(), 48):
            self.texto(s, (W / 2, y), HT, Al.MIDDLE_CENTER)
            y -= 0.42
        if tipo == "env":
            leg = self.envidracado(e)
        elif tipo == "estore":
            leg = self.estore(e)
        elif not e["camadas"]:
            e["avisos"].append("sem camadas no Excel")
            leg = []
        elif tipo == "parede":
            leg = self.parede(e)
        elif tipo == "ponte":
            leg = self.ponte(e)
        else:
            leg = self.horizontal(e, tipo)
        notas = e.get("notas", [])
        linhas = [(n, _partir(s, 68)) for n, s in leg]
        total = sum(0.42 + 0.3 * (len(p) - 1) for _, p in linhas)
        espaco = 3.05 - (0.34 * len(notas) + 0.1 if notas else 0)
        f = min(1.0, espaco / total) if total else 1.0
        y = 3.12
        if tipo == "estore":                       # as bolas do corte descem até y=3
            y, f = 2.65, min(1.0, 2.55 / total)
        for n, partes in linhas:
            self.bola(n, 0.73, y)
            for j, s in enumerate(partes):
                self.texto(s, (1.09, y - 0.09 - 0.3 * f * j))
            y -= (0.42 + 0.3 * (len(partes) - 1)) * f
        for j, s in enumerate(reversed(notas)):
            self.texto(s, (0.28, 0.17 + 0.36 * j), 0.2)


def _afastar(xs, passo=2 * R):
    """Desloca as bolas que se sobrepõem, mantendo a ordem."""
    out = []
    for x in xs:
        out.append(x if not out else max(x, out[-1] + passo))
    if out:
        desvio = (sum(out) - sum(xs)) / len(out)
        out = [x - desvio for x in out]
    return out


def _partir(s, n):
    linhas, atual = [], ""
    for p in s.split():
        if atual and len(atual) + 1 + len(p) > n:
            linhas.append(atual)
            atual = p
        else:
            atual = f"{atual} {p}".strip()
    return linhas + [atual] if atual else linhas


def gerar(elementos, biblioteca, saida):
    d = Desenho(biblioteca)
    msp = d.doc.modelspace()
    usados = set()
    for i, e in enumerate(elementos):
        base = re.sub(r'[<>/\\":;?*|=,`]', "-", e["codigo"]) or f"ELEMENTO-{i + 1}"
        nome, k = base, 2
        while nome.lower() in usados:
            nome, k = f"{base}_{k}", k + 1
        usados.add(nome.lower())
        d.elemento(e, nome)
        msp.add_blockref(nome, ((i % COLUNAS) * W, -(i // COLUNAS + 1) * H), dxfattribs=CAMADA)
    linhas = (len(elementos) + COLUNAS - 1) // COLUNAS
    cols = min(len(elementos), COLUNAS)
    d.doc.set_modelspace_vport(height=linhas * H * 1.05, center=(cols * W / 2, -linhas * H / 2))
    d.doc.saveas(saida)
    return elementos


def biblioteca_local():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "biblioteca.dxf")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("Uso: python gerador.py projecto.xls [saida.dxf]")
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(sys.argv[1])[0] + "_pormenores.dxf"
    for el in gerar(ler_excel(sys.argv[1]), biblioteca_local(), out):
        print(f"{el['codigo']:12} {el['tipo']}")
        for a in el["avisos"]:
            print("    aviso:", a)
    print("Criado:", out)
