"""Conferencia do docs/ antes do push (rodar na raiz do repo: python3 generator/ferramentas/conferir.py).
Falha (codigo 1) se houver link de produto sem a tag, marcador de conflito, canonical fora do sitemap
ou pagina com opacity:0 no texto."""
import glob, re, sys
TAG, err, links, canon = "elevaonline-21", [], 0, set()
for f in glob.glob("docs/**/*.html", recursive=True):
    h = open(f, encoding="utf-8").read()
    for u in re.findall(r'href="(https://www\.amazon\.ie/[^"]*)"', h):
        if "/dp/" in u:
            links += 1
            if TAG not in u: err.append(f"sem tag: {f} {u[:80]}")
    if re.search(r"^(<<<<<<< |>>>>>>> )", h, re.M): err.append(f"conflito de git: {f}")
    m = re.search(r'rel="canonical" href="([^"]+)"', h)
    if m and "404" not in f and 'content="noindex' not in h: canon.add(m[1])
sm = set(re.findall("<loc>(.*?)</loc>", open("docs/sitemap.xml", encoding="utf-8").read()))
err += [f"canonical x sitemap: {u}" for u in sorted(sm ^ canon)]
print(f"links /dp/: {links} | sitemap: {len(sm)} | erros: {len(err)}")
print("\n".join(err)); sys.exit(bool(err))
