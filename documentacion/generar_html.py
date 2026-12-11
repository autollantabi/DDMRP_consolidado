"""Genera DOCUMENTACION_DDMRP.html (y el PDF, con Microsoft Edge) desde DOCUMENTACION_DDMRP.md.

    python documentacion\\generar_html.py

Solo usa Python (sin librerías extra). Entiende lo que usa el .md: títulos #, tablas |, listas - y 1.,
bloques ``` , citas >, líneas ---, **negrita**, `código` y [enlaces](#ancla).
"""
import html
import re
import subprocess
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
MD = CARPETA / "DOCUMENTACION_DDMRP.md"
HTML = CARPETA / "DOCUMENTACION_DDMRP.html"
PDF = CARPETA / "DOCUMENTACION_DDMRP.pdf"
EDGE = [Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe")]

ESTILO = """
:root {
  --fondo:#f3f5f9; --tarjeta:#ffffff; --texto:#1b1f24; --suave:#5d6673; --borde:#e3e7ee;
  --acento:#2457c5; --acento-suave:#e9effc; --oscuro:#14213d; --cod:#eef1f6;
  --datos:#6b4fbb; --datos-s:#f1edfb; --demanda:#1f7a5a; --demanda-s:#e6f4ee;
  --buffer:#b26a00; --buffer-s:#fdf2e1; --pedido:#b4232c; --pedido-s:#fcebec;
  --sombra: 0 1px 2px rgba(16,24,40,.05), 0 4px 14px rgba(16,24,40,.06);
}
* { box-sizing: border-box; }
html { scroll-behavior: smooth; scroll-padding-top: 18px; }
body { font-family: "Segoe UI", system-ui, Arial, sans-serif; color: var(--texto); line-height: 1.55;
       margin: 0; background: var(--fondo); -webkit-print-color-adjust: exact; print-color-adjust: exact; }

/* portada */
.portada { background: linear-gradient(135deg, var(--oscuro) 0%, #1f3b7a 55%, var(--acento) 100%); color: #fff;
           padding: 42px 24px 46px; }
.portada-in { max-width: 1240px; margin: 0 auto; }
.etiqueta { display: inline-block; font-size: 12px; letter-spacing: .12em; text-transform: uppercase;
            background: rgba(255,255,255,.14); padding: 4px 10px; border-radius: 999px; }
.portada h1 { font-size: 34px; line-height: 1.2; margin: 14px 0 12px; font-weight: 700; }
.portada .nota { max-width: 860px; color: rgba(255,255,255,.85); font-size: 14px; }
.portada .nota p { margin: 0; }
.portada code { background: rgba(255,255,255,.16); color: #fff; }
.portada strong { color: #fff; }
.chips { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 18px; }
.chips span { background: #fff; color: var(--oscuro); font-size: 12.5px; font-weight: 600; padding: 5px 12px;
              border-radius: 999px; }

/* índice lateral + contenido */
.contenedor { max-width: 1240px; margin: -22px auto 40px; padding: 0 24px; display: grid;
              grid-template-columns: 250px minmax(0, 1fr); gap: 24px; align-items: start; }
nav.lateral { position: sticky; top: 16px; background: var(--tarjeta); border-radius: 12px; box-shadow: var(--sombra);
              padding: 14px 10px; max-height: calc(100vh - 32px); overflow-y: auto; }
.lateral-tit { font-size: 11px; letter-spacing: .1em; text-transform: uppercase; color: var(--suave);
               padding: 0 10px 8px; font-weight: 700; }
nav.lateral a { display: flex; gap: 10px; align-items: center; padding: 6px 10px; border-radius: 8px;
                color: var(--texto); font-size: 13px; text-decoration: none; }
nav.lateral a span { flex: 0 0 22px; height: 22px; border-radius: 50%; background: var(--cod); color: var(--suave);
                     font-size: 11px; font-weight: 700; display: grid; place-items: center; }
nav.lateral a:hover { background: var(--fondo); }
nav.lateral a.activo { background: var(--acento-suave); color: var(--acento); font-weight: 600; }
nav.lateral a.activo span { background: var(--acento); color: #fff; }
main { min-width: 0; }
section.seccion { background: var(--tarjeta); border-radius: 12px; box-shadow: var(--sombra); padding: 22px 28px 14px;
                  margin-bottom: 20px; }
section.indice { display: none; }
h2 { font-size: 21px; margin: 0 0 14px; display: flex; align-items: center; gap: 12px; color: var(--oscuro); }
h2 .num { flex: 0 0 32px; height: 32px; border-radius: 9px; background: var(--acento); color: #fff; font-size: 15px;
          display: grid; place-items: center; }
h3 { font-size: 16px; }
p, li { font-size: 14px; }
li { margin: 3px 0; }
a { color: var(--acento); text-decoration: none; }
a:hover { text-decoration: underline; }
strong { color: var(--oscuro); }

/* código */
code { background: var(--cod); padding: 1px 5px; border-radius: 4px; font-family: Consolas, "Cascadia Mono", monospace;
       font-size: 12.5px; color: #243b6b; }
pre { background: #0f1b33; color: #dbe5ff; padding: 14px 16px; border-radius: 10px; overflow-x: auto; font-size: 12px;
      line-height: 1.45; }
pre code { background: none; padding: 0; color: inherit; }

/* tablas */
table { border-collapse: separate; border-spacing: 0; width: 100%; margin: 8px 0 18px; font-size: 13px;
        border: 1px solid var(--borde); border-radius: 10px; overflow: hidden; }
th, td { padding: 7px 10px; vertical-align: top; text-align: left; border-bottom: 1px solid var(--borde); }
th { background: var(--oscuro); color: #fff; font-weight: 600; font-size: 12.5px; }
tr:last-child td { border-bottom: none; }
tbody tr:nth-child(even) td { background: #f8fafc; }
tbody tr:hover td { background: var(--acento-suave); }
td:first-child { font-weight: 600; color: var(--oscuro); }

/* citas */
blockquote { margin: 0 0 14px; padding: 10px 16px; border-left: 4px solid var(--acento); background: var(--acento-suave);
             border-radius: 0 8px 8px 0; color: var(--suave); }
blockquote p { margin: 4px 0; }

/* pasos de las fórmulas */
.leyenda { display: flex; flex-wrap: wrap; gap: 14px; margin: 0 0 16px; font-size: 12.5px; color: var(--suave); }
.leyenda i { display: inline-block; width: 12px; height: 12px; border-radius: 3px; margin-right: 6px; vertical-align: -1px; }
.paso { display: flex; align-items: center; flex-wrap: wrap; gap: 10px; margin: 22px 0 8px; padding: 9px 14px;
        border-radius: 10px; border-left: 5px solid; }
.paso-num { flex: 0 0 28px; height: 28px; border-radius: 50%; color: #fff; font-weight: 700; font-size: 13px;
            display: grid; place-items: center; }
.paso-tit { font-weight: 700; font-size: 15px; }
.paso-nota { font-size: 12.5px; color: var(--suave); flex-basis: 100%; padding-left: 38px; }
.etapa-datos   { --c: var(--datos);   --s: var(--datos-s); }
.etapa-demanda { --c: var(--demanda); --s: var(--demanda-s); }
.etapa-buffer  { --c: var(--buffer);  --s: var(--buffer-s); }
.etapa-pedido  { --c: var(--pedido);  --s: var(--pedido-s); }
.paso { background: var(--s); border-color: var(--c); }
.paso .paso-num, .leyenda i { background: var(--c); }
.leyenda .etapa-datos i { background: var(--datos); } .leyenda .etapa-demanda i { background: var(--demanda); }
.leyenda .etapa-buffer i { background: var(--buffer); } .leyenda .etapa-pedido i { background: var(--pedido); }
.paso .paso-tit { color: var(--c); }

/* volver arriba */
.arriba { position: fixed; right: 22px; bottom: 22px; width: 42px; height: 42px; border-radius: 50%; background: var(--acento);
          color: #fff; display: grid; place-items: center; font-size: 20px; box-shadow: var(--sombra); opacity: 0;
          pointer-events: none; transition: opacity .2s; text-decoration: none !important; }
.arriba.visible { opacity: 1; pointer-events: auto; }

@media (max-width: 900px) {
  .contenedor { grid-template-columns: 1fr; }
  nav.lateral { display: none; }
  section.indice { display: block; }
}
@media print {
  @page { margin: 14mm 12mm; }
  body { background: #fff; }
  .portada { padding: 22px 20px; border-radius: 10px; }
  .contenedor { display: block; margin: 14px 0 0; padding: 0; max-width: none; }
  nav.lateral, .arriba { display: none; }
  section.indice { display: block; }
  section.seccion { box-shadow: none; border: 1px solid var(--borde); padding: 16px 18px 8px; break-inside: auto; }
  h2, .paso { break-after: avoid; }
  table, pre, .paso { break-inside: avoid; }
  tbody tr:hover td { background: inherit; }
}
"""


def ancla(texto):
    """Igual que GitHub: minúsculas, sin signos, espacios -> guiones."""
    t = re.sub(r"[^\w\- ]", "", texto.lower().strip())
    return t.replace(" ", "-")


def en_linea(texto):
    codigos = []                                   # el `código` se aparta para que no le afecten ** ni *

    def apartar(m):
        codigos.append(f"<code>{html.escape(m.group(1))}</code>")
        return f"\x00{len(codigos) - 1}\x00"
    p = re.sub(r"`([^`]+)`", apartar, texto)
    p = html.escape(p, quote=False).replace("\\|", "|")
    p = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", p)
    p = re.sub(r"(?<![\w*])\*([^*\s][^*]*?)\*(?![\w*])", r"<em>\1</em>", p)
    p = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r'<a href="\2">\1</a>', p)
    return re.sub(r"\x00(\d+)\x00", lambda m: codigos[int(m.group(1))], p)


def celdas(linea):
    linea = linea.strip().strip("|")
    return [c.strip() for c in re.split(r"(?<!\\)\|", linea)]


def convertir(md):
    lineas = md.splitlines()
    out, i = [], 0
    while i < len(lineas):
        l = lineas[i]
        if l.startswith("```"):
            bloque = []
            i += 1
            while i < len(lineas) and not lineas[i].startswith("```"):
                bloque.append(lineas[i])
                i += 1
            out.append("<pre><code>" + html.escape("\n".join(bloque)) + "</code></pre>")
            i += 1
            continue
        m = re.match(r"^(#{1,4}) (.*)$", l)
        if m:
            n, texto = len(m.group(1)), m.group(2)
            out.append(f'<h{n} id="{ancla(texto)}">{en_linea(texto)}</h{n}>')
            i += 1
            continue
        if l.strip() == "---":
            out.append("<hr>")
            i += 1
            continue
        if l.startswith("|"):
            filas = []
            while i < len(lineas) and lineas[i].startswith("|"):
                filas.append(lineas[i])
                i += 1
            enc = celdas(filas[0])
            cuerpo = [celdas(f) for f in filas[2:]]
            t = ["<table><thead><tr>" + "".join(f"<th>{en_linea(c)}</th>" for c in enc) + "</tr></thead><tbody>"]
            for f in cuerpo:
                t.append("<tr>" + "".join(f"<td>{en_linea(c)}</td>" for c in f) + "</tr>")
            out.append("".join(t) + "</tbody></table>")
            continue
        if l.startswith(">"):
            citas = []
            while i < len(lineas) and lineas[i].startswith(">"):
                citas.append(lineas[i].lstrip(">").strip())
                i += 1
            out.append("<blockquote><p>" + "<br>".join(en_linea(c) for c in citas) + "</p></blockquote>")
            continue
        m = re.match(r"^(\s*)(- |\d+\. )(.*)$", l)
        if m:
            ordenada = m.group(2)[0].isdigit()
            items, sub = [], []
            while i < len(lineas):
                m = re.match(r"^(\s*)(- |\d+\. )(.*)$", lineas[i])
                if m and not m.group(1):
                    items.append([m.group(3), []])
                elif m and items:
                    items[-1][1].append(m.group(3))
                elif lineas[i].startswith("  ") and items and lineas[i].strip():
                    if items[-1][1]:
                        items[-1][1][-1] += " " + lineas[i].strip()
                    else:
                        items[-1][0] += " " + lineas[i].strip()
                else:
                    break
                i += 1
            etiqueta = "ol" if ordenada else "ul"
            t = [f"<{etiqueta}>"]
            for texto, hijos in items:
                t.append("<li>" + en_linea(texto))
                if hijos:
                    t.append("<ul>" + "".join(f"<li>{en_linea(h)}</li>" for h in hijos) + "</ul>")
                t.append("</li>")
            out.append("".join(t) + f"</{etiqueta}>")
            continue
        if not l.strip():
            i += 1
            continue
        parrafo = []
        while i < len(lineas) and lineas[i].strip() and not re.match(r"^(#|\||>|```|---|\s*- |\d+\. )", lineas[i]):
            parrafo.append(lineas[i].strip())
            i += 1
        out.append("<p>" + en_linea(" ".join(parrafo)) + "</p>")
    return "\n".join(out)


ETAPAS = [  # (pasos, clase, nombre) -> color de cada paso de las fórmulas
    (range(1, 4), "datos", "Datos y homologación"),
    (range(4, 7), "demanda", "Stock, demanda y ADU"),
    (range(7, 10), "buffer", "Meses de stock y buffer"),
    (range(10, 14), "pedido", "Pedidos"),
]

SCRIPT = """
const enlaces = [...document.querySelectorAll('nav.lateral a')];
const obs = new IntersectionObserver(es => es.forEach(e => {
  if (e.isIntersecting) enlaces.forEach(a => a.classList.toggle('activo', a.hash === '#' + e.target.id));
}), {rootMargin: '-10% 0px -80% 0px'});
document.querySelectorAll('section.seccion').forEach(s => obs.observe(s));
const arriba = document.querySelector('.arriba');
addEventListener('scroll', () => arriba.classList.toggle('visible', scrollY > 600));
"""


def etapa(n):
    return next(((c, nombre) for rango, c, nombre in ETAPAS if n in rango), ("datos", ""))


def armar_pagina(md):
    """Página completa: portada, índice lateral, secciones en tarjetas y pasos con color por etapa."""
    cuerpo = convertir(md).replace("<hr>", "")
    h1 = re.search(r"<h1[^>]*>(.*?)</h1>", cuerpo).group(1)
    cita = re.search(r"<blockquote>(.*?)</blockquote>", cuerpo, re.S)
    cuerpo = cuerpo[cita.end():] if cita else cuerpo[cuerpo.index("</h1>") + 5:]
    fecha = re.search(r"<strong>(\d{2}/\d{2}/\d{4})</strong>", cita.group(1)) if cita else None
    n_pasos = len(re.findall(r"<p><strong>PASO \d+", cuerpo))

    # pasos de las fórmulas: banda de color con el número
    def paso(m):
        n, titulo, nota = int(m.group(1)), m.group(2), m.group(3).strip()
        clase, _ = etapa(n)
        nota = f'<span class="paso-nota">{nota}</span>' if nota else ""
        return (f'<div class="paso etapa-{clase}"><span class="paso-num">{n}</span>'
                f'<span class="paso-tit">{titulo}</span>{nota}</div>')
    cuerpo = re.sub(r"<p><strong>PASO (\d+) · (.*?)</strong>(.*?)</p>", paso, cuerpo)

    # secciones (cada h2) en tarjetas, con su número en un círculo
    secciones, nav = [], []
    for parte in re.split(r"(?=<h2 )", cuerpo):
        m = re.match(r'<h2 id="([^"]+)">(.*?)</h2>', parte)
        if not m:
            continue
        ident, texto = m.groups()
        num = re.match(r"(\d+)\. (.*)", texto)
        if num:
            titulo = f'<span class="num">{num.group(1)}</span>{num.group(2)}'
            nav.append(f'<a href="#{ident}"><span>{num.group(1)}</span>{num.group(2)}</a>')
        else:
            titulo = texto
        parte = parte[m.end():]
        if "paso etapa-" in parte:                         # leyenda de colores de las etapas
            parte = '<div class="leyenda">' + "".join(
                f'<span class="etapa-{c}"><i></i>Pasos {r.start}–{r.stop - 1} · {n}</span>' for r, c, n in ETAPAS
            ) + "</div>" + parte
        clase = "seccion indice" if ident == "índice" else "seccion"
        secciones.append(f'<section class="{clase}" id="{ident}"><h2>{titulo}</h2>{parte}</section>')

    chips = [f"Actualizada al {fecha.group(1)}" if fecha else "", f"{n_pasos} pasos de fórmulas" if n_pasos else "",
             f"{len(nav)} secciones"]
    portada = (f'<header class="portada"><div class="portada-in"><div class="etiqueta">Grupo Vii · Autollanta</div>'
               f"<h1>{h1}</h1>" + (f'<div class="nota">{cita.group(1)}</div>' if cita else "")
               + '<div class="chips">' + "".join(f"<span>{c}</span>" for c in chips if c) + "</div></div></header>")
    lateral = ('<nav class="lateral"><div class="lateral-tit">Contenido</div>' + "".join(nav) + "</nav>")
    return (f'<!DOCTYPE html>\n<html lang="es">\n<head>\n<meta charset="UTF-8">\n'
            f'<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            f"<title>{html.escape(re.sub('<[^>]+>', '', h1))}</title>\n<style>{ESTILO}</style>\n</head>\n<body>\n"
            f'{portada}\n<div class="contenedor">{lateral}\n<main>\n' + "\n".join(secciones)
            + f'\n</main></div>\n<a class="arriba" href="#" title="Volver arriba">↑</a>\n<script>{SCRIPT}</script>\n'
            f"</body>\n</html>\n")


def main():
    pagina = armar_pagina(MD.read_text(encoding="utf-8"))
    HTML.write_text(pagina, encoding="utf-8")
    print("HTML:", HTML)
    edge = next((e for e in EDGE if e.exists()), None)
    if edge:
        subprocess.run([str(edge), "--headless", "--disable-gpu", "--no-pdf-header-footer",
                        f"--print-to-pdf={PDF}", HTML.as_uri()], check=True, timeout=120)
        print("PDF: ", PDF)
    else:
        print("No se encontró Microsoft Edge: el PDF no se generó")


if __name__ == "__main__":
    main()
