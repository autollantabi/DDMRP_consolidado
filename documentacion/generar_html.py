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
:root { --texto:#1b1f24; --suave:#5d6673; --borde:#e1e5ea; --acento:#2457c5; --fondo-cod:#f2f4f7; --cabecera:#eef2f8; }
* { box-sizing: border-box; }
body { font-family: "Segoe UI", Arial, sans-serif; color: var(--texto); line-height: 1.5; margin: 0; background: #f5f6f8; }
main { max-width: 1150px; margin: 0 auto; padding: 32px 40px; background: #fff; }
h1 { font-size: 26px; border-bottom: 3px solid var(--acento); padding-bottom: 8px; }
h2 { font-size: 20px; color: var(--acento); margin-top: 34px; border-bottom: 1px solid var(--borde); padding-bottom: 4px; }
h3 { font-size: 16px; }
p, li { font-size: 14px; }
code { background: var(--fondo-cod); padding: 1px 4px; border-radius: 3px; font-family: Consolas, monospace; font-size: 12.5px; }
pre { background: var(--fondo-cod); padding: 12px 14px; border-radius: 6px; overflow-x: auto; font-size: 12px; line-height: 1.35; }
pre code { background: none; padding: 0; }
table { border-collapse: collapse; width: 100%; margin: 10px 0 16px; font-size: 13px; }
th, td { border: 1px solid var(--borde); padding: 5px 8px; vertical-align: top; text-align: left; }
th { background: var(--cabecera); }
tr:nth-child(even) td { background: #fafbfc; }
blockquote { margin: 0 0 14px; padding: 8px 14px; border-left: 4px solid var(--acento); background: #f3f6fc; color: var(--suave); }
blockquote p { margin: 4px 0; }
hr { border: none; border-top: 1px solid var(--borde); margin: 24px 0; }
a { color: var(--acento); text-decoration: none; }
@media print { body { background: #fff; } main { padding: 0; max-width: none; } h2 { page-break-after: avoid; }
               table, pre { page-break-inside: avoid; } }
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


def main():
    md = MD.read_text(encoding="utf-8")
    titulo = re.search(r"^# (.*)$", md, re.M).group(1)
    pagina = (f'<!DOCTYPE html>\n<html lang="es">\n<head>\n<meta charset="UTF-8">\n'
              f'<meta name="viewport" content="width=device-width, initial-scale=1">\n'
              f"<title>{html.escape(titulo)}</title>\n<style>{ESTILO}</style>\n</head>\n<body>\n<main>\n"
              f"{convertir(md)}\n</main>\n</body>\n</html>\n")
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
