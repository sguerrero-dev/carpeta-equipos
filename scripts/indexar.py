"""Lee el contenido de archivos/ y guarda en indice.json las palabras de cada uno, para el buscador.

Formato: {ruta: {"h": huella, "p": [palabras nuevas de la página 1, de la página 2, ...]}}
Solo vuelve a leer los archivos nuevos o cambiados.
"""
import hashlib, html, json, os, re, subprocess, sys, tempfile, unicodedata, zipfile

SALIDA, VERSION, MAX_OCR = 'indice.json', '1', 40
IMAGENES = {'png', 'jpg', 'jpeg', 'webp'}


def correr(*c, t=600):
    return subprocess.run(c, capture_output=True, timeout=t).stdout


def ocr(img):
    return correr('tesseract', img, '-', '-l', 'spa+eng').decode('utf8', 'ignore')


def paginas_pdf(ruta):
    pags = correr('pdftotext', '-layout', ruta, '-').decode('utf8', 'ignore').split('\f')
    if len(pags) > 1:
        pags.pop()
    for n, t in enumerate(pags[:MAX_OCR]):
        if len(re.findall(r'\w', t)) < 25:  # página escaneada: se lee la imagen
            with tempfile.TemporaryDirectory() as d:
                correr('pdftoppm', '-r', '200', '-png', '-singlefile', '-f', str(n + 1), '-l', str(n + 1), ruta, d + '/p')
                if os.path.exists(d + '/p.png'):
                    pags[n] = t + ' ' + ocr(d + '/p.png')
    return pags


def texto_office(ruta):
    with zipfile.ZipFile(ruta) as z:
        partes = [n for n in z.namelist() if re.match(r'(word/document|xl/sharedStrings|xl/worksheets/sheet\d+|ppt/slides/slide\d+)\.xml$', n)]
        return [html.unescape(re.sub(r'<[^>]+>', ' ', re.sub(r'</w:r><w:r\b[^>]*>', '', z.read(n).decode('utf8', 'ignore')))) for n in partes]


def leer(ruta):
    ext = ruta.rsplit('.', 1)[-1].lower()
    if ext == 'pdf':
        return paginas_pdf(ruta)
    if ext in ('docx', 'xlsx', 'pptx'):
        return [' '.join(texto_office(ruta))]
    if ext in ('txt', 'csv', 'md'):
        return [open(ruta, encoding='utf8', errors='ignore').read()]
    if ext in IMAGENES:
        return [ocr(ruta)]
    return []


def palabras(t):
    t = unicodedata.normalize('NFKD', t).lower()
    t = re.sub(r'[\u0300-\u036f\u00ad]', '', t)
    t = re.sub(r'(\w)-\n\s*(\w)', r'\1\2', t)
    p = re.findall(r'[a-z0-9]+(?:[.,/-][a-z0-9]+)*', t)
    # "620 W" también se encuentra como "620w"
    p += [a + b for a, b in re.findall(r'(\d+(?:[.,]\d+)?)\s+(kwp|kwh|kw|wp|wh|w|kva|va|kv|v|ma|ah|a|mm2|mm|awg|hz|kg)\b', t)]
    return [w for w in p if 2 <= len(w) <= 40]


def main():
    try:
        viejo = json.load(open(SALIDA, encoding='utf8'))
    except (OSError, ValueError):
        viejo = {}
    nuevo = {}
    for raiz, _, fs in os.walk('archivos'):
        for f in fs:
            if f.startswith('.'):
                continue
            ruta = os.path.join(raiz, f)
            clave = unicodedata.normalize('NFC', ruta.replace(os.sep, '/'))
            h = hashlib.sha1(VERSION.encode() + open(ruta, 'rb').read()).hexdigest()[:12]
            if viejo.get(clave, {}).get('h') == h:
                nuevo[clave] = viejo[clave]
                continue
            try:
                pags = leer(ruta)
            except Exception as e:
                print('No se pudo leer', clave, type(e).__name__, file=sys.stderr)
                pags = []
            vistas, out = set(), []
            for t in pags:
                n = [w for w in dict.fromkeys(palabras(t)) if w not in vistas]
                vistas.update(n)
                out.append(' '.join(n))
            nuevo[clave] = {'h': h, 'p': out}
            print(clave, len(pags), 'páginas,', len(vistas), 'palabras')
    with open(SALIDA, 'w', encoding='utf8') as s:
        json.dump(dict(sorted(nuevo.items())), s, ensure_ascii=False, indent=0)


main()
