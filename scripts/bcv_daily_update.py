#!/usr/bin/env python3
"""Actualizacion diaria del modelo BCV USD/VES (index.html).

Lo ejecuta el workflow .github/workflows/bcv-daily-update.yml (lunes a viernes).
Replica la tarea diaria que antes hacia Claude desde el computador de Natalino:

 1. Lee index.html y verifica que no este truncado.
 2. Lee la tasa USD y la Fecha Valor de https://www.bcv.org.ve/ (TLS verificado:
    CAs del sistema + intermedio Sectigo OV R36 de certs/, que el BCV no envia).
 3. Si la Fecha Valor ya esta cargada, termina sin cambios. Si faltan sesiones entre
    la ultima fecha y la nueva, las completa con los XLS oficiales del BCV
    (2_1_2{a-d}{aa}_smc.xls, una hoja por sesion, USD / Bs. Venta ASK).
 4. Actualiza arrays, tarjetas y etiquetas del HTML.
 5. Calcula el pronostico ejecutando el propio JS de la pagina en Node
    (scripts/js_forecast.js): el JS manda. Ademas lo recalcula en Python con la
    formula documentada y avisa si difieren.
 6. Agrega la entrada a FORECAST_LOG y sube NOTICIAS.techo_max (trinquete).
 7. Verifica el HTML (</html>, </script>, node --check y ejecucion completa del JS).

No toca EVENTOS, NOTICIAS (salvo techo_max), MARGEN ni la logica del JS: eso lo mantiene
la revision semanal de los viernes.

Salida para el workflow (GITHUB_OUTPUT): changed=true|false, warn=true|false, message=...
Codigo de salida != 0 = error (el workflow falla y GitHub avisa por correo).
"""
import datetime as dt
import json
import math
import os
import re
import ssl
import subprocess
import sys
import tempfile
import time
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
HTML_PATH = os.environ.get('BCV_HTML', os.path.join(REPO, 'index.html'))
CERT_PATH = os.path.join(REPO, 'certs', 'sectigo-ov-r36.pem')
JS_HELPER = os.path.join(HERE, 'js_forecast.js')
BCV_HOME = 'https://www.bcv.org.ve/'
XLS_URL = 'https://www.bcv.org.ve/sites/default/files/EstadisticasGeneral/2_1_2{q}{yy}_smc.xls'

MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic']
MES_LARGO = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
             'septiembre', 'octubre', 'noviembre', 'diciembre']
MES_IDX = {m: i + 1 for i, m in enumerate(MES_LARGO)}
MES_IDX['setiembre'] = 9

warnings = []


def log(msg):
    print(msg, flush=True)


def warn(msg):
    warnings.append(msg)
    print('::warning::' + msg, flush=True)


def fail(msg):
    print('::error::' + msg, flush=True)
    summary('**Error:** ' + msg)
    sys.exit(1)


def set_output(**kw):
    path = os.environ.get('GITHUB_OUTPUT')
    for k, v in kw.items():
        log(f'output {k}={v}')
        if path:
            with open(path, 'a', encoding='utf-8') as f:
                f.write(f'{k}={v}\n')


def summary(text):
    path = os.environ.get('GITHUB_STEP_SUMMARY')
    if path:
        with open(path, 'a', encoding='utf-8') as f:
            f.write(text + '\n')


def corta(d):
    return f'{d.day} {MES[d.month - 1]}'


# ---------------------------------------------------------------- red / BCV
def ssl_ctx():
    ctx = ssl.create_default_context()  # CAs del sistema, verificacion completa
    ctx.load_verify_locations(cafile=CERT_PATH)  # + intermedio que el BCV no envia
    return ctx


def fetch(url, binary=False, tries=3, wait=45):
    last = None
    for k in range(tries):
        try:
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (bcv-forecast daily update)'})
            with urllib.request.urlopen(req, context=ssl_ctx(), timeout=60) as r:
                data = r.read()
            return data if binary else data.decode('utf-8', errors='replace')
        except Exception as e:  # noqa: BLE001
            last = e
            log(f'intento {k + 1}/{tries} fallo para {url}: {e}')
            if k + 1 < tries:
                time.sleep(wait)
    raise RuntimeError(f'No se pudo leer {url}: {last}')


def leer_bcv():
    h = fetch(BCV_HOME)
    m = re.search(r'USD.*?<strong class="strong-tb">\s*([\d.,]+)\s*</strong>', h, re.S)
    if not m:
        fail('bcv.org.ve respondio pero no se encontro la tasa USD (cambio el formato de la pagina?).')
    tasa = round(float(m.group(1).replace('.', '').replace(',', '.')), 2)
    f = re.search(r'Fecha Valor:\s*<span[^>]*content="(\d{4})-(\d{2})-(\d{2})', h)
    if f:
        fv = dt.date(int(f.group(1)), int(f.group(2)), int(f.group(3)))
    else:
        f = re.search(r'Fecha Valor:.*?(\d{1,2})\s+(?:de\s+)?([A-Za-záéíóúÁÉÍÓÚ]+)\s+(?:de\s+)?(\d{4})', h, re.S)
        mes = MES_IDX.get(f.group(2).lower()) if f else None
        if not mes:
            fail('Hay tasa USD en bcv.org.ve pero no se pudo leer la Fecha Valor: el BCV cambio el formato otra vez.')
        fv = dt.date(int(f.group(3)), mes, int(f.group(1)))
    return tasa, fv


def sesiones_xls(desde, hasta):
    """{fecha_valor: tasa USD Venta ASK} de los XLS trimestrales que cubren [desde, hasta]."""
    import xlrd  # instalado por el workflow
    trimestres = set()
    d = desde
    while d <= hasta:
        trimestres.add((d.year, 'abcd'[(d.month - 1) // 3]))
        d += dt.timedelta(days=1)
    out = {}
    for year, q in sorted(trimestres):
        url = XLS_URL.format(q=q, yy=str(year)[2:])
        book = xlrd.open_workbook(file_contents=fetch(url, binary=True))
        for sh in book.sheets():
            fv = None
            for r in range(min(sh.nrows, 10)):
                for c in sh.row_values(r):
                    m = re.search(r'Fecha Valor:\s*(\d{2})/(\d{2})/(\d{4})', str(c))
                    if m:
                        fv = dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            if not fv:
                continue
            for r in range(sh.nrows):
                row = sh.row_values(r)
                if len(row) > 6 and str(row[1]).strip() == 'USD':
                    try:
                        out[fv] = round(float(row[6]), 2)
                    except (TypeError, ValueError):
                        pass
                    break
    return out


# ---------------------------------------------------------------- HTML
def arr_match(h, name):
    m = re.search(r'(var\s+' + name + r'\s*=\s*\[)(.*?)(\])', h, re.S)
    if not m:
        fail(f'No se encontro {name} en index.html')
    return m


def js_list(h, name):
    body = arr_match(h, name).group(2)
    if name in ('allDates', 'DIAS_FC'):
        return re.findall(r"'([^']*)'", body)
    return [float(x) for x in body.split(',') if x.strip()]


def append_items(h, name, items):
    m = arr_match(h, name)
    body = m.group(2)
    sep = ', ' if body.strip() else ''
    return h[:m.end(2)] + sep + ', '.join(items) + h[m.end(2):]


def replace_one(h, pattern, repl, what):
    new, n = re.subn(pattern, repl, h, count=1, flags=re.S)
    if n != 1:
        fail(f'No se pudo actualizar {what} (patron no encontrado).')
    return new


def fecha_de_corta(s, ref):
    """'2 dic' -> date, con el anio mas reciente que no supere ref."""
    d, m = s.split()
    f = dt.date(ref.year, MES.index(m) + 1, int(d))
    return f if f <= ref else f.replace(year=ref.year - 1)


def run_js(path):
    r = subprocess.run(['node', JS_HELPER, path], capture_output=True, text=True, timeout=120)
    if r.returncode != 0:
        fail('El JS de index.html fallo al ejecutarse en Node:\n' + r.stderr[-2000:])
    return json.loads(r.stdout)


def pronostico_python(h, TASAS, CAMBIOS, allDates):
    """Formula documentada de la tarea diaria (solo como control cruzado del JS)."""
    LAM = float(re.search(r'var\s+LAM\s*=\s*([\d.]+)', h).group(1))
    Z = float(re.search(r'var\s+Z\s*=\s*([\d.]+)', h).group(1))
    ev = re.search(r'var\s+EVENTOS\s*=\s*\[(.*?)\];', h, re.S)
    EVENTOS = []
    if ev:
        for e in re.findall(r'\{(.*?)\}', ev.group(1), re.S):
            fe = re.search(r"fecha\s*:\s*'([^']+)'", e)
            pm = re.search(r'peso_max\s*:\s*([\d.]+)', e)
            dd = re.search(r'decae_dias\s*:\s*([\d.]+)', e)
            if fe and pm and dd:
                EVENTOS.append({'fecha': fe.group(1), 'peso_max': float(pm.group(1)), 'decae_dias': float(dd.group(1))})
    nm = re.search(r'var\s+NOTICIAS\s*=\s*\{(.*?)\};', h, re.S)
    if nm:
        g = lambda k, d: float(re.search(k + r'\s*:\s*(-?[\d.]+)', nm.group(1)).group(1)) if re.search(k + r'\s*:\s*(-?[\d.]+)', nm.group(1)) else d
        NOT = {'nivel': g('nivel', 0), 'peso_max': g('peso_max', 0), 'techo_max': g('techo_max', 0)}
    else:
        NOT = {'nivel': 0, 'peso_max': 0, 'techo_max': 0}
    km = re.search(r'var\s+K_NOTICIAS\s*=\s*([\d.]+)', h)
    K = float(km.group(1)) if km else 0.75
    mg = re.search(r'var\s+MARGEN\s*=\s*\{\s*m1w\s*:\s*([\d.]+)\s*,\s*m2w\s*:\s*([\d.]+)', h)
    m1w, m2w = (float(mg.group(1)), float(mg.group(2))) if mg else (0.0, 0.0)

    def ewma_mean(s):
        n = len(s); w = [LAM ** (n - 1 - i) for i in range(n)]
        return sum(w[i] * s[i] for i in range(n)) / sum(w)

    N = len(CAMBIOS); W = [LAM ** (N - 1 - i) for i in range(N)]; TW = sum(W)
    MU_EWMA = sum(W[i] * CAMBIOS[i] for i in range(N)) / TW
    SIG = (sum(W[i] * (CAMBIOS[i] - MU_EWMA) ** 2 for i in range(N)) / TW) ** 0.5
    today = len(allDates) - 1
    act = []
    for e in EVENTOS:
        if e['fecha'] in allDates:
            i = allDates.index(e['fecha']); d = today - i
            if 0 <= d < e['decae_dias']:
                act.append((i, d, e))
    act.sort(key=lambda x: -x[0])
    if act:
        i, d, e = act[0]
        MU_PRE = ewma_mean(CAMBIOS[:i]); post = CAMBIOS[i:]; MU_EV = sum(post) / len(post)
        PE = e['peso_max'] * max(0, 1 - d / e['decae_dias']); boost = e['peso_max'] - PE
    else:
        MU_PRE, MU_EV, PE, boost = MU_EWMA, 0, 0, 0
    PNM = max(NOT['techo_max'], min(0.20, NOT['peso_max'] + boost))
    PN = PNM * abs(NOT['nivel']) / 2
    MU = (1 - PE - PN) * MU_PRE + PE * MU_EV + PN * NOT['nivel'] * K * SIG
    return {'MU': MU, 'SIG': SIG, 'Z': Z, 'm1w': m1w, 'm2w': m2w, 'PESO_NOTICIAS_MAX': PNM}


def valores_log(p, base):
    MU, SIG, Z = p['MU'], p['SIG'], p['Z']
    lm = math.log(1 + MU)
    r = {}
    for t, s, m in ((5, '1w', p['m1w']), (10, '2w', p['m2w'])):
        b = base * (1 + MU) ** t
        pred = round(b * (1 + m), 2)
        r['pred' + s] = pred
        r['b' + s] = round(b, 2)
        r['ci' + s + '_l'] = round(base * math.exp(t * lm - Z * SIG * math.sqrt(t)), 2)
        r['ci' + s + '_u'] = max(round(base * math.exp(t * lm + Z * SIG * math.sqrt(t)), 2), pred)
    return r


def validar_html(h):
    if not h.rstrip().endswith('</html>') or '</script>' not in h:
        fail('index.html parece truncado (no termina en </html> o no tiene </script>).')


def main():
    h = open(HTML_PATH, encoding='utf-8').read()
    validar_html(h)

    allDates = js_list(h, 'allDates'); TASAS = js_list(h, 'TASAS'); CAMBIOS = js_list(h, 'CAMBIOS')
    if not (len(allDates) == len(TASAS) == len(CAMBIOS) + 1):
        fail(f'Arrays inconsistentes: allDates={len(allDates)} TASAS={len(TASAS)} CAMBIOS={len(CAMBIOS)}')

    tasa, fv = leer_bcv()
    nueva = corta(fv)
    log(f'BCV: {tasa} Fecha Valor {fv} ({nueva})')
    if nueva in allDates:
        log(f'{nueva} ya esta cargada; nada que hacer.')
        summary(f'Sin cambios: la Fecha Valor {nueva} ({tasa}) ya estaba cargada.')
        set_output(changed='false', warn='false', message='sin cambios')
        return

    ultima_s = allDates[-1]
    ultima = fecha_de_corta(ultima_s, fv)
    if ultima >= fv:
        fail(f'La Fecha Valor del BCV ({fv}) no es posterior a la ultima cargada ({ultima_s}).')

    # Sesiones faltantes entre la ultima cargada y la nueva Fecha Valor
    nuevas = []  # [(date, tasa)]
    habiles = [ultima + dt.timedelta(days=k) for k in range(1, (fv - ultima).days)]
    habiles = [d for d in habiles if d.weekday() < 5]
    if habiles:
        try:
            ses = sesiones_xls(habiles[0], habiles[-1])
            for d in habiles:
                if d in ses:
                    nuevas.append((d, ses[d]))
            log(f'Sesiones faltantes completadas desde XLS: {[corta(d) for d, _ in nuevas]} '
                f'(dias habiles sin sesion BCV/feriados: {[corta(d) for d in habiles if d not in ses]})')
        except Exception as e:  # noqa: BLE001
            warn(f'No se pudieron leer los XLS del BCV ({e}). Posibles sesiones faltantes sin cargar: '
                 f'{", ".join(corta(d) for d in habiles)}. Se agrega solo {nueva}.')
    nuevas.append((fv, tasa))

    # a-c. arrays
    prev = TASAS[-1]
    fechas_items, tasas_items, camb_items = [], [], []
    for d, t in nuevas:
        fechas_items.append(f"'{corta(d)}'")
        tasas_items.append(repr(t))
        camb_items.append(f'{(t - prev) / prev:.8f}')
        allDates.append(corta(d)); TASAS.append(t); CAMBIOS.append((t - prev) / prev)
        prev = t
    h = append_items(h, 'allDates', fechas_items)
    h = append_items(h, 'TASAS', tasas_items)
    h = append_items(h, 'CAMBIOS', camb_items)

    # d. DIAS_FC: 10 dias habiles siguientes a la Fecha Valor
    fc = []
    d = fv
    while len(fc) < 10:
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            fc.append(d)
    m = arr_match(h, 'DIAS_FC')
    h = h[:m.start(2)] + ', '.join(f"'{corta(x)}'" for x in fc) + h[m.end(2):]
    d1, d2 = fc[4], fc[9]

    n = len(TASAS)
    fl = f'{fv.day} de {MES_LARGO[fv.month - 1]} de {fv.year}'
    # e/h. linea de cabecera: fecha larga + calibracion con numero de sesiones
    h = replace_one(h, r'(Ultima actualizacion:\s*)\d{1,2} de [a-z]+ de \d{4}', r'\g<1>' + fl, 'fecha larga del header')
    h = replace_one(h, r'(Calibracion:\s*\d{1,2} [a-z]{3} &ndash; )[^(<]*?\(\d+ sesiones\)',
                    r'\g<1>' + f'{nueva} {fv.year} ({n} sesiones)', 'calibracion')
    # f/g. tarjeta principal
    h = replace_one(h, r'(<div class="cv" id="bv">)[^<]*(</div>)', r'\g<1>' + f'{tasa:.2f}' + r'\g<2>', 'tarjeta bv')
    h = replace_one(h, r'(id="bv">[^<]*</div>\s*<div class="cs">USD/VES - )[^<]*(</div>)',
                    r'\g<1>' + f'{nueva} {fv.year}' + r'\g<2>', 'fecha de la tarjeta principal')
    if f'USD/VES - {ultima_s} ' in h:
        fail('Quedo la fecha anterior en la tarjeta principal.')
    # l/m. tarjetas de proyeccion
    h = replace_one(h, r'(Proyeccion - 1 semana</div>.*?<div class="cs">)[^<]*(</div>)',
                    r'\g<1>' + f'{corta(d1)} {d1.year}' + r'\g<2>', 'tarjeta 1 semana')
    h = replace_one(h, r'(Proyeccion - 2 semanas</div>.*?<div class="cs">)[^<]*(</div>)',
                    r'\g<1>' + f'{corta(d2)} {d2.year}' + r'\g<2>', 'tarjeta 2 semanas')

    # 5. pronostico: el JS de la pagina manda
    with tempfile.NamedTemporaryFile('w', suffix='.html', delete=False, encoding='utf-8') as tmp:
        tmp.write(h)
    js = run_js(tmp.name)
    os.unlink(tmp.name)
    if abs(js['base'] - tasa) > 1e-9:
        fail(f'El JS tomo como base {js["base"]} en vez de {tasa}.')
    if js['m1w'] == 0 and js['m2w'] == 0:
        warn('MARGEN es 0 o no existe en el HTML.')
    r = valores_log(js, tasa)
    # control: lo que muestra la pagina (F[5], F[10]) debe coincidir con lo registrado
    for t, s in ((5, '1w'), (10, '2w')):
        F = js[f'F{t}']
        if abs(F['c'] - r['pred' + s]) > 0.006 or abs(F['u2'] - r['ci' + s + '_u']) > 0.006 or abs(F['l2'] - r['ci' + s + '_l']) > 0.006:
            warn(f'La pagina muestra F[{t}]={F} pero el registro calculo {r}. Revisar margenT/formula.')
    # control cruzado con la formula documentada en Python
    py = valores_log(pronostico_python(h, TASAS, CAMBIOS, allDates), tasa)
    dif = {k: (r[k], py[k]) for k in r if abs(r[k] - py[k]) > 0.006}
    if dif:
        warn(f'El JS de la pagina y la formula documentada difieren (se uso el JS): {dif}. '
             'Probablemente la revision semanal cambio la formula; revisar.')

    # trinquete NOTICIAS.techo_max (unica escritura sobre NOTICIAS)
    pnm = js.get('PESO_NOTICIAS_MAX')
    nm = re.search(r'(var\s+NOTICIAS\s*=\s*\{[^}]*?techo_max\s*:\s*)([\d.]+)', h, re.S)
    if pnm is not None and nm and pnm > float(nm.group(2)) + 1e-12:
        h = h[:nm.start(2)] + repr(round(pnm, 6)) + h[nm.end(2):]
        log(f'NOTICIAS.techo_max {nm.group(2)} -> {pnm}')

    # 6. FORECAST_LOG
    fm = re.search(r'(var\s+FORECAST_LOG\s*=\s*\[)(.*?)(\]\s*;)', h, re.S)
    if not fm:
        fail('No se encontro FORECAST_LOG.')
    if re.search(r"fecha\s*:\s*'" + re.escape(nueva) + "'", fm.group(2)):
        warn(f'FORECAST_LOG ya tenia {nueva}; no se duplica.')
    else:
        entry = (f"{{fecha:'{nueva}',i:{n - 1},pred1w:{r['pred1w']!r},pred2w:{r['pred2w']!r},"
                 f"b1w:{r['b1w']!r},b2w:{r['b2w']!r},ci1w_l:{r['ci1w_l']!r},ci1w_u:{r['ci1w_u']!r},"
                 f"ci2w_l:{r['ci2w_l']!r},ci2w_u:{r['ci2w_u']!r}}}")
        body = fm.group(2).rstrip()
        sep = ',\n  ' if body else ''
        h = h[:fm.start(2)] + body + sep + entry + h[fm.end(2):]

    # 7. verificaciones finales
    validar_html(h)
    with tempfile.TemporaryDirectory() as td:
        jsfile = os.path.join(td, 'check.js')
        with open(jsfile, 'w', encoding='utf-8') as f:
            f.write('\n;\n'.join(re.findall(r'<script>(.*?)</script>', h, re.S)))
        chk = subprocess.run(['node', '--check', jsfile], capture_output=True, text=True)
        if chk.returncode != 0:
            fail('node --check fallo sobre el JS actualizado:\n' + chk.stderr[-2000:])
        final = os.path.join(td, 'final.html')
        with open(final, 'w', encoding='utf-8') as f:
            f.write(h)
        js2 = run_js(final)
        if js2.get('renderError'):
            fail('El JS de la pagina actualizada lanza un error al renderizar:\n' + js2['renderError'][-1500:])
        if abs(js2['F5']['c'] - r['pred1w']) > 0.006 or abs(js2['F10']['c'] - r['pred2w']) > 0.006:
            fail('Tras escribir el HTML, la pagina muestra un pronostico distinto al registrado.')

    with open(HTML_PATH, 'w', encoding='utf-8') as f:
        f.write(h)

    agregadas = [corta(d) for d, _ in nuevas]
    msg = (f'Daily update {nueva}')
    linea = (f'Tasa del {nueva}: {tasa:.2f} | sesiones agregadas: {", ".join(agregadas)} ({n} en total) | '
             f'1 semana ({corta(d1)}): {r["pred1w"]} [{r["ci1w_l"]} - {r["ci1w_u"]}] | '
             f'2 semanas ({corta(d2)}): {r["pred2w"]} [{r["ci2w_l"]} - {r["ci2w_u"]}]')
    log(linea)
    summary('### ' + msg + '\n\n' + linea + ('\n\n**Avisos:**\n' + '\n'.join('- ' + w for w in warnings) if warnings else ''))
    msg_path = os.environ.get('BCV_COMMIT_MSG', os.path.join(tempfile.gettempdir(), 'bcv_commit_msg.txt'))
    with open(msg_path, 'w', encoding='utf-8') as f:
        f.write(msg + '\n\n' + linea + '\n' + ''.join('\nAviso: ' + w for w in warnings) + '\n')
    set_output(changed='true', warn='true' if warnings else 'false', message=msg)


if __name__ == '__main__':
    main()
