// Ejecuta en Node el JS de index.html (el mismo que corre en el navegador) y devuelve
// los valores del pronostico. Asi el pronostico registrado en FORECAST_LOG sale de la
// misma formula que muestra la pagina ("el JS manda").
// Uso: node js_forecast.js index.html  -> imprime JSON en stdout
'use strict';
const fs = require('fs');
const vm = require('vm');

const html = fs.readFileSync(process.argv[2], 'utf8');
const blocks = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
if (!blocks.length) throw new Error('No hay <script> inline en el HTML');
let code = blocks.join('\n;\n');

const HOOK = 'var F=[];';
if (code.split(HOOK).length !== 2) throw new Error('No se encontro exactamente un "' + HOOK + '" en el JS');
code = code.replace(HOOK, HOOK + `
globalThis.__X = {
  MU: MU, SIG: SIG, Z: Z, LAM: LAM,
  base: TASAS[TASAS.length-1],
  m1w: MARGEN.m1w, m2w: MARGEN.m2w,
  PESO_NOTICIAS_MAX: (typeof PESO_NOTICIAS_MAX !== 'undefined') ? PESO_NOTICIAS_MAX : null,
  F: F
};`);

// Stub universal para document/Chart: cualquier propiedad o llamada devuelve otro stub.
function stub() {
  const fn = function () {};
  return new Proxy(fn, {
    get(t, p) {
      if (p === Symbol.toPrimitive) return () => '';
      if (p === 'length') return 0;
      if (p === Symbol.iterator) return function* () {};
      if (p in t && p !== 'prototype') return t[p];
      return (t[p] = stub());
    },
    set(t, p, v) { t[p] = v; return true; },
    apply() { return stub(); },
    construct() { return stub(); },
  });
}

const listeners = [];
const sandbox = {
  console,
  Math, Date, JSON, parseFloat, parseInt, isNaN, Number, String, Array, Object,
  document: stub(),
  Chart: stub(),
  navigator: stub(),
  localStorage: stub(),
  setTimeout: () => 0, clearTimeout: () => {},
};
sandbox.window = new Proxy(sandbox, {
  get(t, p) {
    if (p === 'addEventListener') return (ev, f) => listeners.push([ev, f]);
    return p in t ? t[p] : undefined;
  },
});
sandbox.addEventListener = (ev, f) => listeners.push([ev, f]);
vm.createContext(sandbox);
vm.runInContext(code, sandbox, { filename: 'index.html.js' });

let renderError = null;
for (const [ev, f] of listeners) {
  if (ev !== 'load' && ev !== 'DOMContentLoaded') continue;
  try { f(); } catch (e) { renderError = String(e && e.stack || e); }
}
const X = sandbox.__X;
if (!X) throw new Error('El JS no llego a calcular el pronostico (no se ejecuto "var F=[];")');
if (X.F.length < 11) throw new Error('F tiene ' + X.F.length + ' elementos (se esperaban 11)');
process.stdout.write(JSON.stringify({
  MU: X.MU, SIG: X.SIG, Z: X.Z, LAM: X.LAM, base: X.base, m1w: X.m1w, m2w: X.m2w,
  PESO_NOTICIAS_MAX: X.PESO_NOTICIAS_MAX,
  F5: X.F[5], F10: X.F[10],
  renderError,
}));
