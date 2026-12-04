// Marca una versión nueva de la app (fecha y hora): actualiza js/version.js y version.json.
// La app compara su versión con version.json cada pocos minutos y, si hay una nueva, muestra el aviso "Actualizar".
// Correrlo antes de cada commit que cambie la app (index.html, css/ o js/): node herramientas/nueva-version.cjs
const fs = require('fs'), path = require('path');
const raiz = path.resolve(__dirname, '..');
const d = new Date(), p = n => String(n).padStart(2, '0');
const v = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
const archivos = ['index.html', 'css/app.css', ...fs.readdirSync(path.join(raiz, 'js')).filter(f => f.endsWith('.js')).map(f => 'js/' + f)];
fs.writeFileSync(path.join(raiz, 'js/version.js'), `// La escribe herramientas/nueva-version.cjs: no editar a mano.\nexport const VERSION = '${v}';\n`);
fs.writeFileSync(path.join(raiz, 'version.json'), JSON.stringify({ version: v, archivos }, null, 1) + '\n');
console.log('Versión', v);
