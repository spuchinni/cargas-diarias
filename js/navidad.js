// Motivo navideño: se activa solo del 1 de diciembre al 6 de enero.
// Nieve suave, gorro en el logo y luces en la barra. Cada usuario puede apagarlo con el botón ❄ (queda guardado en su navegador).
const hoy = new Date(), mes = hoy.getMonth(), dia = hoy.getDate();
const temporada = mes === 11 || (mes === 0 && dia <= 6) || location.search.includes('navidad');
const CLAVE = 'navidadApagada';
const leer = () => { try { return localStorage.getItem(CLAVE) === '1'; } catch { return false; } };
const grabar = v => { try { v ? localStorage.setItem(CLAVE, '1') : localStorage.removeItem(CLAVE); } catch {} };

let capa = null;
function nieve() {
  if (capa || matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  capa = document.createElement('div');
  capa.className = 'nieve'; capa.setAttribute('aria-hidden', 'true');
  for (let i = 0; i < 40; i++) {
    const c = document.createElement('i');
    c.textContent = Math.random() < .5 ? '❄' : '•';
    c.style.left = Math.random() * 100 + 'vw';
    c.style.fontSize = (8 + Math.random() * 12) + 'px';
    c.style.opacity = (.35 + Math.random() * .5).toFixed(2);
    c.style.animationDuration = (9 + Math.random() * 12) + 's';
    c.style.animationDelay = (-Math.random() * 20) + 's';
    c.style.setProperty('--deriva', (Math.random() * 60 - 30) + 'px');
    capa.appendChild(c);
  }
  document.body.appendChild(capa);
}

function aplicar(activo) {
  document.body.classList.toggle('navidad', activo);
  if (activo) nieve(); else { capa?.remove(); capa = null; }
  const b = document.getElementById('navidadBtn');
  if (b) { b.title = activo ? 'Apagar motivo navideño' : 'Encender motivo navideño'; b.setAttribute('aria-pressed', activo); }
}

if (temporada) {
  const barra = document.getElementById('barra');
  const marca = barra?.querySelector('.marca');
  if (marca) {
    const g = document.createElement('span');
    g.className = 'gorro'; g.setAttribute('aria-hidden', 'true');
    g.innerHTML = '<svg viewBox="0 0 40 34" width="28" height="24"><path d="M4 26 C10 10 22 2 34 8 C30 12 28 18 30 26 Z" fill="#d42a2a"/><rect x="1" y="24" width="32" height="8" rx="4" fill="#fff"/><circle cx="35" cy="9" r="4.5" fill="#fff"/></svg>';
    marca.insertBefore(g, marca.firstChild);
  }
  if (barra) {
    const luces = document.createElement('div');
    luces.className = 'luces'; luces.setAttribute('aria-hidden', 'true');
    luces.innerHTML = '<i></i>'.repeat(30);
    barra.appendChild(luces);
    const b = document.createElement('button');
    b.id = 'navidadBtn'; b.className = 'boton-barra'; b.type = 'button'; b.textContent = '❄';
    b.addEventListener('click', () => { const ap = !leer(); grabar(ap); aplicar(!ap); });
    barra.insertBefore(b, barra.querySelector('.menu'));
  }
  aplicar(!leer());
}
