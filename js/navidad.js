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
  const BARRA = barra;
  // muérdagos colgando de la barra
  const MUERDAGO='<svg viewBox="0 0 70 60" width="58" height="50"><path d="M35 0v14" stroke="#8b5a2b" stroke-width="2"/><path d="M35 14c-10-6-22-4-30 6 10 4 22 4 30-6z" fill="#2e8b57"/><path d="M35 14c10-6 22-4 30 6-10 4-22 4-30-6z" fill="#3aa864"/><path d="M35 16c-8 4-14 14-14 26 9-4 14-14 14-26z" fill="#267a4a"/><path d="M35 16c8 4 14 14 14 26-9-4-14-14-14-26z" fill="#2e8b57"/><path d="M35 12c-6-6-14-8-14-2 0 4 8 4 14 2zm0 0c6-6 14-8 14-2 0 4-8 4-14 2z" fill="#d42a2a"/><path d="M33 13l-5 12 4-1 2 3zm4 0l5 12-4-1-2 3z" fill="#b71c1c"/><circle cx="31" cy="22" r="3.6" fill="#f4f4f4" stroke="#ddd"/><circle cx="38" cy="21" r="3.6" fill="#f4f4f4" stroke="#ddd"/><circle cx="35" cy="26" r="3.6" fill="#f4f4f4" stroke="#ddd"/></svg>';
  for(const lado of ['izq','der']){const m=document.createElement('div');m.className='muerdago '+lado;m.setAttribute('aria-hidden','true');m.innerHTML=MUERDAGO;BARRA.appendChild(m)}
  const TRINEO='<svg viewBox="0 0 300 90" width="260" height="78"><g fill="#7a4a24"><g transform="matrix(-1 0 0 1 96 0)"><g class="ren"><ellipse cx="40" cy="48" rx="20" ry="9"/><path d="M24 50l-6 16M30 52l-2 15M50 52l4 15M56 50l8 14" stroke="#7a4a24" stroke-width="3"/><path d="M58 44l10-12 6 2-6 12z"/><path d="M68 32l-4-12M68 32l6-10M64 24l-6-4M72 24l6-6" stroke="#5a3519" stroke-width="2.4" fill="none"/><circle cx="76" cy="35" r="2.6" fill="#ff3b3b"/></g></g><g transform="translate(70 4)"><g transform="matrix(-1 0 0 1 96 0)"><g class="ren"><ellipse cx="40" cy="48" rx="20" ry="9"/><path d="M24 50l-6 16M30 52l-2 15M50 52l4 15M56 50l8 14" stroke="#7a4a24" stroke-width="3"/><path d="M58 44l10-12 6 2-6 12z"/><path d="M68 32l-4-12M68 32l6-10M64 24l-6-4M72 24l6-6" stroke="#5a3519" stroke-width="2.4" fill="none"/></g></g></g></g><path d="M150 54 C160 46 175 52 190 56" stroke="#c9a227" stroke-width="1.6" fill="none"/><path d="M190 40h70c6 0 10 4 8 12l-4 14h-66c-8 0-12-6-10-14z" fill="#c62828"/><path d="M272 74h-86c-8 0-12-4-12-10" stroke="#e0b030" stroke-width="3.5" fill="none"/><path d="M196 66l-4 8M256 66l2 8" stroke="#e0b030" stroke-width="3"/><path d="M236 40c-4-14 4-22 14-22s16 8 14 22z" fill="#d32f2f"/><circle cx="246" cy="20" r="7" fill="#f7d1b5"/><path d="M238 22c0 10 6 16 8 16s8-6 8-16c-4 4-12 4-16 0z" fill="#fff"/><path d="M237 16c2-10 14-12 20-4l10 6-4 3c-6-4-14-6-26-5z" fill="#d32f2f"/><circle cx="268" cy="21" r="3.2" fill="#fff"/><rect x="236" y="14" width="22" height="4" rx="2" fill="#fff"/><path d="M262 30c8-4 14-2 16 4l-4 8-12-4z" fill="#8d6e63"/></svg>';
  // Papá Noel cruza la pantalla en cualquier sentido y a cualquier altura; a veces, estrellas fugaces (también para cualquier lado).
  // Si se lo toca, tira regalos.
  const azar=(a,b)=>a+Math.random()*(b-a);
  const COLORES=['#d42a2a','#1f7a4d','#215096','#e08a00','#8e44ad'];
  const REGALO=c=>`<svg viewBox="0 0 24 24" width="24" height="24"><path d="M12 6c-3-5-8-4-6-1 1 1 4 1 6 1zm0 0c3-5 8-4 6-1-1 1-4 1-6 1z" fill="none" stroke="#ffd54f" stroke-width="1.8"/><rect x="2" y="10" width="20" height="12" rx="1.5" fill="${c}"/><rect x="1" y="6" width="22" height="5" rx="1.5" fill="${c}"/><rect x="10.5" y="6" width="3" height="16" fill="#ffd54f"/></svg>`;
  const regalos=(x,y)=>{for(let i=0;i<7;i++){const g=document.createElement('div');g.className='regalo';g.setAttribute('aria-hidden','true');
      g.innerHTML=REGALO(COLORES[i%COLORES.length]);g.style.left=x-12+'px';g.style.top=y-12+'px';document.body.appendChild(g);
      const dx=azar(-160,160),sube=azar(40,110),cae=innerHeight-y+40,gira=azar(-540,540);
      g.animate([{transform:'translate(0,0) rotate(0) scale(.6)'},{transform:`translate(${dx*.35}px,${-sube}px) rotate(${gira*.3}deg) scale(1)`,offset:.25},
        {transform:`translate(${dx}px,${cae}px) rotate(${gira}deg) scale(1)`}],{duration:azar(1500,2400),easing:'cubic-bezier(.3,0,.8,.6)',delay:i*60,fill:'forwards'})
        .onfinish=()=>g.remove()}};
  const trineo=()=>{const t=document.createElement('div');t.className='trineo';t.title='¡Tocame!';t.innerHTML=TRINEO;
    const der=Math.random()<.5,w=innerWidth<=800?190:270,H=innerHeight,alto=innerWidth<=800?60:80;
    if(der)t.classList.add('der');                                   // va de izquierda a derecha: el trineo mira para el otro lado
    const x0=der?-w:innerWidth,x1=der?innerWidth:-w,y0=azar(60,H-alto),y1=azar(60,H-alto),pasos=5,kf=[];
    for(let i=0;i<=pasos;i++){const f=i/pasos,y=y0+(y1-y0)*f+(i&&i<pasos?azar(-60,60):0);
      kf.push({transform:`translate(${x0+(x1-x0)*f}px,${Math.max(40,Math.min(H-alto,y))}px)`})}
    t.addEventListener('pointerdown',e=>{e.preventDefault();regalos(e.clientX,e.clientY)});
    document.body.appendChild(t);
    t.animate(kf,{duration:azar(9000,14000),easing:'linear',fill:'forwards'}).onfinish=()=>t.remove()};
  const fugaces=()=>{const s=Math.random()<.5?1:-1;                 // 1: hacia la izquierda; -1: hacia la derecha
    for(let i=0;i<3;i++){const e=document.createElement('div');e.className='fugaz';e.setAttribute('aria-hidden','true');e.style.setProperty('--s',s);
      e.style.left=(s>0?25+Math.random()*70:5+Math.random()*60)+'vw';e.style.top=(40+Math.random()*innerHeight*.4)+'px';e.style.animationDelay=(i*0.7+Math.random()*.4)+'s';
      document.body.appendChild(e);e.addEventListener('animationend',()=>e.remove())}};
  const vuelo=()=>{setTimeout(vuelo,azar(25000,50000));
    if(!document.body.classList.contains('navidad')||document.hidden||matchMedia('(prefers-reduced-motion: reduce)').matches)return;
    Math.random()<.7?trineo():fugaces()};
  setTimeout(()=>{if(document.body.classList.contains('navidad'))trineo();setTimeout(vuelo,azar(25000,50000))},4000);
  // Arbolito con regalos y tarjeta de ADA en la esquina de abajo a la derecha
  const ARBOL='<svg viewBox="0 0 120 140" width="120" height="140"><rect x="53" y="112" width="14" height="16" fill="#7a4a24"/><path d="M60 20 20 70h16L14 100h20L6 122h108L86 100h20L84 70h16z" fill="#1f7a4d"/><path d="M60 20 40 46h40z" fill="#2e8b57"/><path d="M30 68q30 14 60 0M24 98q36 16 72 0" stroke="#ffd54f" stroke-width="2.4" fill="none"/>'
    +[[48,58,'#ff3b3b'],[72,62,'#38bdf8'],[40,86,'#ffc400'],[62,90,'#ff3b3b'],[84,84,'#22c55e'],[30,112,'#38bdf8'],[52,116,'#ffc400'],[76,114,'#ff3b3b'],[96,110,'#ffc400']].map(([x,y,c],i)=>`<circle class="foco" style="animation-delay:${i*.25}s" cx="${x}" cy="${y}" r="3.6" fill="${c}"/>`).join('')
    +'<path class="astro" d="M60 4l4 9 10 1-8 6 3 10-9-6-9 6 3-10-8-6 10-1z" fill="#ffd54f"/>'
    +'<rect x="8" y="118" width="26" height="20" rx="2" fill="#d42a2a"/><rect x="19" y="118" width="4" height="20" fill="#ffd54f"/><rect x="6" y="114" width="30" height="6" rx="2" fill="#e53935"/>'
    +'<rect x="84" y="122" width="22" height="16" rx="2" fill="#215096"/><rect x="93" y="122" width="4" height="16" fill="#fff"/><rect x="82" y="118" width="26" height="6" rx="2" fill="#2a63b8"/>'
    +'<rect x="38" y="126" width="16" height="12" rx="2" fill="#8e44ad"/><rect x="44" y="126" width="3" height="12" fill="#ffd54f"/></svg>';
  const esq=document.createElement('div');esq.className='esquina';esq.setAttribute('aria-hidden','true');
  esq.innerHTML=ARBOL+'<div class="tarjeta-ada"><b>ADA</b><span>¡Felices fiestas!</span><small>y próspero año nuevo</small></div>';
  document.body.appendChild(esq);
  aplicar(!leer());
}
