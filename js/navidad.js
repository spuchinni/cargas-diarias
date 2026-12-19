// Motivo navideño: se activa solo del 1 de diciembre al 6 de enero.
// Nieve suave, logo de ADA con gorro y luces en la barra. Cada usuario puede apagarlo con el botón ❄ (queda guardado en su navegador).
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
  const lg = document.querySelector('#barra .marca img');           // logo de ADA con gorro navideño
  if (lg) { lg.dataset.orig ||= lg.getAttribute('src'); lg.src = activo ? 'img/ada-navidad.png' : lg.dataset.orig; }
  if (activo) nieve(); else { capa?.remove(); capa = null; }
  const b = document.getElementById('navidadBtn');
  if (b) { b.title = activo ? 'Apagar motivo navideño' : 'Encender motivo navideño'; b.setAttribute('aria-pressed', activo); }
}

if (temporada) {
  const barra = document.getElementById('barra');
  const marca = barra?.querySelector('.marca');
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
  // Papá Noel cruza la pantalla en cualquier sentido y a cualquier altura; a veces, estrellas fugaces (también para cualquier lado).
  // Flota y galopa, la nariz de Rudolph titila y deja una estela de brillitos. Si se lo toca, tira regalos de la bolsa.
  const azar=(a,b)=>a+Math.random()*(b-a);
  const TRINEO='<div class="giro"><div class="cuerpo"><div class="galope">'+['base','pata a','pata b','pata c'].map(c=>`<img class="${c}" src="img/santa.webp" alt="" draggable="false">`).join('')+'</div><i class="nariz"></i></div></div>';
  // regalos como los del trineo: caja, tapa, cinta y moño
  const PAPELES=[['#e8b730','#c62828'],['#2bb3a8','#f2c94c'],['#8e44ad','#f2c94c'],['#2e8b57','#d42a2a'],['#d42a2a','#f2c94c'],['#3a6fd8','#ffffff']];
  const REGALO=([c,k])=>`<svg viewBox="0 0 32 34" width="30" height="32"><path d="M16 9c-4-7-11-6-9-1 1 2 6 2 9 1z" fill="${k}" stroke="#0002"/><path d="M16 9c4-7 11-6 9-1-1 2-6 2-9 1z" fill="${k}" stroke="#0002"/><rect x="4" y="14" width="24" height="18" rx="1.5" fill="${c}"/><rect x="16" y="14" width="12" height="18" fill="#0000001f"/><rect x="2" y="9" width="28" height="6" rx="1.5" fill="${c}" stroke="#0002"/><rect x="14" y="9" width="4" height="23" fill="${k}"/><circle cx="16" cy="9" r="2.4" fill="${k}" stroke="#0003"/></svg>`;
  const BASTON='<svg viewBox="0 0 20 34" width="18" height="32"><path d="M6 32V10a5 5 0 0 1 10 0v3" fill="none" stroke="#fff" stroke-width="5" stroke-linecap="round"/><path d="M6 32V10a5 5 0 0 1 10 0v3" fill="none" stroke="#d42a2a" stroke-width="5" stroke-linecap="round" stroke-dasharray="3 3"/></svg>';
  const regalos=(x,y)=>{for(let i=0;i<8;i++){const g=document.createElement('div');g.className='regalo';g.setAttribute('aria-hidden','true');
      g.innerHTML=i===7?BASTON:REGALO(PAPELES[(i+Math.floor(Math.random()*6))%PAPELES.length]);g.style.left=x-15+'px';g.style.top=y-16+'px';document.body.appendChild(g);
      const dx=azar(-170,170),sube=azar(50,130),cae=innerHeight-y+50,gira=azar(-480,480),esc=azar(.8,1.25);
      g.animate([{transform:'translate(0,0) rotate(0) scale(.3)'},{transform:`translate(${dx*.35}px,${-sube}px) rotate(${gira*.3}deg) scale(${esc})`,offset:.25},
        {transform:`translate(${dx}px,${cae}px) rotate(${gira}deg) scale(${esc})`}],{duration:azar(1600,2500),easing:'cubic-bezier(.3,0,.8,.6)',delay:i*70,fill:'forwards'})
        .onfinish=()=>g.remove()}};
  const chispa=(x,y)=>{const c=document.createElement('i');c.className='chispa';c.textContent=Math.random()<.6?'✦':'•';
    c.style.left=x+'px';c.style.top=y+'px';c.style.fontSize=azar(8,16)+'px';document.body.appendChild(c);
    c.animate([{opacity:1,transform:'translate(-50%,-50%) scale(1)'},{opacity:0,transform:`translate(calc(-50% + ${azar(-14,14)}px),calc(-50% + ${azar(10,34)}px)) scale(.3)`}],
      {duration:azar(700,1200),easing:'ease-out',fill:'forwards'}).onfinish=()=>c.remove()};
  const trineo=()=>{const t=document.createElement('div');t.className='trineo';t.title='¡Tocame!';t.innerHTML=TRINEO;
    const der=Math.random()<.5,chico=innerWidth<=800,w=chico?200:300,alto=Math.round(w*.436),H=innerHeight;
    if(!der)t.classList.add('izq');                                  // la imagen mira a la derecha: si va para la izquierda, se da vuelta
    const x0=der?-w:innerWidth,x1=der?innerWidth:-w,y0=azar(50,H-alto-10),y1=azar(50,H-alto-10),pasos=6,kf=[];
    for(let i=0;i<=pasos;i++){const f=i/pasos,y=y0+(y1-y0)*f+(i&&i<pasos?azar(-70,70):0);
      kf.push({transform:`translate(${x0+(x1-x0)*f}px,${Math.max(40,Math.min(H-alto,y))}px)`})}
    const bolsa=()=>{const r=t.getBoundingClientRect();return[der?r.left+r.width*.15:r.right-r.width*.15,r.top+r.height*.2]};
    t.addEventListener('pointerdown',e=>{e.preventDefault();regalos(...bolsa())});
    document.body.appendChild(t);
    const estela=setInterval(()=>{const r=t.getBoundingClientRect();chispa(der?r.left+r.width*.06:r.right-r.width*.06,r.top+r.height*azar(.6,.9))},70);
    t.animate(kf,{duration:azar(10000,15000),easing:'linear',fill:'forwards'}).onfinish=()=>{clearInterval(estela);t.remove()}};
  // estrellas fugaces, alternando entre las ocho; caen en diagonal para cualquier lado y se apagan cerca del borde
  const ESTRELLAS=[['img/estrella0.webp',42],['img/estrella1.webp',34],['img/estrella2.webp',52],['img/estrella3.webp',56],['img/estrella4.webp',27],['img/estrella5.webp',29],['img/estrella6.webp',29],['img/estrella7.webp',26]];   // imagen y dónde está la cabeza (px desde arriba y desde la izquierda)
  let ultima=-1;
  const estrella=()=>{let i;do i=Math.floor(Math.random()*ESTRELLAS.length);while(i===ultima);ultima=i;
    const[src,c]=ESTRELLAS[i],s=Math.random()<.5?1:-1,k=azar(.75,1.15)*(innerWidth<=800?.65:1);
    const W=innerWidth,H=innerHeight,cx=Math.cos(.471),sy=Math.sin(.471);   // 27°: cae en diagonal
    let x,y,D,n=0;const min=Math.min(520,W*.8,H*1.6);do{x=s>0?azar(W*.45,W*1.02):azar(-W*.02,W*.55);y=azar(10,H*.45);   // distancia hasta casi el borde de la pantalla
      D=Math.min(s>0?x/cx:(W-x)/cx,(H-y)/sy)*.94}while(D<min&&++n<30);
    const e=document.createElement('div');e.className='lluvia';e.setAttribute('aria-hidden','true');e.innerHTML=`<img src="${src}" alt="">`;
    e.style.left=x-c+'px';e.style.top=y-c+'px';e.style.transformOrigin=`${c}px ${c}px`;document.body.appendChild(e);
    const tr=t=>`scaleX(${s}) rotate(-27deg) scale(${k}) translateX(${-t/k}px)`;
    e.animate([{opacity:0,transform:tr(0)},{opacity:1,offset:.06},{opacity:1,offset:.82},{opacity:0,transform:tr(D)}],
      {duration:D/azar(420,650)*1000,easing:'linear',fill:'forwards'}).onfinish=()=>e.remove()};
  // a veces sale una sola; a veces dos o tres casi juntas, que se cruzan en el mismo sentido o en el contrario
  const fugaces=()=>{const r=Math.random(),n=r<.45?1:r<.8?2:3;for(let j=0;j<n;j++)setTimeout(estrella,j?azar(200,1400)*j:0)};
  // cada uno con su propio horario: Papá Noel cada 25 a 50 s, estrellas cada 12 a 30 s
  const activo=()=>document.body.classList.contains('navidad')&&!document.hidden&&!matchMedia('(prefers-reduced-motion: reduce)').matches;
  const cadaTanto=(f,a,b)=>{const t=()=>{setTimeout(t,azar(a,b));if(activo())f()};setTimeout(t,azar(a,b))};
  setTimeout(()=>{if(activo())trineo()},4000);setTimeout(()=>{if(activo())fugaces()},9000);
  cadaTanto(trineo,25000,50000);cadaTanto(fugaces,12000,30000);
  // Arbolito de ADA en la esquina de abajo a la derecha, con las luces que se prenden y se apagan
  const LUCES=[[52.51,15.9],[57.25,21.24],[40.98,25.29],[44.08,27.32],[53.99,31.38],[63.61,31.16],[64.05,46.32],[42.9,46.64],[69.53,46.64],[55.77,48.13],[26.78,52.19],[41.72,54.22],[66.27,56.24],[35.65,63.29],[22.93,66.92],[72.49,67.13],[79.14,67.24],[84.47,75.35],[32.84,76.41],[66.86,76.52],[15.68,77.48],[82.1,78.76],[24.7,80.36],[75.3,80.36],[20.86,86.87],[75.3,88.58],[25.0,88.69]];
  const esq=document.createElement('div');esq.className='esquina';esq.setAttribute('aria-hidden','true');
  esq.innerHTML='<div class="arbol-ada"><img src="img/arbol-ada.webp" alt=""><i class="halo"></i>'
    +LUCES.map(([x,y])=>`<i class="luz" style="left:${x}%;top:${y}%;animation-duration:${(1.2+Math.random()*1.8).toFixed(2)}s;animation-delay:${(-Math.random()*3).toFixed(2)}s"></i>`).join('')+'</div>';
  document.body.appendChild(esq);
  // Pesebre en la esquina de abajo a la izquierda, desde el 25 de diciembre: la estrella brilla y el ángel aletea
  if ((mes === 11 && dia >= 25) || mes === 0 || location.search.includes('pesebre')) {
    const p = document.createElement('div'); p.className = 'esquina izq'; p.setAttribute('aria-hidden', 'true');
    p.innerHTML = '<div class="pesebre-caja"><div class="pesebre"><img src="img/pesebre.webp" alt="">'
      + '<img class="ala izq" src="img/pesebre-ala-izq.webp" alt=""><img class="ala der" src="img/pesebre-ala-der.webp" alt=""></div>'
      + '<i class="brillo"></i><i class="rayos"></i></div>';
    document.body.appendChild(p);
  }
  aplicar(!leer());
}
