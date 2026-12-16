/* Esnabız — premium görünüm katmanı (animasyon, ışık, kutlama) + kişiselleştirme paneli.
   Yalnız görünüm tercihleri cihazda tutulur (localStorage "esnabiz-fx"); kullanıcı verisi tutulmaz. */
(function(){
  'use strict';
  var KEY='esnabiz-fx';
  var THEMES={
    zumrut:{ad:'Zümrüt',a:'#0E6B5C',i:'#0A4038',g1:'#2BD4A4',g2:'#7CF0C8'},
    gece:{ad:'Gece mavisi',a:'#1F4FD1',i:'#16357F',g1:'#4F8BFF',g2:'#9CC2FF'},
    mor:{ad:'Ametist',a:'#6D3FD0',i:'#4A2896',g1:'#A77BFF',g2:'#D9C2FF'},
    bakir:{ad:'Bakır',a:'#B4541E',i:'#7A3412',g1:'#FF9A52',g2:'#FFD0A3'},
    lacivert:{ad:'Lacivert & altın',a:'#14305E',i:'#0C1E3D',g1:'#E8B84A',g2:'#F7DC8E'}
  };
  var reduce=window.matchMedia&&matchMedia('(prefers-reduced-motion: reduce)').matches;
  var DEF={seviye:reduce?'sade':'premium',tema:'zumrut',isik:!reduce,kutlama:!reduce,sayac:!reduce};
  function load(){try{var o=JSON.parse(localStorage.getItem(KEY)||'{}');for(var k in DEF)if(!(k in o))o[k]=DEF[k];return o}catch(e){return Object.assign({},DEF)}}
  function save(){try{localStorage.setItem(KEY,JSON.stringify(P))}catch(e){}}
  var P=load();

  /* ---------- stil ---------- */
  var css=`
  body.fx-on{--fxg1:#2BD4A4;--fxg2:#7CF0C8}
  .fx-amb{position:fixed;inset:0;pointer-events:none;z-index:0;overflow:hidden}
  .fx-amb i{position:absolute;width:46vmax;height:46vmax;border-radius:50%;filter:blur(70px);opacity:.16;mix-blend-mode:multiply}
  .fx-amb i:nth-child(1){background:var(--fxg1);left:-10vmax;top:-14vmax;animation:fxDrift1 26s ease-in-out infinite alternate}
  .fx-amb i:nth-child(2){background:var(--fxg2);right:-14vmax;bottom:-18vmax;animation:fxDrift2 32s ease-in-out infinite alternate}
  .fx-amb i:nth-child(3){background:var(--accent);left:40%;top:35%;width:30vmax;height:30vmax;opacity:.07;animation:fxDrift1 40s ease-in-out infinite alternate-reverse}
  @keyframes fxDrift1{to{transform:translate(14vmax,10vmax) scale(1.15)}}
  @keyframes fxDrift2{to{transform:translate(-12vmax,-8vmax) scale(1.2)}}
  body.fx-on main{position:relative;z-index:1}
  /* giriş animasyonu */
  body.fx-on .fx-r{opacity:0;transform:translateY(14px) scale(.985);transition:opacity .55s cubic-bezier(.2,.7,.2,1),transform .55s cubic-bezier(.2,.7,.2,1)}
  body.fx-on .fx-r.fx-in{opacity:1;transform:none}
  /* kartlar: yükselme + imleç ışığı */
  body.fx-on .card,body.fx-on .tile{transition:transform .25s ease,box-shadow .25s ease,border-color .25s ease}
  body.fx-on .card:hover,body.fx-on .tile:hover{transform:translateY(-3px);box-shadow:0 14px 34px -14px color-mix(in srgb,var(--accent) 55%,transparent);border-color:color-mix(in srgb,var(--accent) 35%,var(--line))}
  body.fx-light .card,body.fx-light .tile,body.fx-light .blc-drop,body.fx-light .empty{position:relative;overflow:hidden}
  body.fx-light .card::after,body.fx-light .tile::after,body.fx-light .blc-drop::after{content:"";position:absolute;inset:0;pointer-events:none;opacity:0;transition:opacity .3s;background:radial-gradient(420px circle at var(--mx,50%) var(--my,50%),color-mix(in srgb,var(--fxg1) 22%,transparent),transparent 60%)}
  body.fx-light .card:hover::after,body.fx-light .tile:hover::after,body.fx-light .blc-drop:hover::after{opacity:1}
  /* birincil buton: ışık süpürmesi + dalga */
  body.fx-on .btn.primary{position:relative;overflow:hidden;background:linear-gradient(135deg,var(--accent),color-mix(in srgb,var(--accent) 70%,var(--fxg1)));box-shadow:0 6px 18px -8px var(--accent);transition:transform .15s,box-shadow .25s}
  body.fx-on .btn.primary:hover{transform:translateY(-1px);box-shadow:0 10px 26px -8px var(--accent)}
  body.fx-on .btn.primary:active{transform:scale(.98)}
  body.fx-light .btn.primary::before{content:"";position:absolute;top:0;left:-60%;width:40%;height:100%;background:linear-gradient(100deg,transparent,rgba(255,255,255,.55),transparent);transform:skewX(-20deg);animation:fxShine 3.6s ease-in-out infinite}
  @keyframes fxShine{0%,60%{left:-60%}100%{left:130%}}
  .fx-rip{position:absolute;border-radius:50%;background:rgba(255,255,255,.45);transform:scale(0);animation:fxRip .6s ease-out forwards;pointer-events:none}
  @keyframes fxRip{to{transform:scale(4);opacity:0}}
  body.fx-on .addbtn:not(.ghost){background:linear-gradient(135deg,var(--accent),color-mix(in srgb,var(--accent) 65%,var(--fxg1)))}
  /* başlık parıltısı */
  body.fx-light .head h1{background:linear-gradient(90deg,var(--ink) 0%,var(--ink) 40%,var(--accent) 50%,var(--ink) 60%,var(--ink) 100%);background-size:250% 100%;-webkit-background-clip:text;background-clip:text;color:transparent;animation:fxTitle 6s ease-in-out infinite}
  @keyframes fxTitle{0%,100%{background-position:100% 0}50%{background-position:0 0}}
  /* menü: aktif öğe ışığı */
  body.fx-on nav a{transition:background .2s,transform .2s}
  body.fx-on nav a:hover{transform:translateX(3px)}
  body.fx-light nav a[aria-current="page"]{box-shadow:0 0 0 1px rgba(255,255,255,.12) inset,0 6px 22px -6px var(--fxg1)}
  /* dosya bırakma alanı: dönen ışık kenarı */
  body.fx-light .blc-drop{border-color:transparent!important;background:linear-gradient(var(--card),var(--card)) padding-box,conic-gradient(from var(--fxa,0deg),var(--accent),var(--fxg1),var(--fxg2),var(--accent)) border-box!important;animation:fxSpin 6s linear infinite}
  @property --fxa{syntax:'<angle>';inherits:false;initial-value:0deg}
  @keyframes fxSpin{to{--fxa:360deg}}
  body.fx-on .blc-drop.drag,body.fx-on .blc-drop.over{transform:scale(1.01);box-shadow:0 0 0 6px color-mix(in srgb,var(--fxg1) 25%,transparent)}
  /* başarı kutusu */
  body.fx-on .fx-ok{animation:fxPop .6s cubic-bezier(.2,1.4,.4,1) both}
  @keyframes fxPop{0%{transform:scale(.94);opacity:0}100%{transform:none;opacity:1}}
  body.fx-light .fx-ok{box-shadow:0 0 0 2px color-mix(in srgb,var(--fxg1) 40%,transparent),0 12px 30px -12px var(--fxg1)}
  /* sade seviye: yalnız yumuşak geçişler */
  body.fx-sade .fx-r{transition-duration:.3s}
  /* ayar butonu ve paneli */
  .fx-fab{position:fixed;right:18px;bottom:18px;z-index:90;width:50px;height:50px;border-radius:50%;border:0;cursor:pointer;color:#fff;font-size:22px;background:linear-gradient(135deg,var(--accent),color-mix(in srgb,var(--accent) 60%,var(--fxg1,#2BD4A4)));box-shadow:0 10px 26px -8px var(--accent);transition:transform .2s}
  .fx-fab:hover{transform:rotate(25deg) scale(1.06)}
  .fx-pan{position:fixed;right:18px;bottom:78px;z-index:91;width:300px;max-width:calc(100vw - 36px);background:var(--card);color:var(--ink);border:1px solid var(--line);border-radius:16px;padding:16px;box-shadow:0 24px 60px -20px rgba(0,0,0,.35);font-size:14px;opacity:0;transform:translateY(10px) scale(.98);pointer-events:none;transition:opacity .2s,transform .2s}
  .fx-pan.open{opacity:1;transform:none;pointer-events:auto}
  .fx-pan h3{margin:0 0 4px;font-family:'Space Grotesk',sans-serif;font-size:17px}
  .fx-pan p{margin:0 0 12px;color:var(--muted);font-size:12px}
  .fx-pan label.fx-l{display:block;font-size:12px;font-weight:600;color:var(--muted);margin:12px 0 6px}
  .fx-seg{display:flex;gap:6px}
  .fx-seg button{flex:1;font:inherit;font-size:13px;padding:8px 4px;border-radius:9px;border:1.5px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer;min-height:38px}
  .fx-seg button.on{border-color:var(--accent);background:color-mix(in srgb,var(--accent) 10%,var(--card));color:var(--accent-ink);font-weight:600}
  .fx-sw{display:flex;gap:8px;flex-wrap:wrap}
  .fx-sw button{width:34px;height:34px;border-radius:50%;cursor:pointer;border:3px solid var(--card);box-shadow:0 0 0 1.5px var(--line)}
  .fx-sw button.on{box-shadow:0 0 0 2.5px var(--ink)}
  .fx-tg{display:flex;align-items:center;justify-content:space-between;margin-top:10px;gap:10px}
  .fx-tg input{width:42px;height:24px;accent-color:var(--accent)}
  .fx-cf{position:fixed;inset:0;pointer-events:none;z-index:200}
  @media (prefers-reduced-motion:reduce){.fx-amb i,body.fx-light .btn.primary::before,body.fx-light .blc-drop,body.fx-light .head h1{animation:none!important}}
  `;
  var st=document.createElement('style');st.id='fx-css';st.textContent=css;document.head.appendChild(st);

  /* ---------- uygula ---------- */
  var amb=null;
  function apply(){
    var b=document.body,on=P.seviye!=='kapali',prem=P.seviye==='premium',t=THEMES[P.tema]||THEMES.zumrut,r=document.documentElement.style;
    b.classList.toggle('fx-on',on);b.classList.toggle('fx-sade',P.seviye==='sade');
    b.classList.toggle('fx-light',prem&&P.isik);
    r.setProperty('--accent',t.a);r.setProperty('--accent-ink',t.i);b.style.setProperty('--fxg1',t.g1);b.style.setProperty('--fxg2',t.g2);
    var mt=document.querySelector('meta[name="theme-color"]');if(mt)mt.setAttribute('content',t.a);
    if(prem&&P.isik&&!amb){amb=document.createElement('div');amb.className='fx-amb';amb.innerHTML='<i></i><i></i><i></i>';document.body.prepend(amb)}
    if(!(prem&&P.isik)&&amb){amb.remove();amb=null}
    if(!on)document.querySelectorAll('.fx-r').forEach(function(e){e.classList.add('fx-in')});
  }

  /* ---------- giriş animasyonu (yeni eklenen öğeler dahil) ---------- */
  var SEL='.card,.tile,.tbl,.empty,h2.sh,.blc-warn,.blc-drop,.head';
  var io='IntersectionObserver' in window?new IntersectionObserver(function(es){es.forEach(function(e){if(e.isIntersecting){e.target.classList.add('fx-in');io.unobserve(e.target)}})},{threshold:.06}):null;
  function prep(root){
    if(P.seviye==='kapali')return;
    var els=[];if(root.matches&&root.matches(SEL))els.push(root);if(root.querySelectorAll)els=els.concat([].slice.call(root.querySelectorAll(SEL)));
    els.forEach(function(el,i){if(el.dataset.fxr)return;el.dataset.fxr=1;el.classList.add('fx-r');el.style.transitionDelay=Math.min(i,10)*45+'ms';
      if(io)io.observe(el);else el.classList.add('fx-in');setTimeout(function(){el.style.transitionDelay=''},1200)});
    if(P.sayac)countUp(root);
    if(root.querySelectorAll)[].slice.call(root.querySelectorAll('.blc-warn')).concat(root.classList&&root.classList.contains('blc-warn')?[root]:[]).forEach(function(w){
      if(!w.dataset.fxok&&/✅/.test(w.textContent)){w.dataset.fxok=1;w.classList.add('fx-ok');if(P.kutlama&&P.seviye==='premium')confetti(w)}});
  }

  /* ---------- sayaç: kutucuk rakamları sıfırdan akar ---------- */
  function countUp(root){
    var bs=root.querySelectorAll?root.querySelectorAll('.tile b'):[];
    [].forEach.call(bs,function(b){if(b.dataset.fxc)return;b.dataset.fxc=1;var m=b.textContent.trim().match(/^([+-]?)([\d.]*\d)(,(\d+))?(.*)$/);if(!m)return;
      var dec=m[4]?m[4].length:0,target=parseFloat((m[2].replace(/\./g,''))+(m[4]?'.'+m[4]:''))*(m[1]==='-'?-1:1),suf=m[5],t0=performance.now(),d=Math.min(1400,500+Math.log10(Math.abs(target)+1)*110);
      if(!isFinite(target)||target===0)return;
      function f(n){return n.toLocaleString('tr-TR',{minimumFractionDigits:dec,maximumFractionDigits:dec})+suf}
      (function step(now){var p=Math.min(1,(now-t0)/d),e=1-Math.pow(1-p,3);b.textContent=f(target*e);if(p<1)requestAnimationFrame(step);else b.textContent=f(target)})(t0)});
  }

  /* ---------- kutlama ---------- */
  function confetti(anchor){
    var c=document.createElement('canvas');c.className='fx-cf';c.width=innerWidth*devicePixelRatio;c.height=innerHeight*devicePixelRatio;document.body.appendChild(c);
    var x=c.getContext('2d'),R=devicePixelRatio,t=THEMES[P.tema]||THEMES.zumrut,cols=[t.a,t.g1,t.g2,'#FDBA74','#FFFFFF'];
    var r=anchor&&anchor.getBoundingClientRect?anchor.getBoundingClientRect():{left:innerWidth/2,top:innerHeight/2,width:0,height:0};
    var ox=(r.left+r.width/2)*R,oy=(r.top+Math.min(r.height,60)/2)*R,ps=[];
    for(var i=0;i<140;i++){var a=Math.random()*Math.PI*2,s=(4+Math.random()*9)*R;ps.push({x:ox,y:oy,vx:Math.cos(a)*s,vy:Math.sin(a)*s-6*R,w:(5+Math.random()*6)*R,h:(3+Math.random()*4)*R,r:Math.random()*6,vr:(Math.random()-.5)*.4,c:cols[i%cols.length]})}
    var t0=performance.now();
    (function fr(now){var k=(now-t0)/1700;x.clearRect(0,0,c.width,c.height);
      ps.forEach(function(p){p.vy+=.32*R;p.vx*=.985;p.x+=p.vx;p.y+=p.vy;p.r+=p.vr;x.save();x.globalAlpha=Math.max(0,1-k);x.translate(p.x,p.y);x.rotate(p.r);x.fillStyle=p.c;x.fillRect(-p.w/2,-p.h/2,p.w,p.h);x.restore()});
      if(k<1)requestAnimationFrame(fr);else c.remove()})(t0);
  }

  /* ---------- imleç ışığı + dalga ---------- */
  document.addEventListener('pointermove',function(e){if(!document.body.classList.contains('fx-light'))return;var el=e.target.closest&&e.target.closest('.card,.tile,.blc-drop');if(!el)return;var r=el.getBoundingClientRect();el.style.setProperty('--mx',(e.clientX-r.left)+'px');el.style.setProperty('--my',(e.clientY-r.top)+'px')},{passive:true});
  document.addEventListener('click',function(e){
    var b=e.target.closest&&e.target.closest('.btn.primary');if(!b||P.seviye==='kapali')return;
    var r=b.getBoundingClientRect(),s=Math.max(r.width,r.height),sp=document.createElement('span');sp.className='fx-rip';sp.style.width=sp.style.height=s+'px';sp.style.left=(e.clientX-r.left-s/2)+'px';sp.style.top=(e.clientY-r.top-s/2)+'px';b.appendChild(sp);setTimeout(function(){sp.remove()},650);
    if(P.kutlama&&P.seviye==='premium'&&/indir|⬇/i.test(b.textContent))setTimeout(function(){confetti(b)},120);
  },true);

  /* ---------- kişiselleştirme paneli ---------- */
  function panel(){
    var fab=document.createElement('button');fab.className='fx-fab';fab.type='button';fab.setAttribute('aria-label','Görünümü kişiselleştir');fab.textContent='✨';
    var pan=document.createElement('div');pan.className='fx-pan';pan.setAttribute('role','dialog');pan.setAttribute('aria-label','Görünüm ayarları');
    function seg(k,opts){return '<div class="fx-seg" data-k="'+k+'">'+opts.map(function(o){return '<button type="button" data-v="'+o[0]+'"'+(P[k]===o[0]?' class="on"':'')+'>'+o[1]+'</button>'}).join('')+'</div>'}
    function tg(k,l){return '<div class="fx-tg"><span>'+l+'</span><input type="checkbox" data-k="'+k+'"'+(P[k]?' checked':'')+'></div>'}
    function draw(){
      pan.innerHTML='<h3>Görünüm</h3><p>Tercihlerin yalnız bu cihazda saklanır.</p>'+
        '<label class="fx-l">Animasyon</label>'+seg('seviye',[['premium','Premium'],['sade','Sade'],['kapali','Kapalı']])+
        '<label class="fx-l">Tema rengi</label><div class="fx-sw">'+Object.keys(THEMES).map(function(k){var t=THEMES[k];return '<button type="button" data-tema="'+k+'" title="'+t.ad+'" aria-label="'+t.ad+'" style="background:linear-gradient(135deg,'+t.a+','+t.g1+')"'+(P.tema===k?' class="on"':'')+'></button>'}).join('')+'</div>'+
        '<label class="fx-l">Efektler</label>'+tg('isik','Işık efektleri')+tg('kutlama','Başarı kutlaması')+tg('sayac','Sayaç animasyonu');
    }
    draw();
    fab.addEventListener('click',function(){pan.classList.toggle('open')});
    document.addEventListener('click',function(e){if(pan.classList.contains('open')&&document.contains(e.target)&&!pan.contains(e.target)&&e.target!==fab)pan.classList.remove('open')});
    document.addEventListener('keydown',function(e){if(e.key==='Escape')pan.classList.remove('open')});
    pan.addEventListener('click',function(e){
      var s=e.target.closest('.fx-seg button');if(s){P[s.parentNode.getAttribute('data-k')]=s.getAttribute('data-v');save();apply();draw();if(P.seviye==='premium'&&P.kutlama)confetti(fab);return}
      var t=e.target.closest('[data-tema]');if(t){P.tema=t.getAttribute('data-tema');save();apply();draw();if(P.seviye==='premium'&&P.kutlama)confetti(fab)}});
    pan.addEventListener('change',function(e){var k=e.target.getAttribute('data-k');if(k){P[k]=e.target.checked;save();apply()}});
    document.body.appendChild(pan);document.body.appendChild(fab);
  }

  function init(){
    apply();panel();prep(document.body);
    new MutationObserver(function(ms){ms.forEach(function(m){m.addedNodes.forEach(function(n){if(n.nodeType===1&&!n.classList.contains('fx-cf')&&!n.classList.contains('fx-rip'))prep(n)})})}).observe(document.querySelector('main')||document.body,{childList:true,subtree:true});
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init);else init();
  window.EsnabizFX={confetti:confetti,settings:function(){return Object.assign({},P)}};
})();
