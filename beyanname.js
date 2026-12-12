/* Esnabız · Beyanname hazırla
   KDV1, KDV2, damga vergisi, geçici vergi ve kurumlar vergisi için kutu kutu hesap.
   Girilen rakamlar yalnız bu sayfanın belleğinde durur; hiçbir yere gönderilmez, kaydedilmez.
   e-Beyanname'ye doğrudan gönderim yapmaz: çıkan değerler GİB e-Beyanname'deki satırlara girilir. */
(function(){
  'use strict';
  var XLSX_URL='https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  var R=null,TAB='kdv1',ST={};
  var AYLAR=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık'];
  function esc(s){return String(s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})}
  function tl(v){return (v==null||isNaN(v)?0:v).toLocaleString('tr-TR',{minimumFractionDigits:2,maximumFractionDigits:2})+' TL'}
  function num(s){if(s==null)return 0;s=String(s).replace(/\s|TL/gi,'');if(!s)return 0;if(/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)||/,\d+$/.test(s))s=s.replace(/\./g,'').replace(',','.');var n=parseFloat(s);return isNaN(n)?0:n}
  function fmtIn(v){return v?v.toLocaleString('tr-TR',{maximumFractionDigits:2}):''}
  function r2(v){return Math.round(v*100)/100}
  function lib(){return new Promise(function(ok,no){if(window.XLSX)return ok();var s=document.createElement('script');s.src=XLSX_URL;s.onload=ok;s.onerror=function(){no(new Error('Kütüphane yüklenemedi.'))};document.head.appendChild(s)})}
  function d2(n){return (n<10?'0':'')+n}

  /* ---------- son tarihler ---------- */
  function sonTarihAylik(y,m,gun){var ny=m===12?y+1:y,nm=m===12?1:m+1;return d2(gun)+'.'+d2(nm)+'.'+ny}
  function sonTarihGecici(y,q){var m=q*3+2,yy=y;if(m>12){m-=12;yy++}return '17.'+d2(m)+'.'+yy}

  /* ---------- varsayılan durum ---------- */
  function today(){var d=new Date();var m=d.getMonth();return {y:m===0?d.getFullYear()-1:d.getFullYear(),m:m===0?12:m}} // varsayılan: geçen ay
  function init(){
    var t=today(),q=Math.max(1,Math.ceil(t.m/3)-0);
    ST.kdv1={y:t.y,m:t.m,satis:{1:0,10:0,20:0},tev:[],devreden:0,indirilecek:0,sorumlu:0,diger:0};
    ST.kdv2={y:t.y,m:t.m,rows:[{i:0,matrah:0,kdv:20}]};
    ST.damga={y:t.y,m:t.m,rows:[{k:0,tutar:0,adet:1}]};
    ST.gecici={y:t.y,q:Math.min(4,Math.max(1,Math.ceil(t.m/3))),tur:'kurum',kar:0,kkeg:0,istisna:0,zarar:0,onceki:0,stopaj:0,asgariMatrah:0};
    ST.kv={y:t.y-1,kar:0,kkeg:0,istisna:0,zarar:0,indirim:0,oran:0,asgariMatrah:0,gecici:0,stopaj:0};
  }

  /* ---------- hesaplar ---------- */
  function calcKDV1(s){
    var rows=[],hes=0;
    R.kdv_oranlari.forEach(function(o){var m=s.satis[o]||0;if(m){var k=m*o/100;hes+=k;rows.push(['Teslim ve hizmetler %'+o+' · matrah '+tl(m),k])}});
    var tevHes=0,tevKes=0;
    s.tev.forEach(function(t){var T=R.tevkifat[t.i];if(!T||!t.matrah)return;var k=t.matrah*t.kdv/100,kes=k*T.oran/10;tevHes+=k;tevKes+=kes;rows.push(['Kısmi tevkifatlı satış · '+T.ad+' ('+T.oran+'/10) · matrah '+tl(t.matrah),k])});
    var hesTop=hes+tevHes,beyan=hesTop-tevKes,ind=s.devreden+s.indirilecek+s.sorumlu+s.diger,od=Math.max(0,beyan-ind),dev=Math.max(0,ind-beyan);
    return {rows:rows.concat([
      ['Hesaplanan KDV toplamı',hesTop],
      ['(−) Alıcı tarafından tevkif edilen KDV',tevKes],
      ['Beyan edilen KDV',beyan],
      ['Önceki dönemden devreden KDV',s.devreden],
      ['Bu döneme ait indirilecek KDV (alışlar, ithalat)',s.indirilecek],
      ['Sorumlu sıfatıyla beyan edilip ödenen KDV (KDV2)',s.sorumlu],
      ['Diğer indirimler',s.diger],
      ['İndirimler toplamı',ind]]),
      main:[['Ödenecek KDV',od],['Sonraki döneme devreden KDV',dev]].concat(tevKes?[['Alıcının tevkif ettiği KDV (iade/mahsup şartlarını kontrol et)',tevKes]]:[]),
      due:sonTarihAylik(s.y,s.m,28),title:'KDV1 · '+AYLAR[s.m-1]+' '+s.y};
  }
  function calcKDV2(s){
    var rows=[],top=0,warn=[];
    s.rows.forEach(function(r){var T=R.tevkifat[r.i];if(!T||!r.matrah)return;var k=r.matrah*r.kdv/100,tv=k*T.oran/10;top+=tv;
      rows.push([T.ad+' · matrah '+tl(r.matrah)+' · KDV %'+r.kdv+' · '+T.oran+'/10',tv]);
      if(!T.tam&&r.matrah+k<=R.tevkifat_siniri_kdv_dahil)warn.push(T.ad+': KDV dahil tutar '+tl(r.matrah+k)+'; '+tl(R.tevkifat_siniri_kdv_dahil)+' sınırını aşmıyorsa kısmi tevkifat yapılmaz.')});
    return {rows:rows,main:[['Sorumlu sıfatıyla ödenecek KDV (KDV2)',top]],warn:warn,due:sonTarihAylik(s.y,s.m,28),title:'KDV2 · '+AYLAR[s.m-1]+' '+s.y,note:'Aynı tutar, ödendiği dönemin KDV1 beyannamesinde indirim olarak yer alır.'};
  }
  function calcDamga(s){
    var D=R.damga,rows=[],top=0,warn=[];
    s.rows.forEach(function(r){var K=D.kagitlar[r.k];if(!K)return;var adet=Math.max(1,r.adet||1),v;
      if(K.tip==='maktu'){v=K.tutar*adet;rows.push([K.ad+' × '+adet+' adet',v])}
      else{if(!r.tutar)return;var b=r.tutar*K.binde/1000;if(b>D.azami){warn.push(K.ad+': azami tutar '+tl(D.azami)+' uygulandı.');b=D.azami}v=b*adet;rows.push([K.ad+' · '+tl(r.tutar)+' × binde '+K.binde.toLocaleString('tr-TR')+(adet>1?' × '+adet+' nüsha':''),v])}
      top+=v});
    return {rows:rows,main:[['Ödenecek damga vergisi',top]],warn:warn,due:sonTarihAylik(s.y,s.m,26),title:'Damga vergisi · '+AYLAR[s.m-1]+' '+s.y,note:'Ücret ve maaş damga vergisi muhtasar ve prim hizmet beyannamesinde beyan edilir; burada yalnız tutarı hesaplanır.'};
  }
  function calcGecici(s){
    var oran=s.tur==='kurum'?R.gecici.kurum:R.gecici.gelir,matrah=Math.max(0,s.kar+s.kkeg-s.istisna-s.zarar),hes=matrah*oran/100,rows=[],asg=0;
    rows.push(['Ticari kâr (kümülatif, dönem başından)',s.kar],['(+) Kanunen kabul edilmeyen giderler',s.kkeg],['(−) İstisna ve indirimler',s.istisna],['(−) Geçmiş yıl zararları',s.zarar],['Geçici vergi matrahı',matrah],['Hesaplanan geçici vergi (%'+oran+')',hes]);
    if(s.tur==='kurum'&&s.asgariMatrah){asg=s.asgariMatrah*R.gecici.asgari/100;rows.push(['Yurt içi asgari kurum geçici vergisi (%'+R.gecici.asgari+' × '+tl(s.asgariMatrah)+')',asg])}
    var esas=Math.max(hes,asg),od=Math.max(0,esas-s.onceki-s.stopaj);
    rows.push(['Verginin hesaplanmasına esas tutar (büyük olan)',esas],['(−) Önceki dönemlerde hesaplanan geçici vergi',s.onceki],['(−) Mahsup edilecek stopaj',s.stopaj]);
    return {rows:rows,main:[['Ödenecek geçici vergi',od]],warn:asg>hes?['Asgari kurum geçici vergisi normal hesaplanandan yüksek; ödeme asgari vergi üzerinden.']:[],due:sonTarihGecici(s.y,s.q),title:(s.tur==='kurum'?'Kurum':'Gelir')+' geçici vergi · '+s.y+'/'+s.q+'. dönem',note:'Geçici vergi kümülatiftir: dönem başından itibaren toplam kâr girilir, önceki dönemlerde hesaplanan geçici vergi düşülür.'};
  }
  function calcKV(s){
    var O=R.kurumlar.oranlar[s.oran]||R.kurumlar.oranlar[0],matrah=Math.max(0,s.kar+s.kkeg-s.istisna-s.zarar-s.indirim),hes=matrah*O.oran/100,asg=s.asgariMatrah?s.asgariMatrah*R.kurumlar.asgari/100:0,esas=Math.max(hes,asg),net=esas-s.gecici-s.stopaj;
    var rows=[['Ticari bilanço kârı',s.kar],['(+) Kanunen kabul edilmeyen giderler',s.kkeg],['(−) İstisnalar',s.istisna],['(−) Geçmiş yıl zararları',s.zarar],['(−) İndirimler (Ar-Ge, bağış vb.)',s.indirim],['Kurumlar vergisi matrahı',matrah],['Hesaplanan kurumlar vergisi (%'+O.oran+' · '+O.ad+')',hes]];
    if(asg)rows.push(['Yurt içi asgari kurumlar vergisi (%'+R.kurumlar.asgari+' × '+tl(s.asgariMatrah)+')',asg]);
    rows.push(['Nihai hesaplanan kurumlar vergisi (büyük olan)',esas],['(−) Ödenen geçici vergiler',s.gecici],['(−) Mahsup edilecek stopajlar',s.stopaj]);
    return {rows:rows,main:net>=0?[['Ödenecek kurumlar vergisi',net]]:[['İade / mahsup edilecek tutar',-net]],warn:asg>hes?['Asgari kurumlar vergisi normal hesaplanandan yüksek; vergi asgari tutar üzerinden.']:[],due:'30.04.'+(s.y+1),title:'Kurumlar vergisi · '+s.y+' hesap dönemi',note:'Vergiye uyumlu mükellef %5 indirimi bu hesaba dahil değildir; yararlanıyorsan GİB rehberindeki şartları ve üst sınırı kontrol et.'};
  }
  var CALC={kdv1:calcKDV1,kdv2:calcKDV2,damga:calcDamga,gecici:calcGecici,kv:calcKV};

  /* ---------- form parçaları ---------- */
  function inp(path,v,label){return '<label>'+esc(label)+'<input class="by-in" data-p="'+path+'" inputmode="decimal" value="'+fmtIn(v)+'" placeholder="0"></label>'}
  function sel(path,v,opts,label){return '<label>'+esc(label)+'<select class="by-in" data-p="'+path+'">'+opts.map(function(o){return '<option value="'+o[0]+'"'+(String(o[0])===String(v)?' selected':'')+'>'+esc(o[1])+'</option>'}).join('')+'</select></label>'}
  function yearOpts(){var y=new Date().getFullYear(),a=[];for(var i=y-2;i<=y+1;i++)a.push([i,i+'']);return a}
  function monthOpts(){return AYLAR.map(function(a,i){return [i+1,a]})}
  function tevOpts(onlyPart){return R.tevkifat.map(function(t,i){return [i,t.ad+' · '+t.oran+'/10']}).filter(function(o,i){return !onlyPart||!R.tevkifat[i].tam})}
  function kdvOpts(){return R.kdv_oranlari.map(function(o){return [o,'%'+o]})}
  function box(title,body){return '<div class="about by-box"><h2 class="sh" style="margin-top:0">'+esc(title)+'</h2><div class="ad-grid">'+body+'</div></div>'}

  function form(){
    var s=ST[TAB],h='';
    if(TAB==='kdv1'){
      h+=box('Dönem',sel('y',s.y,yearOpts(),'Yıl')+sel('m',s.m,monthOpts(),'Ay'));
      h+=box('Satışlar (KDV hariç matrah)',R.kdv_oranlari.map(function(o){return inp('satis.'+o,s.satis[o],'%'+o+' KDV\'li teslim ve hizmetler (TL)')}).join(''));
      h+='<div class="about by-box"><h2 class="sh" style="margin-top:0">Kısmi tevkifatlı satışlar</h2>'+s.tev.map(function(t,i){return '<div class="ad-grid by-row">'+sel('tev.'+i+'.i',t.i,tevOpts(true),'İşlem')+inp('tev.'+i+'.matrah',t.matrah,'Matrah (TL)')+sel('tev.'+i+'.kdv',t.kdv,kdvOpts(),'KDV oranı')+'<button type="button" class="btn ghost by-del" data-del="tev.'+i+'">Satırı sil</button></div>'}).join('')+'<button type="button" class="btn ghost" data-add="tev">+ Tevkifatlı satış ekle</button></div>';
      h+=box('İndirimler',inp('devreden',s.devreden,'Önceki dönemden devreden KDV (TL)')+inp('indirilecek',s.indirilecek,'Bu döneme ait indirilecek KDV (TL)')+inp('sorumlu',s.sorumlu,'Sorumlu sıfatıyla ödenen KDV · KDV2 (TL)')+inp('diger',s.diger,'Diğer indirimler (TL)'));
    }else if(TAB==='kdv2'){
      h+=box('Dönem',sel('y',s.y,yearOpts(),'Yıl')+sel('m',s.m,monthOpts(),'Ay'));
      h+='<div class="about by-box"><h2 class="sh" style="margin-top:0">Tevkifat uyguladığın alışlar</h2>'+s.rows.map(function(r,i){return '<div class="ad-grid by-row">'+sel('rows.'+i+'.i',r.i,tevOpts(false),'İşlem türü')+inp('rows.'+i+'.matrah',r.matrah,'Matrah, KDV hariç (TL)')+sel('rows.'+i+'.kdv',r.kdv,kdvOpts(),'KDV oranı')+'<button type="button" class="btn ghost by-del" data-del="rows.'+i+'">Satırı sil</button></div>'}).join('')+'<button type="button" class="btn ghost" data-add="rows">+ Alış ekle</button></div>';
    }else if(TAB==='damga'){
      h+=box('Dönem',sel('y',s.y,yearOpts(),'Yıl')+sel('m',s.m,monthOpts(),'Ay'));
      h+='<div class="about by-box"><h2 class="sh" style="margin-top:0">Kâğıtlar</h2>'+s.rows.map(function(r,i){var K=R.damga.kagitlar[r.k]||{};return '<div class="ad-grid by-row">'+sel('rows.'+i+'.k',r.k,R.damga.kagitlar.map(function(k,j){return [j,k.ad+(k.tip==='maktu'?' · '+tl(k.tutar):' · binde '+k.binde.toLocaleString('tr-TR'))]}),'Kâğıt türü')+(K.tip==='maktu'?'':inp('rows.'+i+'.tutar',r.tutar,'Kâğıttaki tutar (TL)'))+inp('rows.'+i+'.adet',r.adet,K.tip==='maktu'?'Adet':'Nüsha sayısı (adet)')+'<button type="button" class="btn ghost by-del" data-del="rows.'+i+'">Satırı sil</button></div>'}).join('')+'<button type="button" class="btn ghost" data-add="rows">+ Kâğıt ekle</button></div>';
    }else if(TAB==='gecici'){
      h+=box('Dönem ve mükellef',sel('y',s.y,yearOpts(),'Yıl')+sel('q',s.q,[[1,'1. dönem (Oca–Mar)'],[2,'2. dönem (Oca–Haz)'],[3,'3. dönem (Oca–Eyl)'],[4,'4. dönem (Oca–Ara)']],'Dönem')+sel('tur',s.tur,[['kurum','Kurum (Ltd., A.Ş.) · %'+R.gecici.kurum],['gelir','Gelir vergisi (şahıs işletmesi) · %'+R.gecici.gelir]],'Mükellef türü'));
      h+=box('Kümülatif kazanç',inp('kar',s.kar,'Ticari kâr, dönem başından (TL)')+inp('kkeg',s.kkeg,'Kanunen kabul edilmeyen giderler (TL)')+inp('istisna',s.istisna,'İstisna ve indirimler (TL)')+inp('zarar',s.zarar,'Geçmiş yıl zararları (TL)')+(s.tur==='kurum'?inp('asgariMatrah',s.asgariMatrah,'Asgari vergi matrahı (TL, boş = hesaplanmaz)'):''));
      h+=box('Mahsuplar',inp('onceki',s.onceki,'Önceki dönemlerde hesaplanan geçici vergi (TL)')+inp('stopaj',s.stopaj,'Mahsup edilecek stopaj (TL)'));
    }else{
      h+=box('Hesap dönemi',sel('y',s.y,yearOpts(),'Yıl')+sel('oran',s.oran,R.kurumlar.oranlar.map(function(o,i){return [i,o.ad+' · %'+o.oran]}),'Oran'));
      h+=box('Matrah',inp('kar',s.kar,'Ticari bilanço kârı (TL)')+inp('kkeg',s.kkeg,'Kanunen kabul edilmeyen giderler (TL)')+inp('istisna',s.istisna,'İstisnalar (TL)')+inp('zarar',s.zarar,'Geçmiş yıl zararları (TL)')+inp('indirim',s.indirim,'İndirimler (TL)')+inp('asgariMatrah',s.asgariMatrah,'Asgari kurumlar vergisi matrahı (TL, boş = hesaplanmaz)'));
      h+=box('Mahsuplar',inp('gecici',s.gecici,'Yıl içinde ödenen geçici vergiler (TL)')+inp('stopaj',s.stopaj,'Mahsup edilecek stopajlar (TL)'));
    }
    return h;
  }
  function result(){
    var c=CALC[TAB](ST[TAB]);
    var h='<div class="tiles">'+c.main.map(function(m){return '<div class="tile"><span>'+esc(m[0])+'</span><b>'+tl(m[1])+'</b></div>'}).join('')+'<div class="tile"><span>Son beyan ve ödeme günü</span><b>'+c.due+'</b></div></div>';
    if(c.warn&&c.warn.length)h+='<div class="blc-warn">'+c.warn.map(function(w){return '<p>⚠️ '+esc(w)+'</p>'}).join('')+'</div>';
    h+='<div class="blc-actions"><button type="button" class="btn primary" id="byX">⬇ Beyanname özetini indir (.xlsx)</button><button type="button" class="btn ghost" id="byT">⬇ Metin olarak indir (.txt)</button>'+(TAB==='kdv2'?'<button type="button" class="btn ghost" id="byToK1">KDV1\'e indirim olarak aktar</button>':'')+'</div>';
    h+='<div class="tbl"><table><thead><tr><th>Satır</th><th>Tutar</th></tr></thead><tbody>'+c.rows.concat(c.main).map(function(r){return '<tr><td>'+esc(r[0])+'</td><td>'+tl(r[1])+'</td></tr>'}).join('')+'</tbody></table></div>';
    h+='<p class="src">'+(c.note?esc(c.note)+' ':'')+'Hesap otomatiktir; e-Beyanname\'ye girmeden önce mali müşavirinle kontrol et. Girdiğin rakamlar kaydedilmez. Oranlar '+R.updated.split('-').reverse().join('.')+' itibarıyla.</p>';
    return {html:h,c:c};
  }

  /* ---------- çizim ---------- */
  var TABS=[['kdv1','KDV1'],['kdv2','KDV2'],['damga','Damga vergisi'],['gecici','Geçici vergi'],['kv','Kurumlar vergisi']];
  var STYLE='.by-tabs{display:flex;gap:6px;flex-wrap:wrap;margin:0 0 14px}.by-tabs button{font:inherit;font-size:14px;font-weight:600;padding:9px 14px;border-radius:999px;border:1.5px solid #B9C3BE;background:#fff;color:var(--ink);cursor:pointer;min-height:40px}.by-tabs button[aria-pressed="true"]{background:var(--accent);border-color:var(--accent);color:#fff}.by-box{max-width:none;margin:0 0 12px}.by-row{padding:10px 0;border-bottom:1px dashed var(--line);align-items:end}.by-del{min-width:0}';
  function draw(main){
    var r=result();
    main.querySelector('#byForm').innerHTML=form();
    main.querySelector('#byRes').innerHTML=r.html;
    main.querySelectorAll('.by-tabs button').forEach(function(b){b.setAttribute('aria-pressed',b.getAttribute('data-tab')===TAB?'true':'false')});
  }
  function drawRes(main){main.querySelector('#byRes').innerHTML=result().html}
  function setPath(o,p,v){var k=p.split('.'),x=o;for(var i=0;i<k.length-1;i++)x=x[k[i]];var last=k[k.length-1];x[last]=v}

  function download(kind){
    var c=CALC[TAB](ST[TAB]),rows=c.rows.concat(c.main),name='Esnabiz-'+c.title.replace(/[^A-Za-z0-9ÇĞİÖŞÜçğıöşü]+/g,'-').replace(/-+$/,'');
    if(kind==='txt'){
      var L=['ESNABIZ · '+c.title.toLocaleUpperCase('tr-TR'),'Son beyan ve ödeme günü: '+c.due,''].concat(rows.map(function(r){return r[0]+': '+tl(r[1])}));
      if(c.warn&&c.warn.length){L.push('');c.warn.forEach(function(w){L.push('UYARI: '+w)})}
      L.push('',c.note||'','Otomatik hesaptır; e-Beyanname\'ye girmeden önce mali müşavirinle kontrol et.');
      var b=new Blob(['﻿'+L.join('\r\n')],{type:'text/plain;charset=utf-8'}),u=URL.createObjectURL(b),a=document.createElement('a');a.href=u;a.download=name+'.txt';document.body.appendChild(a);a.click();a.remove();setTimeout(function(){URL.revokeObjectURL(u)},1000);return;
    }
    lib().then(function(){var X=window.XLSX,wb=X.utils.book_new();
      var aoa=[[c.title],['Son beyan ve ödeme günü',c.due],[],['Satır','Tutar (TL)']].concat(rows.map(function(r){return [r[0],r2(r[1])]}));
      if(c.warn&&c.warn.length){aoa.push([]);c.warn.forEach(function(w){aoa.push(['Uyarı',w])})}
      aoa.push([],[c.note||''],['Otomatik hesaptır; e-Beyanname\'ye girmeden önce mali müşavirinle kontrol et.']);
      var ws=X.utils.aoa_to_sheet(aoa);ws['!cols']=[{wch:70},{wch:20}];X.utils.book_append_sheet(wb,ws,'Beyanname');X.writeFile(wb,name+'.xlsx')});
  }

  function mount(main,headHtml){
    if(window.Bilanco&&window.Bilanco.ensureStyle)window.Bilanco.ensureStyle();
    if(!document.getElementById('by-style')){var st=document.createElement('style');st.id='by-style';st.textContent=STYLE;document.head.appendChild(st)}
    main.innerHTML=headHtml+'<div class="empty">Oranlar yükleniyor…</div>';
    (R?Promise.resolve(R):fetch('data/ref/beyanname.json',{cache:'no-cache'}).then(function(r){return r.json()})).then(function(j){
      R=j;if(!ST.kdv1)init();
      main.innerHTML=headHtml+'<div class="by-tabs" role="group" aria-label="Beyanname türü">'+TABS.map(function(t){return '<button type="button" data-tab="'+t[0]+'">'+t[1]+'</button>'}).join('')+'</div>'+
        '<p class="blc-priv">🔒 Girdiğin rakamlar yalnız bu sayfada tutulur; gönderilmez, kaydedilmez. Bu araç beyannameyi GİB\'e göndermez: çıkan değerleri e-Beyanname\'deki satırlara girersin.</p>'+
        '<div id="byForm"></div><h2 class="sh">Sonuç</h2><div id="byRes"></div>';
      draw(main);
      main.addEventListener('click',function(e){
        var t=e.target.closest('[data-tab]');if(t){TAB=t.getAttribute('data-tab');draw(main);return}
        var a=e.target.closest('[data-add]');if(a){var k=a.getAttribute('data-add'),s=ST[TAB];if(TAB==='kdv1')s.tev.push({i:0,matrah:0,kdv:20});else if(TAB==='kdv2')s.rows.push({i:0,matrah:0,kdv:20});else s.rows.push({k:0,tutar:0,adet:1});draw(main);return}
        var d=e.target.closest('[data-del]');if(d){var p=d.getAttribute('data-del').split('.');ST[TAB][p[0]].splice(+p[1],1);draw(main);return}
        if(e.target.closest('#byX'))download('xlsx');
        if(e.target.closest('#byT'))download('txt');
        if(e.target.closest('#byToK1')){var c=calcKDV2(ST.kdv2);ST.kdv1.sorumlu=r2(c.main[0][1]);ST.kdv1.y=ST.kdv2.y;ST.kdv1.m=ST.kdv2.m;TAB='kdv1';draw(main)}
      });
      // metin alanı: yazarken sonucu güncelle (blur'da yeniden çizim yok, buton dokunuşu kaybolmaz)
      main.addEventListener('input',function(e){
        var el=e.target.closest('input.by-in');if(!el)return;setPath(ST[TAB],el.getAttribute('data-p'),num(el.value));drawRes(main);
      });
      main.addEventListener('change',function(e){
        var el=e.target.closest('.by-in');if(!el)return;var p=el.getAttribute('data-p');
        if(el.tagName==='SELECT'){var v=p==='tur'?el.value:+el.value;setPath(ST[TAB],p,v);draw(main)}
        else{var n=num(el.value);setPath(ST[TAB],p,n);el.value=fmtIn(n)}
      });
    }).catch(function(){main.innerHTML=headHtml+'<div class="empty">Oranlar yüklenemedi. Sayfayı yenile.</div>'});
  }
  window.Beyanname={mount:mount,_core:{calc:CALC,init:init,setR:function(j){R=j},ST:ST,sonTarihGecici:sonTarihGecici,sonTarihAylik:sonTarihAylik}};
})();
