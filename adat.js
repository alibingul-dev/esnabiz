/* Esnabız · Adat hesaplama (ortaklardan alacaklar / cari hesap)
   Muavin dosyası yalnız tarayıcıda okunur; hiçbir yere gönderilmez, kaydedilmez.
   Yöntem: her günün gün sonu borç bakiyesi × yıllık faiz oranı / gün bazı.
   Oran: TCMB avans işlemleri faiz oranı (yürürlük tarihine göre) ya da elle girilen sabit oran. */
(function(){
  'use strict';
  var XLSX_URL='https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  var DAY=86400000;
  function esc(s){return String(s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})}
  function fold(s){return String(s).toLocaleUpperCase('tr-TR').replace(/[İI]/g,'I').replace(/Ş/g,'S').replace(/Ğ/g,'G').replace(/Ü/g,'U').replace(/Ö/g,'O').replace(/Ç/g,'C').replace(/[^A-Z0-9 ]+/g,' ').replace(/\s+/g,' ').trim()}
  function tl(v){return v==null||isNaN(v)?'—':v.toLocaleString('tr-TR',{minimumFractionDigits:2,maximumFractionDigits:2})+' TL'}
  function pct(v){return '%'+v.toLocaleString('tr-TR',{minimumFractionDigits:2,maximumFractionDigits:2})}
  function lib(src){return new Promise(function(ok,no){if(window.XLSX)return ok();var s=document.createElement('script');s.src=src;s.onload=ok;s.onerror=function(){no(new Error('Kütüphane yüklenemedi. İnternet bağlantını kontrol et.'))};document.head.appendChild(s)})}
  var AYLAR=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık'];

  /* tarih: UTC gün sayısı (saat dilimi kaymasın) */
  function dnum(y,m,d){return Math.round(Date.UTC(y,m-1,d)/DAY)}
  function iso(n){return new Date(n*DAY).toISOString().slice(0,10)}
  function trd(n){var p=iso(n).split('-');return p[2]+'.'+p[1]+'.'+p[0]}
  function parseDate(v){
    if(v==null||v==='')return null;
    if(v instanceof Date&&!isNaN(v))return dnum(v.getFullYear(),v.getMonth()+1,v.getDate());
    if(typeof v==='number'&&v>20000&&v<80000)return Math.round(v)-25569; // Excel seri günü
    var s=String(v).trim(),m;
    if((m=s.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{4})/)))return dnum(+m[3],+m[2],+m[1]);
    if((m=s.match(/^(\d{4})-(\d{2})-(\d{2})/)))return dnum(+m[1],+m[2],+m[3]);
    return null;
  }
  function parseNum(v){
    if(v==null||v==='')return 0;
    if(typeof v==='number')return v;
    var s=String(v).replace(/\s|TL/gi,''),neg=/^\(.*\)$/.test(s)||/^-/.test(s);s=s.replace(/[()\-]/g,'');
    if(/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)||/^\d+,\d+$/.test(s))s=s.replace(/\./g,'').replace(',','.');
    else if(/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s))s=s.replace(/,/g,'');
    var n=parseFloat(s);return isNaN(n)?0:(neg?-n:n);
  }

  /* ---------- muavin okuma ---------- */
  function readLedger(buf){
    return lib(XLSX_URL).then(function(){
      var wb=window.XLSX.read(buf,{type:'array',cellDates:true}),best=null;
      wb.SheetNames.forEach(function(n){
        var rows=window.XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:null});
        for(var i=0;i<Math.min(rows.length,40);i++){
          var h=(rows[i]||[]).map(function(c){return c==null?'':fold(c)}),ti=-1,bi=-1,ai=-1,ki=-1,di=-1;
          h.forEach(function(x,j){
            if(ti<0&&/^(ISLEM |FIS |EVRAK )?TARIH/.test(x))ti=j;
            else if(bi<0&&/^BORC\b/.test(x))bi=j;
            else if(ai<0&&/^ALACAK\b/.test(x))ai=j;
            else if(ki<0&&/^BAKIYE\b/.test(x))ki=j;
            else if(di<0&&/ACIKLAMA/.test(x))di=j;
          });
          if(ti>=0&&bi>=0&&ai>=0){best={rows:rows,start:i+1,ti:ti,bi:bi,ai:ai,di:di};break}
        }
        if(best&&!best.sheet)best.sheet=n;
      });
      if(!best)throw new Error('Başlık satırı bulunamadı. Dosyada "Tarih", "Borç" ve "Alacak" sütunları olmalı (şablonu indirip kullanabilirsin).');
      var tx=[],skipped=0;
      best.rows.slice(best.start).forEach(function(r){
        if(!r)return;
        var d=parseDate(r[best.ti]),b=parseNum(r[best.bi]),a=parseNum(r[best.ai]);
        if(d==null){if(b||a)skipped++;return}
        if(!b&&!a)return;
        tx.push({d:d,b:b,a:a,t:best.di>=0&&r[best.di]!=null?String(r[best.di]):''});
      });
      if(!tx.length)throw new Error('Tarihli borç/alacak satırı bulunamadı.');
      tx.sort(function(x,y){return x.d-y.d});
      return {tx:tx,skipped:skipped,sheet:best.sheet};
    });
  }

  /* ---------- hesap ---------- */
  var RATES=null;
  function loadRates(){if(RATES)return Promise.resolve(RATES);return fetch('data/ref/tcmb-avans.json',{cache:'no-cache'}).then(function(r){return r.json()}).then(function(j){RATES={rows:j.rows.map(function(x){return {d:parseDate(x[0]),r:x[2]}}),updated:j.updated,source:j.source};return RATES})}
  function rateOn(d){var r=null;for(var i=0;i<RATES.rows.length;i++){if(RATES.rows[i].d<=d)r=RATES.rows[i].r;else break}return r}

  function calc(tx,opt){
    // opt: from, to (gün sayısı), mode 'tcmb'|'sabit', fixed, basis 365|360, kdv (oran %, 0 = yok)
    var bal=0,i=0,days=[],months={},order=[];
    while(i<tx.length&&tx[i].d<opt.from){bal+=tx[i].b-tx[i].a;i++}
    var opening=bal;
    for(var d=opt.from;d<=opt.to;d++){
      while(i<tx.length&&tx[i].d===d){bal+=tx[i].b-tx[i].a;i++}
      var r=opt.mode==='sabit'?opt.fixed:rateOn(d),base=bal>0?bal:0,f=r==null?0:base*r/100/opt.basis;
      days.push({d:d,bal:bal,r:r,f:f});
      var k=iso(d).slice(0,7);
      if(!months[k]){months[k]={k:k,f:0,sum:0,n:0,max:0};order.push(k)}
      var M=months[k];M.f+=f;M.sum+=base;M.n++;if(base>M.max)M.max=base;
    }
    var tot=days.reduce(function(s,x){return s+x.f},0),kdv=tot*opt.kdv/100;
    var ms=order.map(function(k){var M=months[k];M.avg=M.sum/M.n;M.kdv=M.f*opt.kdv/100;return M});
    var posDays=days.filter(function(x){return x.bal>0}).length;
    var avg=days.length?days.reduce(function(s,x){return s+(x.bal>0?x.bal:0)},0)/days.length:0;
    return {days:days,months:ms,total:tot,kdv:kdv,opening:opening,closing:bal,posDays:posDays,avg:avg,missingRate:days.some(function(x){return x.r==null})};
  }

  /* ---------- çıktı ---------- */
  function mlabel(k){var p=k.split('-');return AYLAR[+p[1]-1]+' '+p[0]}
  function summaryHtml(res,opt,name){
    var h='<div class="tiles"><div class="tile"><span>Adat faizi (KDV hariç)</span><b>'+tl(res.total)+'</b></div>'+
      (opt.kdv?'<div class="tile"><span>KDV (%'+opt.kdv+')</span><b>'+tl(res.kdv)+'</b></div><div class="tile"><span>KDV dahil toplam</span><b>'+tl(res.total+res.kdv)+'</b></div>':'')+
      '<div class="tile"><span>Ortaklarda bekleyen ortalama bakiye</span><b>'+tl(res.avg)+'</b></div></div>';
    h+='<ul class="blc-list">'+
      '<li><span class="blc-dot" style="background:#5B8DEF"></span>Dönem: '+trd(opt.from)+' – '+trd(opt.to)+' ('+res.days.length+' gün). Açılış bakiyesi '+tl(res.opening)+', kapanış bakiyesi '+tl(res.closing)+'.</li>'+
      '<li><span class="blc-dot" style="background:#5B8DEF"></span>Ortak '+res.posDays+' gün şirkete borçlu görünüyor; faiz yalnız bu günler için, gün sonu borç bakiyesi üzerinden hesaplandı. Alacaklı (eksi) günlerde adat yok.</li>'+
      '<li><span class="blc-dot" style="background:#5B8DEF"></span>Oran: '+(opt.mode==='sabit'?'sabit '+pct(opt.fixed)+' (şirketin kendi borçlanma maliyeti)':'TCMB avans işlemleri faiz oranı, yürürlük tarihine göre gün gün')+' · yıl '+opt.basis+' gün.</li>'+
      (res.missingRate?'<li><span class="blc-dot" style="background:#B42318"></span>Bazı günler için oran bulunamadı; bu günlerin faizi 0 alındı. Dönem başını kontrol et.</li>':'')+
      '<li><span class="blc-dot" style="background:#C4570A"></span>Kayıt önerisi: 131 Ortaklardan Alacaklar (B) '+tl(res.total+res.kdv)+' / 642 Faiz Gelirleri (A) '+tl(res.total)+(opt.kdv?' / 391 Hesaplanan KDV (A) '+tl(res.kdv):'')+'. Fatura ortağa düzenlenir.</li>'+
      '</ul>';
    h+='<h2 class="sh">Aylık adat</h2><div class="tbl"><table><thead><tr><th>Ay</th><th>Ortalama borç bakiyesi</th><th>Adat faizi</th>'+(opt.kdv?'<th>KDV</th><th>Toplam</th>':'')+'</tr></thead><tbody>'+
      res.months.map(function(M){return '<tr><td>'+mlabel(M.k)+'</td><td>'+tl(M.avg)+'</td><td>'+tl(M.f)+'</td>'+(opt.kdv?'<td>'+tl(M.kdv)+'</td><td>'+tl(M.f+M.kdv)+'</td>':'')+'</tr>'}).join('')+
      '<tr><th>Toplam</th><th></th><th>'+tl(res.total)+'</th>'+(opt.kdv?'<th>'+tl(res.kdv)+'</th><th>'+tl(res.total+res.kdv)+'</th>':'')+'</tr></tbody></table></div>';
    h+='<p class="src">Dayanak: KVK md. 13 / GVK md. 41 (örtülü kazanç, emsale uygunluk) ve transfer fiyatlandırması genel tebliği; şirket borçlanmıyorsa TCMB avans faizi, borçlanıyorsa kendi borçlanma maliyeti kullanılır. Otomatik hesaptır, beyan öncesi mali müşavirinle doğrula. Kaynak dosya: '+esc(name)+' · dosya cihazdan çıkmadı, kaydedilmedi. Oran tablosu: <a href="'+esc(RATES.source)+'" target="_blank" rel="noopener">TCMB</a> (güncelleme '+RATES.updated.split('-').reverse().join('.')+').</p>';
    return h;
  }
  function downloadXlsx(res,opt,name){
    var X=window.XLSX,wb=X.utils.book_new();
    var oz=[['Esnabız · Adat hesaplama'],['Kaynak dosya',name],['Dönem',trd(opt.from)+' – '+trd(opt.to)],['Oran',opt.mode==='sabit'?'Sabit %'+opt.fixed:'TCMB avans faizi (yürürlük tarihine göre)'],['Gün bazı (gün)',opt.basis],['Açılış bakiyesi (TL)',res.opening],['Kapanış bakiyesi (TL)',res.closing],['Adat faizi, KDV hariç (TL)',res.total],['KDV oranı (%)',opt.kdv],['KDV (TL)',res.kdv],['KDV dahil toplam (TL)',res.total+res.kdv],[],['Kayıt önerisi'],['131 Ortaklardan Alacaklar (B) (TL)',res.total+res.kdv],['642 Faiz Gelirleri (A) (TL)',res.total],['391 Hesaplanan KDV (A) (TL)',res.kdv]];
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(oz),'Özet');
    var ay=[['Ay','Ortalama borç bakiyesi (TL)','Adat faizi (TL)','KDV (TL)','Toplam (TL)']].concat(res.months.map(function(M){return [mlabel(M.k),+M.avg.toFixed(2),+M.f.toFixed(2),+M.kdv.toFixed(2),+(M.f+M.kdv).toFixed(2)]}));
    ay.push(['Toplam','',+res.total.toFixed(2),+res.kdv.toFixed(2),+(res.total+res.kdv).toFixed(2)]);
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(ay),'Aylık');
    var gn=[['Tarih','Gün sonu bakiye (TL)','Faiz oranı (%)','Günlük adat (TL)']].concat(res.days.map(function(x){return [trd(x.d),+x.bal.toFixed(2),x.r,+x.f.toFixed(2)]}));
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(gn),'Günlük');
    X.writeFile(wb,'Esnabiz-adat-'+iso(opt.from)+'_'+iso(opt.to)+'.xlsx');
  }
  function downloadTemplate(){
    lib(XLSX_URL).then(function(){
      var X=window.XLSX,wb=X.utils.book_new(),ws=X.utils.aoa_to_sheet([['Tarih','Fiş Türü','Fiş No.','Açıklama','Borç','Alacak'],['01.01.2026','Açılış','1','Devir',250000,0],['15.02.2026','Mahsup','24','Ortağa ödeme',100000,0],['30.06.2026','Tahsil','88','Ortaktan tahsilat',0,150000]]);
      X.utils.book_append_sheet(wb,ws,'Adat Data');X.writeFile(wb,'Esnabiz-adat-sablon.xlsx');
    });
  }

  /* ---------- ekran ---------- */
  function mount(main,headHtml){
    if(window.Bilanco&&window.Bilanco.ensureStyle)window.Bilanco.ensureStyle();
    main.innerHTML=headHtml+
      '<label class="blc-drop" id="adDrop" for="adFile"><b>📒 Muavin dökümünü seç ya da buraya bırak</b><span>Excel (.xlsx, .xls, .csv) · sütunlar: Tarih, Borç, Alacak (131/231 ortaklardan alacaklar ya da herhangi bir cari)</span></label>'+
      '<input type="file" id="adFile" accept=".xlsx,.xls,.xlsm,.csv" hidden>'+
      '<p class="blc-priv">🔒 Dosya yalnız bu cihazda okunur; gönderilmez, kaydedilmez. · <a href="#adat" id="adTpl">Boş şablonu indir</a></p>'+
      '<div id="adOut"></div>';
    var drop=main.querySelector('#adDrop'),inp=main.querySelector('#adFile'),out=main.querySelector('#adOut'),st=null;
    main.querySelector('#adTpl').addEventListener('click',function(e){e.preventDefault();downloadTemplate()});

    function form(){
      var o=st.opt;
      return '<div class="about" style="max-width:none;margin:16px 0"><div class="ad-grid">'+
        '<label>Başlangıç<input type="date" id="adFrom" value="'+iso(o.from)+'"></label>'+
        '<label>Bitiş<input type="date" id="adTo" value="'+iso(o.to)+'"></label>'+
        '<label>Faiz oranı<select id="adMode"><option value="tcmb"'+(o.mode==='tcmb'?' selected':'')+'>TCMB avans faizi (tarihe göre)</option><option value="sabit"'+(o.mode==='sabit'?' selected':'')+'>Sabit oran (kendi borçlanma maliyetin)</option></select></label>'+
        '<label>Sabit oran (%)<input type="number" step="0.01" min="0" id="adFixed" value="'+o.fixed+'"'+(o.mode==='sabit'?'':' disabled')+'></label>'+
        '<label>Gün bazı<select id="adBasis"><option value="365"'+(o.basis===365?' selected':'')+'>365 gün</option><option value="360"'+(o.basis===360?' selected':'')+'>360 gün</option></select></label>'+
        '<label>KDV oranı (%)<input type="number" step="1" min="0" id="adKdv" value="'+o.kdv+'"></label>'+
        '</div></div>';
    }
    function draw(){
      if(st.opt.from>st.opt.to){out.innerHTML=form()+'<div class="empty">Başlangıç tarihi bitişten sonra olamaz.</div>';return}
      st.res=calc(st.tx,st.opt);
      out.innerHTML=form()+'<div class="blc-actions"><button type="button" class="btn primary" id="adX">⬇ Adat tablosunu indir (.xlsx)</button></div>'+
        (st.skipped?'<div class="blc-warn"><p>⚠️ Tarihi okunamayan '+st.skipped+' satır atlandı.</p></div>':'')+summaryHtml(st.res,st.opt,st.name);
    }
    function handle(file){
      if(!file)return;
      var ext=(file.name.split('.').pop()||'').toLowerCase();
      if(['xlsx','xls','xlsm','csv'].indexOf(ext)<0){out.innerHTML='<div class="empty">Muavin için Excel (.xlsx, .xls, .csv) yükle.</div>';return}
      out.innerHTML='<div class="empty">Okunuyor… (dosya cihazından çıkmıyor)</div>';
      var name=file.name;
      Promise.all([file.arrayBuffer(),loadRates()]).then(function(a){return readLedger(new Uint8Array(a[0]))}).then(function(L){
        var last=L.tx[L.tx.length-1].d,y=+iso(last).slice(0,4),today=dnum(new Date().getFullYear(),new Date().getMonth()+1,new Date().getDate());
        st={tx:L.tx,skipped:L.skipped,name:name,opt:{from:dnum(y,1,1),to:Math.min(dnum(y,12,31),today),mode:'tcmb',fixed:39.75,basis:365,kdv:20}};
        draw();
      }).catch(function(e){out.innerHTML='<div class="empty">'+esc(e&&e.message?e.message:'Dosya okunamadı.')+'</div>'}).then(function(){inp.value=''});
    }
    inp.addEventListener('change',function(){handle(inp.files[0])});
    ['dragenter','dragover'].forEach(function(t){drop.addEventListener(t,function(e){e.preventDefault();drop.classList.add('on')})});
    ['dragleave','drop'].forEach(function(t){drop.addEventListener(t,function(e){e.preventDefault();drop.classList.remove('on')})});
    drop.addEventListener('drop',function(e){handle(e.dataTransfer.files[0])});
    out.addEventListener('change',function(e){
      if(!st)return;var id=e.target.id,v=e.target.value;
      if(id==='adFrom'||id==='adTo'){var d=parseDate(v);if(d==null)return;st.opt[id==='adFrom'?'from':'to']=d}
      else if(id==='adMode')st.opt.mode=v;
      else if(id==='adFixed')st.opt.fixed=parseFloat(v)||0;
      else if(id==='adBasis')st.opt.basis=+v;
      else if(id==='adKdv')st.opt.kdv=parseFloat(v)||0;
      else return;
      draw();
    });
    out.addEventListener('click',function(e){if(st&&e.target.closest('#adX'))downloadXlsx(st.res,st.opt,st.name)});
  }
  window.Adat={mount:mount,_core:{calc:calc,loadRates:loadRates,parseDate:parseDate,iso:iso}};
})();
