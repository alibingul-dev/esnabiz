/* Esnabız · KDV2 bildirimi (e-fatura + e-arşiv + 360 muavin → vergi bildirimi)
   Dosyalar yalnız tarayıcıda okunur; hiçbir yere gönderilmez, kaydedilmez.
   Akış: muavindeki her tevkifat satırı (fatura no, tevkifat türü, tevkif edilen KDV) fatura listesindeki
   aynı fatura no ile eşleşir → VKN/TCKN ve unvan gelir → kod × karşı taraf listesi ve kod bazında bildirim. */
(function(){
  'use strict';
  var XLSX_URL='https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  var K=null,ST=null;
  var JSZIP_URL='https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';
  function loadJs(url,g){return new Promise(function(ok,no){if(window[g])return ok();var s=document.createElement('script');s.src=url;s.onload=ok;s.onerror=function(){no(new Error('Kütüphane yüklenemedi. İnternet bağlantını kontrol et.'))};document.head.appendChild(s)})}
  // GİB "EK KDV KESİNTİSİ YAPILANLARA AİT BİLDİRİM 2" şablonu mu? (Veri + Metadata sayfası)
  function isTpl(wb){return wb.SheetNames.indexOf('Veri')>=0&&wb.SheetNames.indexOf('Metadata')>=0&&/KESINTISI/.test(fold(((wb.Sheets.Metadata||{}).B2||{}).v||''))}
  function esc(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})}
  function fold(s){return String(s==null?'':s).toLocaleUpperCase('tr-TR').replace(/[İI]/g,'I').replace(/Ş/g,'S').replace(/Ğ/g,'G').replace(/Ü/g,'U').replace(/Ö/g,'O').replace(/Ç/g,'C').replace(/[ÂÀÁ]/g,'A').replace(/[^A-Z0-9 ]+/g,' ').replace(/\s+/g,' ').trim()}
  function tl(v){return (v||0).toLocaleString('tr-TR',{minimumFractionDigits:2,maximumFractionDigits:2})+' TL'}
  function r2(v){return Math.round((v||0)*100)/100}
  function num(v){if(typeof v==='number')return v;if(v==null||v==='')return 0;var s=String(v).replace(/\s|TL/gi,'');if(/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)||/^-?\d+,\d+$/.test(s))s=s.replace(/\./g,'').replace(',','.');var n=parseFloat(s);return isNaN(n)?0:n}
  function fno(v){return String(v==null?'':v).replace(/^'+/,'').trim().toUpperCase()}
  function vkn(v){var d=String(v==null?'':v).replace(/\D/g,'');if(!d)return '';if(d.length<10)d=('0000000000'+d).slice(-10);return d}
  function lib(){return new Promise(function(ok,no){if(window.XLSX)return ok();var s=document.createElement('script');s.src=XLSX_URL;s.onload=ok;s.onerror=function(){no(new Error('Kütüphane yüklenemedi. İnternet bağlantını kontrol et.'))};document.head.appendChild(s)})}

  function isTur(v){return v!=null&&(/\d\s*\/\s*10/.test(String(v))||/TAMAMI/.test(fold(v)))}
  var H={
    fno:['GIB FATURA NO','FATURA NO','FATURA NUMARASI','REFERANS NO','DOCUMENT NUMBER','BELGE NO','EVRAK NO'],
    vkn:['VERGI NO','VKN','GONDERICI VKN TCKN','VERGI KIMLIK T C KIMLIK NUMARASI','VKN TCKN','VERGI KIMLIK NO','TCKN'],
    unvan:['ALICI ADI','GONDERICI','UNVANI ADI SOYADI','UNVAN','SATICI','TEDARIKCI ADI','CARI ADI'],
    kdv:['VERGI TUTARI','TOPLAM KDV','VERGILER TOPLAMI','KDV TUTARI'],
    para:['PARA BIRIMI'],tip:['FATURA TIPI'],oden:['ODENECEK TUTAR'],durum:['DURUM','FATURA DURUMU','IPTAL ITIRAZ DURUM'],
    tutar:['TUTAR','ALACAK TUTAR','ALACAK TUTARI','ALACAK'],
    tevTutar:['TEVKIFATTUTARI','TEVKIFAT TUTARI','KDV TEVKIFAT TUTARI','HESAPLANAN TEVKIFAT','TEVKIF EDILEN KDV'],
    cari:['METIN','CARI ADI','CH TANIMI'],
    ftarih:['FATURA TARIHI','BELGE TARIHI','DUZENLEME TARIHI','TARIH'],
    mdonem:['MUHASEBE DONEMI','DONEM','PERIOD','AY'],
    mtarih:['ISLEM TARIHI','FIS TARIHI','KAYIT TARIHI','YEVMIYE TARIHI','MUHASEBE TARIHI','TARIH','BELGE TARIHI']
  };
  // tarih: Excel seri sayısı, Date, "gg.aa.yyyy" ya da "yyyy-aa-gg" → "yyyy-aa-gg"
  function toDate(v){if(v==null||v==='')return '';var d=null;
    if(v instanceof Date)d=v;else if(typeof v==='number'){if(v>20000&&v<80000)d=new Date(Math.round((v-25569)*864e5))}
    else{var t=String(v).trim(),m=t.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{4})/);if(m)return m[3]+'-'+('0'+m[2]).slice(-2)+'-'+('0'+m[1]).slice(-2);m=t.match(/^(\d{4})-(\d{2})-(\d{2})/);if(m)return m[1]+'-'+m[2]+'-'+m[3]}
    return d&&!isNaN(d)?d.toISOString().slice(0,10):''}
  function trD(d){return d?d.slice(8,10)+'.'+d.slice(5,7)+'.'+d.slice(0,4):'—'}
  function findCol(h,list){for(var i=0;i<list.length;i++){var j=h.indexOf(list[i]);if(j>=0)return j}return -1}

  /* ---------- dosya → sayfalar ---------- */
  function readFiles(files){
    return lib().then(function(){
      return Promise.all(Array.prototype.map.call(files,function(f){return f.arrayBuffer().then(function(b){return {name:f.name,buf:b,wb:window.XLSX.read(new Uint8Array(b),{type:'array'})}})}));
    });
  }
  function toSheets(books){
      var sheets=[];
      books.forEach(function(B){if(isTpl(B.wb))return;B.wb.SheetNames.forEach(function(n){
        var ws=B.wb.Sheets[n];if(!ws['!ref'])return;
        // boş satırlarla şişmiş aralığı gerçek son satıra indir
        var last=0;Object.keys(ws).forEach(function(a){if(a[0]!=='!'){var m=a.match(/\d+$/);if(m&&+m[0]>last)last=+m[0]}});
        var rg=window.XLSX.utils.decode_range(ws['!ref']);if(last&&rg.e.r+1>last){rg.e.r=last-1;ws['!ref']=window.XLSX.utils.encode_range(rg)}
        var rows=window.XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null,blankrows:false});
        // başlık satırı: önce bilinen başlık, yoksa ilk 10 satırda en çok metin hücresi olan satır
        var hi=-1,bestT=2;
        for(var i=0;i<Math.min(rows.length,10);i++){var rr=rows[i]||[],h=rr.map(fold);
          if(findCol(h,H.fno)>=0||findCol(h,H.vkn)>=0){hi=i;break}
          var tx=rr.filter(function(c){return typeof c==='string'&&c.trim()&&!/^-?[\d.,]+$/.test(c.trim())}).length;if(tx>bestT){bestT=tx;hi=i}}
        if(hi<0)return;
        // seçilen satırda 2+ sayı varsa bu bir veri satırıdır: sayfa başlıksız, satırı kaybetme
        var nums=(rows[hi]||[]).filter(function(c){return typeof c==='number'}).length,headless=nums>=2&&findCol((rows[hi]||[]).map(fold),H.fno)<0;
        var ho=headless?(rows[hi]||[]).map(function(){return ''}):(rows[hi]||[]).map(function(x){return x==null?'':String(x).trim()});
        sheets.push({file:B.name,name:n,ho:ho,h:ho.map(fold),rows:rows.slice(headless?hi:hi+1).filter(function(r){return r&&r.some(function(c){return c!=null&&c!==''})})});
      })});
      return sheets;
  }
  /* ---------- kolon tanıma: başlık + içerik ---------- */
  var FNO_RE=/^[A-Z0-9ÇĞİÖŞÜ]{3}20\d{11}$/;
  function colVals(s,j){var out=[];for(var i=0;i<s.rows.length&&out.length<300;i++){var v=s.rows[i][j];if(v!=null&&v!=='')out.push(v)}return out}
  function ratio(vals,fn){if(!vals.length)return 0;var n=0;vals.forEach(function(v){if(fn(v))n++});return n/vals.length}
  var TEST={
    fno:function(v){return FNO_RE.test(fno(v))},
    vkn:function(v){var t=String(v).replace(/\s/g,'');return /^\d{7,11}$/.test(t)},
    num:function(v){return typeof v==='number'||/^-?[\d.]+(,\d+)?$/.test(String(v).replace(/\s|TL/gi,''))},
    date:function(v){return !!toDate(v)},
    ay:function(v){var n=+v;return n>=1&&n<=12&&Math.floor(n)===n}
  };
  // fno, vkn: başlık ya da içerik yeter. tutar, tevkifat tutarı: başlık şart (sayısal kolon çok, içerikten tahmin sessiz hata üretir)
  function detect(s,f){
    var best={col:-1,score:0,how:'bulunamadı'},test=f==='tutar'||f==='tevTutar'?TEST.num:(f==='ftarih'||f==='mtarih')?TEST.date:f==='mdonem'?TEST.ay:TEST[f],free=f==='fno'||f==='vkn';
    s.h.forEach(function(x,j){var hb=H[f].indexOf(x)>=0,vals=colVals(s,j);if(!vals.length)return;var r=ratio(vals,test);
      var hi=H[f].indexOf(x),sc=hb?0.6+r+(H[f].length-hi)*0.001:(free?r:0);if(!free&&(!hb||r<0.5))sc=0;
      if(sc>best.score)best={col:j,score:sc,how:hb&&r>=0.5?'başlık + içerik':hb?'başlık':'içerik'}});
    return best.score>=0.6?best:{col:-1,score:0,how:'bulunamadı'};
  }
  function detectTur(s){var col=-1,bst=0;s.h.forEach(function(x,j){var n=0,t=0;s.rows.slice(0,300).forEach(function(r){var v=r[j];if(typeof v==='string'&&v.trim()){t++;if(isTur(v))n++}});if(t>=3&&n/t>0.6&&n>bst){bst=n;col=j}});return {col:col,how:col>=0?'içerik':'bulunamadı'}}
  var FIELDS={mu:[['fno','Fatura no'],['tur','Tevkifat türü'],['tutar','Tutar (tevkif edilen KDV)'],['mtarih','İşlem tarihi'],['mdonem','Muhasebe dönemi (ay)']],src:[['fno','Fatura no'],['vkn','VKN / TCKN'],['tur','Tevkifat türü'],['tevTutar','Tevkifat tutarı'],['ftarih','Fatura tarihi'],['unvan','Unvan']]};
  function analyze(sheets){
    sheets.forEach(function(s,i){s.i=i;var d={fno:detect(s,'fno'),vkn:detect(s,'vkn'),tutar:detect(s,'tutar'),tevTutar:detect(s,'tevTutar'),ftarih:detect(s,'ftarih'),mtarih:detect(s,'mtarih'),mdonem:detect(s,'mdonem'),tur:detectTur(s)};
      var u=findCol(s.h,H.unvan);d.unvan={col:u,how:u>=0?'başlık':'bulunamadı'};s.d=d;
      var hint=/MUAVIN|360/.test(fold(s.name))||s.h.indexOf('FIS NO')>=0||s.h.indexOf('HESAP')>=0;
      var listy=d.vkn.how.indexOf('başlık')===0&&d.tevTutar.col>=0;
      s.role=d.tur.col>=0&&d.tutar.col>=0&&(hint||!listy)?'mu':(d.fno.col>=0&&d.vkn.col>=0?'src':'skip')});
    return sheets;
  }
  // kullanıcı seçimleri (yalnız bu oturumda, bellekte) otomatik tanımanın üstüne yazılır
  function applyRoles(){
    var mu=null,src=[],forced=false;
    ST.sheets.forEach(function(s){var o=ST.ov[s.i]||{},c={};Object.keys(s.d).forEach(function(f){c[f]=o.cols&&o.cols[f]!=null?o.cols[f]:s.d[f].col});
      c.kdv=findCol(s.h,H.kdv);c.oden=findCol(s.h,H.oden);c.durum=findCol(s.h,H.durum);c.para=findCol(s.h,H.para);c.tip=findCol(s.h,H.tip);c.cari=findCol(s.h,H.cari);
      s.c=c;s.r=o.role||s.role;
      if(s.r==='mu'){if(o.role==='mu'&&!forced){mu=s;forced=true}else if(!forced&&(!mu||s.rows.length>mu.rows.length))mu=s}
      else if(s.r==='src')src.push(s)});
    ST.sheets.forEach(function(s){if(s.r==='mu'&&s!==mu)s.r='skip'});
    ST.mu=mu;ST.src=src;
  }

  /* ---------- fatura dizini ---------- */
  function buildIndex(src){
    // tekil fatura no oranı yüksek sayfa (portal dökümü) önce
    src.forEach(function(s){var c=s.c.fno,seen={},d=0;s.rows.forEach(function(r){var k=fno(r[c]);if(!k)return;if(seen[k])d++;seen[k]=1});s.uniq=1-d/Math.max(1,s.rows.length)});
    src.sort(function(a,b){return b.uniq-a.uniq});
    var idx={};
    src.forEach(function(s){
      var c=s.c,loc={},tv=c.tur>=0&&c.tevTutar>=0;
      s.rows.forEach(function(r){var k=fno(r[c.fno]);if(!k)return;var e=loc[k]||(loc[k]={vkn:'',unvan:'',kdv:0,oden:0,para:'',tip:'',red:false,tev:null,sheet:s.name});
        if(tv){var tu=r[c.tur];if(tu&&isTur(tu)){tu=String(tu).trim();e.tev=e.tev||{};e.tev[tu]=(e.tev[tu]||0)+Math.abs(num(r[c.tevTutar]))}}
        if(!e.ftar&&c.ftarih>=0)e.ftar=toDate(r[c.ftarih]);if(!e.vkn&&c.vkn>=0)e.vkn=vkn(r[c.vkn]);if(!e.unvan&&c.unvan>=0&&r[c.unvan])e.unvan=String(r[c.unvan]).trim();
        if(c.kdv>=0)e.kdv+=num(r[c.kdv]);if(c.oden>=0)e.oden+=num(r[c.oden]);if(c.durum>=0&&/RED|IPTAL/.test(fold(r[c.durum])))e.red=true;if(!e.para&&c.para>=0&&r[c.para])e.para=String(r[c.para]).trim().toUpperCase();if(!e.tip&&c.tip>=0&&r[c.tip])e.tip=fold(r[c.tip])});
      Object.keys(loc).forEach(function(k){var e=loc[k],x=idx[k];if(!x){idx[k]=e;if(c.kdv<0)e.kdv=null;if(c.oden<0)e.oden=null;return}if(x.oden==null&&c.oden>=0)x.oden=e.oden;if(e.red)x.red=true;if(!x.vkn)x.vkn=e.vkn;if(!x.unvan)x.unvan=e.unvan;if(x.kdv==null&&c.kdv>=0)x.kdv=e.kdv;if(!x.para)x.para=e.para;if(!x.tip)x.tip=e.tip;if(!x.tev&&e.tev)x.tev=e.tev;if(!x.ftar&&e.ftar)x.ftar=e.ftar});
    });
    return idx;
  }

  /* ---------- tür → kod ---------- */
  function parseTur(t){var f=fold(t),k=f.match(/(?:^| )(\d{1,2}) (\d{1,2}) 10\b/),kd=String(t).match(/%\s*(\d{1,2})/),tv=String(t).match(/(\d{1,2})\s*\/\s*10/);return {kdv:kd?+kd[1]:null,tev:/TAMAMI/.test(f)?10:(tv?+tv[1]:null)}}
  // en uzun eşleşen anahtar kelime kazanır (ör. "Serbest meslek … KDV tamamı" → 102, "tamamı" → 101 değil)
  function guessKod(t){var f=fold(t).replace(/ /g,' '),best='',bl=0;for(var i=0;i<K.kodlar.length;i++){var c=K.kodlar[i];c.kw.forEach(function(w){if(f.indexOf(w)>=0&&w.length>bl){bl=w.length;best=c.kod}})}return best}
  function kodInfo(k){for(var i=0;i<K.kodlar.length;i++)if(K.kodlar[i].kod===k)return K.kodlar[i];return null}

  /* ---------- hesap ---------- */
  /* ---------- mutabakat: e-fatura doğru kaynak, fatura no × tevkifat türü ---------- */
  var DURUM=['Muavinde yok','E-faturada yok','Tutar farkı','Tür farkı','Tutarlı'];
  var ONERI={'Muavinde yok':'Faturayı 360 hesabına dönem içinde işle ya da düzeltme fişi kes.',
    'E-faturada yok':'GİB portalından sorgula; e-arşiv/matbu ise fatura listesine ekle, fatura yoksa muavin kaydını ters çevir.',
    'Tutar farkı':'Muavindeki tevkifatı e-faturadaki tutara göre düzelt (faturadaki matrah ve oranı kontrol et).',
    'Tür farkı':'Tutar doğru, tevkifat türü farklı: muavindeki türü (ve bildirim kodunu) e-faturadaki türe göre düzelt.'};
  function mutabakat(lines){
    var tol=5,M={},has=false,zeroT=0,noF=0;
    // tür metni yerine KDV2 koduyla eşleştir: iki tarafta yazım farkı sahte fark üretmesin
    function kk(t){var m=ST.map[t],k=m&&m.kod?m.kod:guessKod(t);return k==='-'?null:(k||'T:'+fold(t))}
    function row(f,t,u){var key=kk(t);if(key==null)return null;var k=f+'|'+key;var x=M[k]||(M[k]={fno:f,kod:key.indexOf('T:')===0?'':key,tur:t,unvan:u||'',ef:0,mu:0});if(x.tur!==t&&x.tur.indexOf(t)<0&&x.alt!==t)x.alt=t;return x}
    Object.keys(ST.idx).forEach(function(k){var e=ST.idx[k];if(!e.tev||e.red)return;has=true;
      Object.keys(e.tev).forEach(function(t){var x=row(k,t,e.unvan);if(!x)return;x.ef+=e.tev[t];if(!e.tev[t])zeroT++})});
    if(!has)return null;
    lines.forEach(function(L){if(!L.fno){noF++;return}var x=row(L.fno,L.tur,L.unvan);if(!x)return;x.mu+=L.tevkif;if(!x.unvan)x.unvan=L.unvan});
    var rows=Object.keys(M).map(function(k){return M[k]}),byF={};
    rows.forEach(function(x){x.fark=x.ef-x.mu;x.d=Math.abs(x.fark)<=tol?'Tutarlı':!x.mu?'Muavinde yok':!x.ef?'E-faturada yok':'Tutar farkı';(byF[x.fno]=byF[x.fno]||[]).push(x)});
    // aynı faturada bir tarafta A türü, öbür tarafta B türü ve tutarlar eşitse sorun tür seçimidir
    Object.keys(byF).forEach(function(f){var g=byF[f],a=g.filter(function(x){return x.d==='Muavinde yok'}),b=g.filter(function(x){return x.d==='E-faturada yok'});
      if(a.length&&b.length){var sa=a.reduce(function(s,x){return s+x.ef},0),sb=b.reduce(function(s,x){return s+x.mu},0);if(Math.abs(sa-sb)<=tol)a.concat(b).forEach(function(x){x.d='Tür farkı'})}});
    var oz={};DURUM.forEach(function(d){oz[d]={d:d,n:0,tl:0}});
    rows.forEach(function(x){x.oneri=ONERI[x.d]||'';oz[x.d].n++;oz[x.d].tl+=x.fark});
    var bad=rows.filter(function(x){return x.d!=='Tutarlı'}).sort(function(a,b){return Math.abs(b.fark)-Math.abs(a.fark)});
    var dz=[];
    if(noF)dz.push(noF+' muavin tevkifat satırında fatura no boş: eşleştirilemez. Fatura no sütununu doldur.');
    if(zeroT)dz.push(zeroT+' fatura listesi satırında tevkifat türü dolu ama tevkifat tutarı 0: oran ya da tutar eksik ("KDV tamamı" satırlarında oran 1 olmalı).');
    if(oz['E-faturada yok'].n)dz.push('Muavindeki '+oz['E-faturada yok'].n+' fatura × tür fatura listesinde yok: listeyi GİB portalından dönemin tamamı için yeniden çek; e-arşiv ve matbu tevkifatlı faturaları da ekle.');
    if(oz['Muavinde yok'].n)dz.push('Listedeki '+oz['Muavinde yok'].n+' fatura × tür muavinde yok: dönem sonundan sonra oluşturulan (geç düşen) faturaları listede ayrıca işaretle.');
    if(oz['Tür farkı'].n)dz.push(oz['Tür farkı'].n+' satırda tutar tutuyor ama tevkifat türü (KDV2 kodu) farklı: muavindeki türü faturadaki türe göre düzelt.');
    var alt=rows.filter(function(x){return x.alt}).length;if(alt)dz.push(alt+' satırda aynı tür iki dosyada farklı yazılmış (kodla eşleştirildi): tür metnini iki dosyada aynı yaz.');
    return {noF:noF,rows:rows,bad:bad,oz:oz,dz:dz,tol:tol,total:rows.reduce(function(s,x){return s+x.fark},0)};
  }
  /* ---------- tarih kontrolü: e-fatura tarihi ↔ muavin işlem tarihi ---------- */
  function tarihKontrol(lines){
    var hasF=ST.src.some(function(s){return s.c.ftarih>=0}),hasM=ST.mu.c.mtarih>=0||ST.mu.c.mdonem>=0;
    if(!hasF||!hasM)return {ok:false,hasF:hasF,hasM:hasM,rows:[],n:0,donem:0,gun:0};
    var by={};lines.forEach(function(L){if(!L.fno||!L.inv||!L.inv.ftar||(!L.tarih&&!L.ay))return;var x=by[L.fno]||(by[L.fno]={fno:L.fno,unvan:L.unvan,ft:L.inv.ftar,mt:{},ay:{}});if(L.tarih)x.mt[L.tarih]=1;if(L.ay)x.ay[L.ay]=1});
    var rows=[],n=0;
    Object.keys(by).forEach(function(k){var x=by[k];n++;Object.keys(x.mt).forEach(function(m){
      if(m===x.ft)return;var g=Math.round((Date.parse(m)-Date.parse(x.ft))/864e5),dn=m.slice(0,7)!==x.ft.slice(0,7);
      rows.push({fno:x.fno,unvan:x.unvan,ft:x.ft,mt:m,gun:g,donem:dn,d:dn?'Dönem farkı':'Gün farkı'})});
      // muhasebe dönemi (ay) fatura ayından farklıysa: beyan dönemi riski
      Object.keys(x.ay).forEach(function(a){if(+a!==+x.ft.slice(5,7))rows.push({fno:x.fno,unvan:x.unvan,ft:x.ft,mt:'',ay:+a,gun:0,donem:true,d:'Muhasebe dönemi '+a+'. ay'})})});
    rows.sort(function(a,b){return (b.donem-a.donem)||(Math.abs(b.gun)-Math.abs(a.gun))});
    return {ok:true,rows:rows,n:n,donem:rows.filter(function(x){return x.donem}).length,gun:rows.filter(function(x){return !x.donem}).length};
  }
  function compute(){
    var mu=ST.mu,c={fno:-1,tutar:mu.c.tutar,cari:mu.c.cari,tur:mu.c.tur},ov=(ST.ov[mu.i]||{}).cols||{};
    // fatura no sütunu: kullanıcı seçtiyse o; yoksa başlığı ya da içeriği uyan adaylardan fatura listesiyle en çok eşleşen
    if(ov.fno!=null)c.fno=ov.fno;else{var cands=[];mu.h.forEach(function(x,j){if(H.fno.indexOf(x)>=0||ratio(colVals(mu,j),TEST.fno)>=0.3)cands.push(j)});var bestN=-1;
      cands.forEach(function(j){var n=0;mu.rows.forEach(function(r){if(ST.idx[fno(r[j])])n++});if(n>bestN){bestN=n;c.fno=j}});if(c.fno<0)c.fno=mu.c.fno}
    mu.c.fnoUsed=c.fno;
    var lines=[],warn=[],info=[];
    mu.rows.forEach(function(r,ri){
      var tur=r[c.tur];if(!tur||!isTur(tur))return;tur=String(tur).trim();
      var map=ST.map[tur];if(!map||map.kod==='-')return;
      var tev=Math.abs(num(r[c.tutar]));if(!tev)return;
      var p=parseTur(tur),ki=kodInfo(map.kod)||{},kdv=p.kdv||ki.kdv||20,to=p.tev||ki.tev||10;
      var f=c.fno>=0?fno(r[c.fno]):'',inv=ST.idx[f]||null;
      var iv=inv?inv.vkn:'',yd=map.kod==='101'||/^(1{10,11}|2{10,11}|0{10,11})$/.test(iv);if(yd)iv='';
      var L={sat:ri+2,tarih:mu.c.mtarih>=0?toDate(r[mu.c.mtarih]):'',ay:mu.c.mdonem>=0?+r[mu.c.mdonem]||0:0,fno:f,tur:tur,kod:map.kod,kdv:kdv,tev:to,tevkif:tev,matrah:tev/(kdv/100*to/10),yd:yd,vkn:iv,unvan:inv&&inv.unvan?inv.unvan:(c.cari>=0&&r[c.cari]?String(r[c.cari]).trim():''),inv:inv};
      if(ki.tev&&p.tev&&ki.tev!==p.tev)warn.push('Satır '+L.sat+': "'+tur+'" metnindeki oran '+p.tev+'/10, seçilen '+map.kod+' kodu '+ki.tev+'/10.');
      lines.push(L);
    });
    // fatura bazında KDV kontrolü
    var byInv={};lines.forEach(function(L){if(!L.fno)return;(byInv[L.fno]=byInv[L.fno]||[]).push(L)});
    var unmatched=lines.filter(function(L){return !L.inv&&!L.yd});
    if(unmatched.length)warn.push(unmatched.length+' muavin satırı fatura listesinde bulunamadı (VKN/TCKN boş kalır). Fatura listesini ekle ya da matbu faturaları elle tamamla.');
    var kdvIssues=[],partial=0,round={n:0,sum:0};
    Object.keys(byInv).forEach(function(k){var ls=byInv[k],inv=ls[0].inv;if(!inv||inv.kdv==null||(inv.para&&inv.para!=='TRY'&&inv.para!=='TL'))return;
      // fatura "Vergi Tutarı" alanı tevkifatlı faturada portaldan portala farklı; kontrol ödenecek tutar üzerinden
      if(inv.oden==null)return;
      var imp=ls.reduce(function(s,L){return s+L.matrah*(1+L.kdv/100)-L.tevkif},0),d=imp-inv.oden;
      if(Math.abs(d)>0.01&&Math.abs(d)<=5){round.n++;round.sum+=d;return}
      if(d>5)kdvIssues.push({fno:k,unvan:inv.unvan,fat:inv.oden,imp:imp,t:'Muavinden çıkan ödenecek tutar faturadakinden büyük: matrah ya da tevkifat fazla kaydedilmiş'});
      else if(d<-5)partial++});
    var redN=Object.keys(ST.idx).filter(function(k){return /TEVKIFAT/.test(ST.idx[k].tip||'')&&!byInv[k]&&ST.idx[k].red}).length;
    var missing=Object.keys(ST.idx).filter(function(k){return /TEVKIFAT/.test(ST.idx[k].tip||'')&&!byInv[k]&&!ST.idx[k].red}).map(function(k){var e=ST.idx[k];return {fno:k,unvan:e.unvan,kdv:e.kdv}});
    if(missing.length)warn.push(missing.length+' tevkifatlı fatura muavinde yok: tevkifat atlanmış olabilir.');
    if(kdvIssues.length)warn.push(kdvIssues.length+' faturada muavinden çıkan tutar faturayı aşıyor; Kontrol tablosunda listelendi.');
    if(redN)info.push(redN+' reddedilmiş/iptal tevkifatlı fatura kontrol dışı bırakıldı.');
    if(round.n)info.push(round.n+' faturada 5 TL\'yi aşmayan yuvarlama farkı var (toplam '+tl(round.sum)+'); muavin satır bazında yuvarlanmış.');
    if(partial)info.push(partial+' faturada tevkifatsız kalem de var (fatura tutarı muavindeki tevkifatlı kısımdan büyük); hata değil, bilgi.');
    // BDP listesi: kod × karşı taraf
    var bdp={};lines.forEach(function(L){var key=L.kod+'|'+(L.vkn||'U:'+fold(L.unvan));var b=bdp[key]||(bdp[key]={kod:L.kod,unvan:L.unvan,vkn:L.vkn,yd:L.yd,kdv:L.kdv,tev:L.tev,matrah:0,tevkif:0});b.matrah+=L.matrah;b.tevkif+=L.tevkif});
    var bdpList=Object.keys(bdp).map(function(k){return bdp[k]}).sort(function(a,b){return a.kod<b.kod?-1:a.kod>b.kod?1:b.matrah-a.matrah});
    // vergi bildirimi: kod bazında
    var vb={};lines.forEach(function(L){var key=L.kod+'|'+L.kdv+'|'+L.tev;var v=vb[key]||(vb[key]={kod:L.kod,kdv:L.kdv,tev:L.tev,matrah:0,tevkif:0,n:0});v.matrah+=L.matrah;v.tevkif+=L.tevkif;v.n++});
    var vbList=Object.keys(vb).map(function(k){return vb[k]}).sort(function(a,b){return a.kod<b.kod?-1:1});
    // tür bazında kontrol
    var kt={};lines.forEach(function(L){var t=kt[L.tur]||(kt[L.tur]={tur:L.tur,kod:L.kod,tevkif:0,matrah:0,n:0,m:0});t.tevkif+=L.tevkif;t.matrah+=L.matrah;t.n++;if(L.inv)t.m++});
    return {mt:mutabakat(lines),tk:tarihKontrol(lines),lines:lines,bdp:bdpList,vb:vbList,kt:Object.keys(kt).map(function(k){return kt[k]}),warn:warn,info:info,kdvIssues:kdvIssues,missing:missing,unmatched:unmatched,total:lines.reduce(function(s,L){return s+L.tevkif},0),cols:c};
  }
  function idType(v){return v&&v.length===11?'TC':v&&v.length===10?'VKN':''}
  function splitName(n,isTC){n=String(n||'').trim();var w=n.split(/\s+/);if(isTC&&w.length>1)return [w[w.length-1],w.slice(0,-1).join(' ')];if(n.length<=40)return [n,''];var cut=n.lastIndexOf(' ',Math.ceil(n.length/2));if(cut<1)cut=40;return [n.slice(0,cut).trim(),n.slice(cut).trim()]}

  /* ---------- kolon eşleştirme paneli ---------- */
  function colName(j){var a='';j++;while(j>0){var m=(j-1)%26;a=String.fromCharCode(65+m)+a;j=Math.floor((j-1)/26)}return a}
  function panel(){
    var bad=!ST.mu||ST.mu.c.tur<0||ST.mu.c.tutar<0||ST.src.some(function(s){return s.c.fno<0||s.c.vkn<0})||(ST.src.length&&!ST.src.some(function(s){return s.c.tur>=0&&s.c.tevTutar>=0}));
    var h='<details class="k2-map-p"'+(bad?' open':'')+'><summary><b>Okunan sayfalar ve kolonlar</b> '+(bad?'⚠️ eşleştirme gerekiyor':'✓ otomatik tanındı')+'</summary><p class="src">Kolonlar başlık ve içerikten tanındı. Yanlışsa seç; seçimin yalnız bu oturumda kalır, kaydedilmez.</p>';
    ST.sheets.forEach(function(s){var role=s.r;
      h+='<div class="tbl"><table><thead><tr><th colspan="3">'+esc(s.file)+' › '+esc(s.name)+' ('+s.rows.length+' satır) · <select class="k2-role" data-s="'+s.i+'">'+[['mu','Muavin'],['src','Fatura listesi'],['skip','Yok say']].map(function(o){return '<option value="'+o[0]+'"'+(role===o[0]?' selected':'')+'>'+o[1]+'</option>'}).join('')+'</select></th></tr></thead><tbody>';
      if(role!=='skip')FIELDS[role].forEach(function(f){var cur=f[0]==='fno'&&role==='mu'&&s.c.fnoUsed!=null?s.c.fnoUsed:s.c[f[0]],how=(ST.ov[s.i]&&ST.ov[s.i].cols&&ST.ov[s.i].cols[f[0]]!=null)?'senin seçimin':(s.d[f[0]]?s.d[f[0]].how:'');
        var need=(role==='mu'&&(f[0]==='tur'||f[0]==='tutar'))||(role==='src'&&(f[0]==='fno'||f[0]==='vkn'));
        h+='<tr><td>'+esc(f[1])+(need?' *':'')+'</td><td><select class="k2-col" data-s="'+s.i+'" data-f="'+f[0]+'"><option value="-1">— yok —</option>'+s.ho.map(function(x,j){return '<option value="'+j+'"'+(cur===j?' selected':'')+'>'+esc(colLabel2(s,j))+'</option>'}).join('')+'</select></td><td>'+(cur>=0?esc(how):(need?'⚠️ seç':'—'))+'</td></tr>'});
      h+='</tbody></table></div>'});
    return h+'<p class="src">* zorunlu. Fatura listesinde tevkifat türü ve tutarı seçilirse fatura × tür mutabakatı da yapılır.</p></details>';
  }
  function colLabel2(s,j){var v=colVals(s,j)[0];return colName(j)+' · '+(s.ho[j]||'(başlıksız)')+(v!=null?' — örn. '+String(v).slice(0,18):'')}
  function pipe(){
    applyRoles();
    if(!ST.mu||ST.mu.c.tur<0||ST.mu.c.tutar<0)return 'Muavin bulunamadı ya da tevkifat türü / tutar kolonu eşleşmedi. Yukarıdan muavin sayfasını ve kolonlarını seç.';
    ST.idx=buildIndex(ST.src.filter(function(s){return s.c.fno>=0}));
    function addMap(t){if(t&&isTur(t)){t=String(t).trim();if(!ST.map[t])ST.map[t]={kod:guessKod(t)}}}
    ST.mu.rows.forEach(function(r){addMap(r[ST.mu.c.tur])});
    ST.src.forEach(function(s){if(s.c.tur>=0)s.rows.forEach(function(r){addMap(r[s.c.tur])})});
    return '';
  }
  function run(out){var err=pipe();if(err){out.innerHTML=panel()+'<div class="empty">'+esc(err)+'</div>';return}render(out)}

  /* ---------- çıktı ---------- */
  function render(out){
    var R=compute(),h=panel();ST.R=R;
    h+='<div class="tiles"><div class="tile"><span>Sorumlu sıfatıyla ödenecek KDV (KDV2)</span><b>'+tl(R.total)+'</b></div><div class="tile"><span>Tevkifat satırı</span><b>'+R.lines.length+' adet</b></div><div class="tile"><span>Karşı taraf × kod</span><b>'+R.bdp.length+' adet</b></div><div class="tile"><span>Uyarı</span><b>'+(R.warn.length+R.kdvIssues.length)+' adet</b></div></div>';
    h+='<p class="src">Muavin: '+esc(ST.mu.file)+' › '+esc(ST.mu.name)+' ('+ST.mu.rows.length+' satır) · Fatura listeleri: '+(ST.src.length?ST.src.map(function(s){return esc(s.name)+' ('+s.rows.length+')'}).join(', '):'yok')+'</p>';
    if(R.warn.length||R.info.length)h+='<div class="blc-warn">'+R.warn.map(function(w){return '<p>⚠️ '+esc(w)+'</p>'}).join('')+R.info.map(function(w){return '<p>ℹ️ '+esc(w)+'</p>'}).join('')+'</div>';
    h+='<div class="blc-actions"><button type="button" class="btn primary" id="k2X">⬇ Bildirimi indir (.xlsx)</button></div>';
    h+='<h2 class="sh">Vergi bildirimi (kod bazında)</h2><div class="tbl"><table><thead><tr><th>Kod</th><th>İşlem</th><th>Matrah</th><th>KDV oranı</th><th>Tevkifat oranı</th><th>Tevkif edilen KDV</th></tr></thead><tbody>'+
      R.vb.map(function(v){var ki=kodInfo(v.kod);return '<tr><td>'+esc(v.kod)+'</td><td>'+esc(ki?ki.ad:'—')+'</td><td>'+tl(v.matrah)+'</td><td>%'+v.kdv+'</td><td>'+v.tev+'/10</td><td>'+tl(v.tevkif)+'</td></tr>'}).join('')+
      '<tr><th colspan="5">Toplam</th><th>'+tl(R.total)+'</th></tr></tbody></table></div>';
    h+='<h2 class="sh">Tevkifat türü → kod</h2><p class="src">Kod otomatik eşlendi; yanlışsa değiştir. "Hariç" seçilen tür bildirime girmez.</p><div class="tbl"><table><thead><tr><th>Muavindeki tür</th><th>Kod</th><th>Satır</th><th>Faturası bulunan</th><th>Tevkif edilen KDV</th></tr></thead><tbody>'+
      Object.keys(ST.map).map(function(t){var m=ST.map[t],k=R.kt.filter(function(x){return x.tur===t})[0]||{n:0,m:0,tevkif:0};
        return '<tr><td>'+esc(t)+'</td><td><select class="k2-map" data-t="'+esc(t)+'"><option value="">Kod seç…</option>'+K.kodlar.map(function(c){return '<option value="'+c.kod+'"'+(m.kod===c.kod?' selected':'')+'>'+c.kod+' · '+esc(c.ad)+'</option>'}).join('')+'<option value="-"'+(m.kod==='-'?' selected':'')+'>Hariç</option></select></td><td>'+k.n+' adet</td><td>'+k.m+' adet</td><td>'+tl(k.tevkif)+'</td></tr>'}).join('')+'</tbody></table></div>';
    h+='<h2 class="sh">Karşı taraf listesi</h2><div class="tbl"><table><thead><tr><th>Kod</th><th>Unvan / ad soyad</th><th>VKN / TCKN</th><th>Matrah</th><th>Tevkif edilen KDV</th></tr></thead><tbody>'+
      R.bdp.slice(0,200).map(function(b){return '<tr><td>'+esc(b.kod)+'</td><td>'+esc(b.unvan||'—')+'</td><td>'+esc(b.yd?'Yurt dışı':(b.vkn||'—'))+'</td><td>'+tl(b.matrah)+'</td><td>'+tl(b.tevkif)+'</td></tr>'}).join('')+'</tbody></table></div>'+(R.bdp.length>200?'<p class="src">İlk 200 satır gösteriliyor; tamamı indirilen dosyada.</p>':'');
    if(R.kdvIssues.length||R.missing.length)h+='<h2 class="sh">Kontrol</h2><div class="tbl"><table><thead><tr><th>Fatura no</th><th>Karşı taraf</th><th>Durum</th><th>Faturadaki tutar</th><th>Muavinden çıkan tutar</th></tr></thead><tbody>'+
      R.missing.slice(0,100).map(function(m){return '<tr><td>'+esc(m.fno)+'</td><td>'+esc(m.unvan)+'</td><td>Tevkifatlı fatura muavinde yok</td><td>'+tl(m.kdv)+'</td><td>—</td></tr>'}).join('')+
      R.kdvIssues.slice(0,100).map(function(x){return '<tr><td>'+esc(x.fno)+'</td><td>'+esc(x.unvan)+'</td><td>'+esc(x.t)+'</td><td>'+tl(x.fat)+'</td><td>'+tl(x.imp)+'</td></tr>'}).join('')+'</tbody></table></div>';
    if(R.mt){var mt=R.mt;
      h+='<h2 class="sh">Mutabakat ve düzenleme önerisi</h2><p class="src">E-fatura / e-arşiv listesi doğru kaynak kabul edildi; fatura no × tevkifat türü bazında iki yönlü eşleştirme (tolerans '+tl(mt.tol)+').</p>';
      h+='<div class="tiles">'+DURUM.map(function(d){var o=mt.oz[d];return '<div class="tile"><span>'+esc(d)+'</span><b>'+o.n+' adet</b><span>'+tl(o.tl)+'</span></div>'}).join('')+'<div class="tile"><span>Net fark (e-fatura − muavin)</span><b>'+tl(mt.total)+'</b></div></div>';
      if(mt.dz.length)h+='<div class="blc-warn">'+mt.dz.map(function(w){return '<p>🛠 '+esc(w)+'</p>'}).join('')+'</div>';
      h+='<div class="blc-actions"><button type="button" class="btn primary" id="k2T">⬇ Karşı taraf düzeltme şablonu (.xlsx)</button></div>';
      if(mt.bad.length)h+='<div class="tbl"><table><thead><tr><th>Fatura no</th><th>Karşı taraf</th><th>Tevkifat türü (kod)</th><th>E-fatura</th><th>Muavin</th><th>Fark</th><th>Bulgu</th><th>Önerilen düzeltme</th></tr></thead><tbody>'+
        mt.bad.slice(0,200).map(function(x){return '<tr><td>'+esc(x.fno)+'</td><td>'+esc(x.unvan||'—')+'</td><td>'+esc(x.tur)+(x.kod?' ('+esc(x.kod)+')':'')+(x.alt?'<br><small>listede: '+esc(x.alt)+'</small>':'')+'</td><td>'+tl(x.ef)+'</td><td>'+tl(x.mu)+'</td><td>'+tl(x.fark)+'</td><td>'+esc(x.d)+'</td><td>'+esc(x.oneri)+'</td></tr>'}).join('')+'</tbody></table></div>';
    }
    var tk=R.tk;
    h+='<h2 class="sh">Tarih kontrolü</h2>';
    if(!tk.ok)h+='<p class="src">'+(!tk.hasF?'Fatura listesinde fatura tarihi':'Muavinde işlem tarihi')+' kolonu bulunamadı. Yukarıdaki panelden eşleştirirsen e-fatura tarihi ile muavin işlem tarihi karşılaştırılır.</p>';
    else{
      h+='<p class="src">E-fatura tarihi ile muavindeki işlem tarihi fatura bazında karşılaştırıldı. Dönem farkı (ay farklı) beyannamede eksik ya da fazla beyan riskidir.</p><div class="tiles"><div class="tile"><span>Karşılaştırılan fatura</span><b>'+tk.n+' adet</b></div><div class="tile"><span>Dönem farkı (ay farklı)</span><b>'+tk.donem+' adet</b></div><div class="tile"><span>Gün farkı (aynı ay)</span><b>'+tk.gun+' adet</b></div></div>';
      if(tk.rows.length)h+='<div class="tbl"><table><thead><tr><th>Fatura no</th><th>Karşı taraf</th><th>Fatura tarihi</th><th>Muavin işlem tarihi / dönemi</th><th>Fark</th><th>Durum</th></tr></thead><tbody>'+tk.rows.slice(0,200).map(function(x){return '<tr><td>'+esc(x.fno)+'</td><td>'+esc(x.unvan||'—')+'</td><td>'+trD(x.ft)+'</td><td>'+(x.mt?trD(x.mt):'dönem: '+x.ay+'. ay')+'</td><td>'+(x.mt?(x.gun>0?'+':'')+x.gun+' gün':'—')+'</td><td>'+(x.donem?'⚠️ ':'')+esc(x.d)+'</td></tr>'}).join('')+'</tbody></table></div>';
      else h+='<p class="src">✅ Tüm faturalarda tarih aynı.</p>';
    }
    var g=gate(R);
    h+='<h2 class="sh">GİB bildirim dosyası</h2>'+(g?'<div class="blc-warn"><p>⛔ '+esc(g)+'</p></div>':
      (R.tk.donem?'<div class="blc-warn"><p>⚠️ '+R.tk.donem+' faturada fatura tarihi ile muavin işlem tarihi farklı dönemde. Bildirim hazırlanabilir ama dönem doğruluğunu "Tarih kontrolü" tablosundan teyit et.</p></div>':'')+'<div class="blc-warn"><p>✅ Muavin ile e-fatura arasında fark yok. Bildirim dosyası "EK KDV KESİNTİSİ YAPILANLARA AİT BİLDİRİM 2" şablonuyla hazırlanır'+(ST.tpl?' (yüklediğin şablon)':'')+'; yalnız Veri sayfası doldurulur.</p></div><div class="blc-actions"><button type="button" class="btn primary" id="k2B">⬇ GİB bildirim dosyası (.xlsx)</button></div><p class="src" id="k2BMsg"></p>');
    h+='<p class="src">Matrah = tevkif edilen KDV ÷ (KDV oranı × tevkifat oranı); oranlar tevkifat türü metninden okunur. Kodlar senin KDV2 çalışma dosyandaki kod tablosundan. Otomatik hesaptır; beyannameye girmeden önce kontrol et. Dosyalar cihazdan çıkmadı, kaydedilmedi.</p>';
    out.innerHTML=h;
  }
  function download(){
    var R=ST.R,X=window.XLSX,wb=X.utils.book_new();
    var vb=[['Kod','İşlem','Toplam tevkif edilen KDV matrahı (TL)','KDV oranı (%)','Tevkifat oranı','Toplam tevkif edilen KDV (TL)','Satır sayısı (adet)']].concat(R.vb.map(function(v){var ki=kodInfo(v.kod);return [v.kod,ki?ki.ad:'',r2(v.matrah),v.kdv,v.tev+'/10',r2(v.tevkif),v.n]}));vb.push(['Toplam','','','','',r2(R.total),R.lines.length]);
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(vb),'Vergi Bildirimi');
    var bd=[['Kod','Tevkifat','Unvan / Ad Soyad','Soyadı (unvan 1. kısım)','Adı (unvan 2. kısım)','T.C.','VKN','Y.D.','Toplam tevkif edilen KDV matrahı (TL)','KDV oranı (%)','Tevkifat oranı','Toplam tevkif edilen KDV (TL)','Ödeme türü']].concat(R.bdp.map(function(b){var t=b.yd?'':idType(b.vkn),s=splitName(b.unvan,t==='TC'),ki=kodInfo(b.kod)||{};return [b.kod,ki.ad||'',b.unvan,s[0],s[1],t==='TC'?b.vkn:'',t==='VKN'?b.vkn:'',b.yd?'11111111111':'',r2(b.matrah),b.kdv,b.tev/10,r2(b.tevkif),ki.odeme||'KDV Genel Uygulama Tebliği Gereği Yapılan Ödemeler']}));
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(bd),'BDP Listesi');
    var kt=[['Tevkifat türü (muavin)','Kod','Satır (adet)','Faturası bulunan (adet)','Muavin tevkif edilen KDV (TL)','Hesaplanan matrah (TL)']].concat(R.kt.map(function(t){return [t.tur,t.kod,t.n,t.m,r2(t.tevkif),r2(t.matrah)]}));
    kt.push([],['Fatura no','Karşı taraf','Durum','Faturadaki tutar (TL)','Muavinden çıkan tutar (TL)']);
    R.missing.forEach(function(m){kt.push([m.fno,m.unvan,'Tevkifatlı fatura muavinde yok',r2(m.kdv),''])});
    R.kdvIssues.forEach(function(x){kt.push([x.fno,x.unvan,x.t,r2(x.fat),r2(x.imp)])});
    R.unmatched.forEach(function(L){kt.push([L.fno||'(fatura no yok)',L.unvan,'Muavin satırı fatura listesinde yok (satır '+L.sat+')','',r2(L.tevkif/(L.tev/10))])});
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(kt),'Kontrol');
    var sl=[['Muavin satırı','Fatura no','Tevkifat türü','Kod','VKN / TCKN','Unvan','KDV oranı (%)','Tevkifat oranı','Matrah (TL)','Tevkif edilen KDV (TL)']].concat(R.lines.map(function(L){return [L.sat,L.fno,L.tur,L.kod,L.vkn,L.unvan,L.kdv,L.tev+'/10',r2(L.matrah),r2(L.tevkif)]}));
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(sl),'Satırlar');
    X.writeFile(wb,'Esnabiz-KDV2-bildirimi-'+new Date().toISOString().slice(0,10)+'.xlsx');
  }

  /* ---------- karşı taraf düzeltme şablonu ---------- */
  var STANDART=[['Dosya','Sütun','Kural'],
    ['E-fatura / e-arşiv listesi','Fatura no','Her satırda dolu; muavindeki fatura no ile birebir aynı yazım.'],
    ['E-fatura / e-arşiv listesi','Tevkifat türü','Muavindeki tür metniyle aynı; fatura birden çok türse her tür ayrı satır.'],
    ['E-fatura / e-arşiv listesi','Tevkifat oranı','Her satırda dolu; "KDV tamamı" için 1 (10/10).'],
    ['E-fatura / e-arşiv listesi','Tevkifat tutarı','Tüm satırlarda aynı formül (matrah × KDV oranı × tevkifat oranı). Elle değer gerekiyorsa formülün üstüne yazma; ayrı "Elle düzeltme" sütunu aç ve nedenini yaz.'],
    ['E-fatura / e-arşiv listesi','Oluşturma tarihi','Dönem sonundan sonra oluşturulan (geç düşen) faturaları işaretle.'],
    ['E-fatura / e-arşiv listesi','Kapsam','Dönemin tüm gelen e-fatura, e-arşiv ve matbu tevkifatlı faturaları.'],
    ['E-fatura / e-arşiv listesi','Fatura tarihi','Her satırda dolu (gg.aa.yyyy); oluşturma tarihiyle karıştırma.'],
    ['360 muavin','Fatura no','Her tevkifat satırında dolu.'],
    ['360 muavin','İşlem tarihi','Kayıt, faturanın tarihiyle aynı döneme işlensin; farklı dönem gerekiyorsa açıklama yaz.'],
    ['360 muavin','Tevkifat türü','Fatura listesindeki tür metniyle aynı.'],
    ['Kontrol sayfası','Matrah karşılaştırması','Matrahı matrahla karşılaştır; tevkifattan geri hesaplanan matrah kontrol sayılmaz.'],
    ['Kontrol sayfası','Mizan','Mizan 360 bakiyesini gir ve farka bağla.']];
  function downloadTalep(){
    var mt=ST.R.mt,X=window.XLSX,wb=X.utils.book_new(),gun=new Date().toISOString().slice(0,10);
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet([['Nasıl doldurulur'],[],
      ['1. "Düzeltme Talebi" sayfasında yalnız J, K ve L sütunlarını doldur.'],
      ['2. Düzeltme fişi kestiysen fiş numarasını yaz; düzeltme gerekmiyorsa nedenini Açıklama\'ya yaz.'],
      ['3. Gelecek dönem dosyalarını "Dosya Standardı" sayfasına göre hazırla.'],
      ['4. Dosyayı geri gönder; düzeltilmiş muavin ve fatura listesiyle kontrol tekrar çalıştırılır.'],[],
      ['Esas alınan kaynak: e-fatura / e-arşiv listesi. Tolerans: '+tl(mt.tol)+'. Üretim: Esnabız, '+gun+'. Dosyalar cihazdan çıkmadı, kaydedilmedi.']]),'Nasıl Doldurulur');
    var t=[['Dönem:',''],['Hazırlayan:',''],[],['No','Fatura no','Karşı taraf','Tevkifat türü','E-fatura tevkifat (TL)','Muavin tevkifat (TL)','Fark: e-fatura − muavin (TL)','Bulgu','Önerilen düzeltme','Düzeltildi mi? (Evet/Hayır)','Düzeltme fiş no','Açıklama']];
    mt.bad.forEach(function(x,i){t.push([i+1,x.fno,x.unvan,x.tur+(x.kod?' ('+x.kod+')':''),r2(x.ef),r2(x.mu),r2(x.fark),x.d,x.oneri,'','',''])});
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(t),'Düzeltme Talebi');
    var tk=ST.R.tk;if(tk&&tk.rows.length){var tt=[['Fatura no','Karşı taraf','Fatura tarihi','Muavin işlem tarihi','Fark (gün)','Durum','Düzeltildi mi? (Evet/Hayır)','Açıklama']];tk.rows.forEach(function(x){tt.push([x.fno,x.unvan,trD(x.ft),x.mt?trD(x.mt):'dönem '+x.ay+'. ay',x.mt?x.gun:'',x.d,'',''])});X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(tt),'Tarih Farkları')}
    var o=[['Bulgu','Adet','Fark toplamı (TL)']];DURUM.forEach(function(d){o.push([d,mt.oz[d].n,r2(mt.oz[d].tl)])});o.push(['Net fark (e-fatura − muavin)','',r2(mt.total)]);
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(o),'Özet');
    var s=STANDART.slice();if(mt.dz.length){s.push([],['Bu dönemin dosyalarında görülen düzen sorunları']);mt.dz.forEach(function(w){s.push([w])})}
    X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(s),'Dosya Standardı');
    X.writeFile(wb,'Esnabiz-KDV2-duzeltme-talebi-'+gun+'.xlsx');
  }

  /* ---------- GİB bildirim dosyası: yalnız muavin = e-fatura ise ---------- */
  var KDV_OK={1:1,10:1,20:1},TEV_OK={2:1,3:1,4:1,5:1,7:1,9:1,10:1};
  function gate(R){
    var mt=R.mt;
    if(!mt)return 'Fatura listesinde tevkifat türü ve tutarı eşleşmediği için muavin–e-fatura farkı kontrol edilemedi. Kolonları yukarıdan eşleştir; bildirim dosyası fark kontrolü olmadan hazırlanmaz.';
    if(mt.bad.length)return mt.bad.length+' satırda muavin ile e-fatura arasında fark var (net '+tl(mt.total)+'). Bildirim dosyası hazırlanmadı: farkları düzeltip dosyaları yeniden yükle.';
    if(mt.noF)return mt.noF+' muavin tevkifat satırında fatura no boş. Bildirim dosyası hazırlanmadı.';
    var noK=R.lines.filter(function(L){return !L.kod}).length;if(noK)return noK+' satırın KDV2 kodu seçilmemiş ("Tevkifat türü → kod" tablosu). Bildirim dosyası hazırlanmadı.';
    var noId=R.bdp.filter(function(b){return !b.yd&&!idType(b.vkn)}).length;if(noId)return noId+' karşı tarafın VKN/TCKN\'si bulunamadı. Bildirim dosyası hazırlanmadı.';
    var badR=R.bdp.filter(function(b){return !KDV_OK[b.kdv]||!TEV_OK[b.tev]}).length;if(badR)return badR+' satırda KDV ya da tevkifat oranı şablonun kabul ettiği değerlerde değil. Bildirim dosyası hazırlanmadı.';
    return '';
  }
  function xesc(v){return String(v).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
  function xun(v){return v.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&')}
  // şablonun yalnız "Veri" sayfasının satırları yazılır; diğer sayfalar, doğrulamalar, stiller ve koruma olduğu gibi kalır
  function fillTemplate(zip,R){
    var rd=function(n){var f=zip.file(n);if(!f)throw new Error('Şablon bozuk: '+n+' yok.');return f.async('string')};
    return Promise.all([rd('xl/workbook.xml'),rd('xl/_rels/workbook.xml.rels'),rd('xl/sharedStrings.xml')]).then(function(a){
      var sh=(a[0].match(/<sheet [^>]*>/g)||[]).filter(function(t){return /name="Veri"/.test(t)})[0];if(!sh)throw new Error('Şablonda "Veri" sayfası yok.');
      var id=sh.match(/r:id="([^"]+)"/)[1],rel=(a[1].match(/<Relationship [^>]*>/g)||[]).filter(function(t){return t.indexOf('Id="'+id+'"')>=0})[0];
      var path='xl/'+rel.match(/Target="([^"]+)"/)[1].replace(/^\/?xl\//,'').replace(/^\//,'');
      var islem={};(a[2].match(/<si>[\s\S]*?<\/si>/g)||[]).forEach(function(si){var t=xun((si.match(/<t[^>]*>([\s\S]*?)<\/t>/g)||[]).map(function(x){return x.replace(/<[^>]+>/g,'')}).join(''));var m=t.match(/^(\d{3}) - /);if(m&&!islem[m[1]])islem[m[1]]=t});
      return rd(path).then(function(x){
        var st={};(x.match(/<col [^>]*>/g)||[]).forEach(function(t){var mn=+t.match(/min="(\d+)"/)[1],mx=+t.match(/max="(\d+)"/)[1],s=(t.match(/style="(\d+)"/)||[])[1];for(var i=mn;i<=mx;i++)if(s)st[i]=s});
        var miss=R.bdp.filter(function(b){return !islem[b.kod]}).map(function(b){return b.kod});
        if(miss.length)throw new Error('Şablonda şu işlem türü kodları yok: '+miss.filter(function(v,i,s){return s.indexOf(v)===i}).join(', '));
        var COL='ABCDEFGHI',rows='';
        R.bdp.forEach(function(b,i){var r=i+2,t=b.yd?'':idType(b.vkn),ki=kodInfo(b.kod)||{};
          var v=[islem[b.kod],b.yd?'Yurtdışına Yapılan Ödemeler':(ki.odeme&&!/YURT/.test(fold(ki.odeme))?ki.odeme:'KDV Genel Uygulama Tebliği Gereği Yapılan Ödemeler'),b.unvan||'',t==='TC'?b.vkn:'',t==='VKN'?b.vkn:'',b.yd?'11111111111':'',r2(b.matrah),'%'+b.kdv,b.tev===10?'':b.tev+'/10'];
          rows+='<row r="'+r+'" spans="1:9">'+v.map(function(val,j){if(val===''||val==null)return '';var ref=COL[j]+r,s=st[j+1]?' s="'+st[j+1]+'"':'';
            return j===6?'<c r="'+ref+'"'+s+'><v>'+val+'</v></c>':'<c r="'+ref+'"'+s+' t="inlineStr"><is><t xml:space="preserve">'+xesc(val)+'</t></is></c>'}).join('')+'</row>'});
        var a1=x.indexOf('<sheetData'),b1=x.indexOf('</sheetData>');
        var row1=(x.slice(a1,b1).match(/<row r="1"[\s\S]*?<\/row>/)||[''])[0];
        x=x.slice(0,a1)+'<sheetData>'+row1+rows+x.slice(b1);
        x=x.replace(/<dimension ref="[^"]*"\/>/,'<dimension ref="A1:I'+(R.bdp.length+1)+'"/>');
        zip.file(path,x);return zip;
      });
    });
  }
  function downloadBildirim(msg){
    var R=ST.R;if(gate(R))return;msg.textContent='Hazırlanıyor…';
    loadJs(JSZIP_URL,'JSZip').then(function(){return ST.tpl||fetch('data/ref/kdv2-bildirim-sablon.xlsx',{cache:'no-cache'}).then(function(r){if(!r.ok)throw new Error('Şablon yüklenemedi.');return r.arrayBuffer()})})
      .then(function(buf){return window.JSZip.loadAsync(buf)}).then(function(z){return fillTemplate(z,R)})
      .then(function(z){return z.generateAsync({type:'blob',compression:'DEFLATE',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})})
      .then(function(blob){var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='EK_KDV_KESINTISI_YAPILANLARA_AIT_BILDIRIM_2-'+new Date().toISOString().slice(0,10)+'.xlsx';document.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove()},1000);msg.textContent='İndirildi: '+R.bdp.length+' satır, '+tl(R.total)+' tevkifat. Şablonun diğer sayfaları değiştirilmedi.'})
      .catch(function(e){msg.textContent='⚠️ '+(e&&e.message?e.message:'Dosya hazırlanamadı.')});
  }

  /* ---------- ekran ---------- */
  function mount(main,headHtml){
    if(window.Bilanco&&window.Bilanco.ensureStyle)window.Bilanco.ensureStyle();
    main.innerHTML=headHtml+
      '<label class="blc-drop" id="k2Drop" for="k2File"><b>🧾 E-fatura, e-arşiv ve 360 muavin dosyalarını seç ya da bırak</b><span>Birden fazla Excel seçebilirsin; hepsi tek dosyada ayrı sayfalar olarak da olur. GİB bildirim şablonunu da eklersen fark yoksa o şablon doldurulur.</span></label>'+
      '<input type="file" id="k2File" accept=".xlsx,.xls,.xlsm,.csv" multiple hidden>'+
      '<p class="blc-priv">🔒 Dosyalar yalnız bu cihazda okunur; gönderilmez, kaydedilmez.</p><div id="k2Out"></div>';
    var drop=main.querySelector('#k2Drop'),inp=main.querySelector('#k2File'),out=main.querySelector('#k2Out');
    function handle(files){
      if(!files||!files.length)return;out.innerHTML='<div class="empty">Okunuyor… (dosyalar cihazından çıkmıyor)</div>';
      (K?Promise.resolve(K):fetch('data/ref/kdv2-kodlar.json',{cache:'no-cache'}).then(function(r){return r.json()})).then(function(j){K=j;return readFiles(files)}).then(function(books){
        var tpl=books.filter(function(B){return isTpl(B.wb)})[0],sheets=toSheets(books);
        if(!sheets.length)throw new Error('Dosyada tablo bulunamadı.');
        ST={sheets:analyze(sheets),ov:{},map:{},tpl:tpl?tpl.buf:null};
        run(out);
      }).catch(function(e){out.innerHTML='<div class="empty">'+esc(e&&e.message?e.message:'Dosya okunamadı.')+'</div>'}).then(function(){inp.value=''});
    }
    inp.addEventListener('change',function(){handle(inp.files)});
    ['dragenter','dragover'].forEach(function(t){drop.addEventListener(t,function(e){e.preventDefault();drop.classList.add('on')})});
    ['dragleave','drop'].forEach(function(t){drop.addEventListener(t,function(e){e.preventDefault();drop.classList.remove('on')})});
    drop.addEventListener('drop',function(e){handle(e.dataTransfer.files)});
    out.addEventListener('change',function(e){if(!ST)return;var s=e.target.closest('.k2-map');if(s){ST.map[s.getAttribute('data-t')].kod=s.value;run(out);return}
      var r=e.target.closest('.k2-role');if(r){var i=+r.getAttribute('data-s');(ST.ov[i]=ST.ov[i]||{}).role=r.value;run(out);return}
      var c=e.target.closest('.k2-col');if(c){var j=+c.getAttribute('data-s'),o=ST.ov[j]=ST.ov[j]||{};o.cols=o.cols||{};o.cols[c.getAttribute('data-f')]=+c.value;run(out)}});
    out.addEventListener('click',function(e){if(ST&&ST.R&&e.target.closest('#k2X'))download();if(ST&&ST.R&&ST.R.mt&&e.target.closest('#k2T'))downloadTalep();if(ST&&ST.R&&e.target.closest('#k2B'))downloadBildirim(out.querySelector('#k2BMsg'))});
  }
  window.KDV2={mount:mount,_core:{parseTur:parseTur,guessKod:guessKod},
    _fill:function(zip){return fillTemplate(zip,ST.R)},_gate:function(){return gate(ST.R)},
    _test:function(books,kodlar,ov){K=kodlar;ST={sheets:analyze(toSheets(books)),ov:ov||{},map:{}};var err=pipe();if(err)return {err:err,panel:panel(),sheets:ST.sheets.map(function(s){return {name:s.name,role:s.r,c:s.c}})};var R=compute();ST.R=R;var o={innerHTML:''};render(o);R.html=o.innerHTML;R.sheets=ST.sheets.map(function(s){return {name:s.name,role:s.r,c:s.c,how:Object.keys(s.d).reduce(function(o,f){o[f]=s.d[f].how;return o},{})}});return R}};
})();
