/* Esnabız · Bilanço okuma
   Dosya yalnız tarayıcıda okunur; hiçbir yere gönderilmez, kaydedilmez.
   Excel/CSV: SheetJS · PDF: pdf.js (yalnız bu ekran açılınca yüklenir). */
(function(){
  'use strict';
  var XLSX_URL='https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  var PDF_URL='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
  var PDF_WORKER='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

  /* ---------- yardımcılar ---------- */
  function esc(s){return String(s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})}
  function fold(s){return String(s).toLocaleUpperCase('tr-TR').replace(/[İI]/g,'I').replace(/Ş/g,'S').replace(/Ğ/g,'G').replace(/Ü/g,'U').replace(/Ö/g,'O').replace(/Ç/g,'C').replace(/[ÂÀÁ]/g,'A').replace(/[ÎÌÍ]/g,'I').replace(/[ÛÙÚ]/g,'U').replace(/[^A-Z0-9 ]+/g,' ').replace(/\s+/g,' ').trim()}
  function tl(v){return v==null||isNaN(v)?'—':v.toLocaleString('tr-TR',{minimumFractionDigits:0,maximumFractionDigits:0})+' TL'}
  function kat(v){return v==null||!isFinite(v)?'—':v.toLocaleString('tr-TR',{minimumFractionDigits:2,maximumFractionDigits:2})+' kat'}
  function yuzde(v){return v==null||!isFinite(v)?'—':'%'+(v*100).toLocaleString('tr-TR',{minimumFractionDigits:1,maximumFractionDigits:1})}
  function lib(src){return new Promise(function(ok,no){if(document.querySelector('script[src="'+src+'"]'))return ok();var s=document.createElement('script');s.src=src;s.onload=ok;s.onerror=function(){no(new Error('Kütüphane yüklenemedi. İnternet bağlantını kontrol et.'))};document.head.appendChild(s)})}

  /* ---------- sayı okuma ---------- */
  var LOCALE='tr';
  var AMT=/^\(?[-−]?\d[\d.,]*\)?$/;
  function isAmount(w){
    if(!AMT.test(w))return false;
    var d=w.replace(/[^\d]/g,'');
    // 3 haneli hesap kodu, dipnot no, roma rakamı vb. tutar sayılmaz
    return /[.,]/.test(w)||d.length>=4||w==='0';
  }
  function pn(w){
    var s=String(w).trim(),neg=/^\(.*\)$/.test(s)||/^[-−]/.test(s),v;
    s=s.replace(/[()\-−\s]/g,'');
    if(LOCALE==='en'){v=+s.replace(/,/g,'')}
    else if(/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)||/^\d+,\d+$/.test(s)){v=+s.replace(/\./g,'').replace(',','.')}
    else if(/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)){v=+s.replace(/,/g,'')}
    else{v=+s.replace(',','.')}
    return isNaN(v)?null:(neg?-v:v);
  }
  function detectLocale(text){
    var tr=(text.match(/\d\.\d{3},\d{2}\b/g)||[]).length,en=(text.match(/\d,\d{3}\.\d{2}\b/g)||[]).length;
    LOCALE=en>tr?'en':'tr';
  }

  /* Bir satırı (yan yana aktif/pasif olabilir) "metin + tutarlar" parçalarına ayırır */
  function segments(tokens){
    var out=[],cur=null;
    tokens.forEach(function(t){
      if(t.n!=null){if(!cur)cur={label:'',nums:[]};cur.nums.push(t.n);return}
      var w=String(t.t||'').trim();if(!w)return;
      if(!cur||cur.nums.length){cur={label:'',nums:[]};out.push(cur)}
      cur.label+=(cur.label?' ':'')+w;
    });
    if(cur&&out.indexOf(cur)<0&&cur.label)out.push(cur);
    return out.filter(function(s){return s.label});
  }
  function wordsToTokens(str){
    return String(str).split(/\s+/).filter(Boolean).map(function(w){return isAmount(w)?{n:pn(w)}:{t:w}});
  }

  /* ---------- dosya → satırlar ---------- */
  function readExcel(buf){
    return lib(XLSX_URL).then(function(){
      var wb=window.XLSX.read(buf,{type:'array'}),rows=[],sample='';
      wb.SheetNames.forEach(function(n){
        window.XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:null}).forEach(function(r){
          r.forEach(function(c){if(typeof c==='string')sample+=c+' '});
        });
      });
      detectLocale(sample);
      wb.SheetNames.forEach(function(n){
        window.XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:null}).forEach(function(r){
          var tk=[],seenText=false;
          r.forEach(function(c,i){
            if(c==null||c==='')return;
            if(typeof c==='number'){
              // satır başındaki hesap kodu (100, 120, 590…) tutar değildir
              if(!seenText&&Number.isInteger(c)&&c>0&&c<1000){tk.push({t:String(c)});return}
              tk.push({n:c});return;
            }
            var s=String(c).trim();
            if(isAmount(s)){tk.push({n:pn(s)})}
            else{seenText=true;wordsToTokens(s).forEach(function(x){tk.push(x)})}
          });
          segments(tk).forEach(function(s){rows.push(s)});
        });
      });
      return rows;
    });
  }
  function groupPdfItems(items){
    // items: [{str,x,y}] → satırlar (y'ye göre), her satırda x sırası
    var lines=[];
    items.filter(function(i){return i.str&&i.str.trim()}).sort(function(a,b){return b.y-a.y||a.x-b.x}).forEach(function(it){
      var L=lines.length?lines[lines.length-1]:null;
      if(L&&Math.abs(L.y-it.y)<=3){L.items.push(it)}else{lines.push({y:it.y,items:[it]})}
    });
    return lines.map(function(L){return L.items.sort(function(a,b){return a.x-b.x}).map(function(i){return i.str}).join(' ')});
  }
  function readPdf(buf){
    return lib(PDF_URL).then(function(){
      var pdfjs=window.pdfjsLib;pdfjs.GlobalWorkerOptions.workerSrc=PDF_WORKER;
      return pdfjs.getDocument({data:buf}).promise;
    }).then(function(doc){
      var ps=[];for(var p=1;p<=doc.numPages;p++)ps.push(doc.getPage(p).then(function(pg){return pg.getTextContent()}));
      return Promise.all(ps);
    }).then(function(pages){
      var lines=[];
      pages.forEach(function(tc){
        groupPdfItems(tc.items.map(function(i){return {str:i.str,x:i.transform[4],y:i.transform[5]}})).forEach(function(l){lines.push(l)});
      });
      var all=lines.join('\n');
      if(all.replace(/\s/g,'').length<40)throw new Error('Bu PDF\'te okunabilir metin yok (taranmış görüntü olabilir). e-Beyanname PDF\'ini ya da Excel dosyasını yükle.');
      detectLocale(all);
      var rows=[];lines.forEach(function(l){segments(wordsToTokens(l)).forEach(function(s){rows.push(s)})});
      return rows;
    });
  }

  /* ---------- kalemleri bulma ---------- */
  // Sıra önemli: bir satır ilk eşleşen kalıba aittir (o kalem dolu olsa bile).
  var KEYS=[
    ['donen','Dönen varlıklar',/DONEN VARLIK/],
    ['duran','Duran varlıklar',/DURAN VARLIK/],
    ['aktif','Aktif (varlıklar) toplamı',/AKTIF.*TOPLAM|VARLIKLAR TOPLAM|TOPLAM VARLIK|TOPLAM AKTIF/],
    ['kvyk','Kısa vadeli yabancı kaynaklar',/KISA VADELI (YABANCI KAYNAK|YUKUMLULUK)/],
    ['uvyk','Uzun vadeli yabancı kaynaklar',/UZUN VADELI (YABANCI KAYNAK|YUKUMLULUK)/],
    ['ozk','Özkaynaklar',/\bOZ ?KAYNAK/,/YUKUMLULUK|PASIF|YABANCI/],
    ['pasif','Pasif (kaynaklar) toplamı',/PASIF.*TOPLAM|KAYNAKLAR TOPLAM|TOPLAM KAYNAK|YUKUMLULUKLER TOPLAM|TOPLAM PASIF/],
    ['hazir','Hazır değerler',/HAZIR DEGER|NAKIT VE NAKIT BENZER/],
    ['supheliK','Şüpheli alacak karşılığı',/SUPHELI .*KARSILIG/],
    ['supheli','Şüpheli ticari alacaklar',/SUPHELI .*ALACAK/],
    ['alacak','Ticari alacaklar',/TICARI ALACAK/],
    ['ortak','Ortaklardan alacaklar',/ORTAKLARDAN ALACAK/],
    ['stokK','Stok değer düşüklüğü karşılığı',/STOK DEGER DUSUKLUG/],
    ['gecmis','Geçmiş yıllar zararları',/GECMIS YIL.*ZARAR/],
    ['iade','Satış indirimleri / iadeler',/SATIS(TAN)? INDIRIM|SATISTAN IADE/],
    ['smm','Satışların maliyeti',/SATISLARIN MALIYETI|SATIS MALIYETI|SATILAN .*MALIYETI/],
    ['pazarlama','Pazarlama, satış ve dağıtım giderleri',/PAZARLAMA/],
    ['genel','Genel yönetim giderleri',/GENEL YONETIM/],
    ['fgider','Faaliyet giderleri',/FAALIYET GIDERLERI/],
    ['finansman','Finansman giderleri',/FINANSMAN GIDER/],
    ['olagandisi','Olağandışı gider ve zararlar',/OLAGANDISI GIDER/],
    ['digerGider','Diğer olağan gider ve zararlar (kur farkı vb.)',/OLAGAN GIDER|DIGER FAALIYETLERDEN .*GIDER|ESAS FAALIYETLERDEN DIGER GIDER/],
    ['stok','Stoklar',/\bSTOKLAR\b/],
    ['mali','Mali borçlar (ilk görünen, genelde kısa vade)',/MALI BORC/],
    ['borc','Ticari borçlar (ilk görünen, genelde kısa vade)',/TICARI BORC/],
    ['sermaye','Sermaye',/^(A )?(ODENMIS )?SERMAYE\b|^\d{3} SERMAYE\b/],
    ['netkar','Dönem net kârı / zararı',/DONEM NET (KARI|ZARARI)|NET DONEM (KARI|ZARARI)/],
    ['satis','Net satışlar / hasılat',/NET SATIS|^HASILAT|\bHASILAT\b/],
    ['brut','Brüt satış kârı',/BRUT (SATIS )?KAR/],
    ['faaliyet','Faaliyet kârı',/FAALIYET KAR/]
  ];
  var LABELS={};KEYS.forEach(function(k){LABELS[k[0]]=k[1]});

  function extract(rows){
    var f={},net={kar:null,zarar:null,veya:null};
    rows.forEach(function(r){
      if(!r.nums.length)return;
      var L=fold(r.label);
      for(var i=0;i<KEYS.length;i++){
        var k=KEYS[i];
        if(!k[2].test(L)||(k[3]&&k[3].test(L)))continue;
        var v={c:r.nums[0],p:r.nums.length>1?r.nums[1]:null};
        if(k[0]==='netkar'){
          var slot=/VEYA/.test(L)?'veya':(/ZARAR/.test(L)&&!/KARI/.test(L))?'zarar':'kar';
          if(!net[slot])net[slot]=v;
        }else if(!f[k[0]]){f[k[0]]=v}
        break;
      }
    });
    if(net.veya)f.netkar=net.veya;
    else if(net.kar||net.zarar){
      var a=net.kar||{c:0,p:0},b=net.zarar||{c:0,p:0};
      f.netkar={c:Math.abs(a.c||0)-Math.abs(b.c||0),p:(a.p==null&&b.p==null)?null:Math.abs(a.p||0)-Math.abs(b.p||0)};
    }
    return f;
  }

  /* ---------- analiz ---------- */
  function g(f,k,per){return f[k]&&f[k][per]!=null?f[k][per]:null}
  function fill(f){
    ['c','p'].forEach(function(per){
      function set(k,v){if(v!=null&&isFinite(v)){f[k]=f[k]||{c:null,p:null};f[k][per]=v}}
      if(g(f,'aktif',per)==null&&g(f,'donen',per)!=null&&g(f,'duran',per)!=null)set('aktif',g(f,'donen',per)+g(f,'duran',per));
      if(g(f,'duran',per)==null&&g(f,'aktif',per)!=null&&g(f,'donen',per)!=null)set('duran',g(f,'aktif',per)-g(f,'donen',per));
      if(g(f,'pasif',per)==null&&g(f,'kvyk',per)!=null&&g(f,'uvyk',per)!=null&&g(f,'ozk',per)!=null)set('pasif',g(f,'kvyk',per)+g(f,'uvyk',per)+g(f,'ozk',per));
      if(g(f,'pasif',per)==null&&g(f,'aktif',per)!=null)set('pasif',g(f,'aktif',per));
      if(g(f,'ozk',per)==null&&g(f,'pasif',per)!=null&&g(f,'kvyk',per)!=null&&g(f,'uvyk',per)!=null)set('ozk',g(f,'pasif',per)-g(f,'kvyk',per)-g(f,'uvyk',per));
      if(g(f,'uvyk',per)==null&&g(f,'pasif',per)!=null&&g(f,'kvyk',per)!=null&&g(f,'ozk',per)!=null)set('uvyk',g(f,'pasif',per)-g(f,'kvyk',per)-g(f,'ozk',per));
    });
    return f;
  }
  function div(a,b){return a==null||b==null||b===0?null:a/b}
  function A(f,k,per){var v=g(f,k,per||'c');return v==null?null:Math.abs(v)}

  /* Nerede para kaybediyorsun: doğrudan kayıplar (TL) + paranın bağlandığı yerler */
  function losses(f){
    var sa=A(f,'satis'),smm=A(f,'smm'),fk=g(f,'faaliyet','c'),items=[],tied=[];
    function pct(v){return sa?' — satışın '+yuzde(v/sa):''}
    function add(v,t){if(v!=null&&v>0)items.push({v:v,t:t})}
    add(A(f,'iade'),'Satış indirimleri ve iadeler: '+tl(A(f,'iade'))+pct(A(f,'iade'))+'. Satış yapıp parasını iskonto/iade ile geri veriyorsun; iade sebeplerini ve iskonto politikasını gözden geçir.');
    if(sa&&smm&&(sa-smm)/sa<0.2){var bm=(sa-smm)/sa;add(smm,'Satışların maliyeti: '+tl(smm)+pct(smm)+' (brüt marj '+yuzde(bm)+'). '+(bm<0?'Malı maliyetinin altında satıyorsun.':'Brüt marj ince; alış fiyatlarını ya da satış fiyatını gözden geçir.'))}
    var pz=A(f,'pazarlama'),gy=A(f,'genel'),fg=A(f,'fgider');if(fg==null&&(pz!=null||gy!=null))fg=(pz||0)+(gy||0);
    if(fg)add(fg,'Faaliyet giderleri: '+tl(fg)+pct(fg)+(pz!=null||gy!=null?' (pazarlama '+tl(pz)+', genel yönetim '+tl(gy)+')':'')+'. '+(sa&&fg/sa>0.25?'Satışa göre ağır; kira, personel ve sabit giderlere bak.':'Gider kalemlerinin en büyüğünden başlayarak kontrol et.'));
    var fn=A(f,'finansman');if(fn)add(fn,'Finansman (faiz) giderleri: '+tl(fn)+pct(fn)+'. '+(fk!=null&&fk>0?(fn>fk?'Faaliyet kârın ('+tl(fk)+') faizi karşılamıyor: işin kârını bankaya veriyorsun.':'Faiz, faaliyet kârının '+yuzde(fn/fk)+'\'ini yiyor.'):'Borç yapısını ve vadeleri gözden geçir.'));
    add(A(f,'digerGider'),'Diğer olağan gider ve zararlar (kur farkı, reeskont vb.): '+tl(A(f,'digerGider'))+pct(A(f,'digerGider'))+'. Döviz borcu varsa kur riskini kontrol et.');
    add(A(f,'olagandisi'),'Olağandışı gider ve zararlar: '+tl(A(f,'olagandisi'))+'. Tek seferlik mi, tekrarlıyor mu ayır.');
    var sp=A(f,'supheli')||A(f,'supheliK');add(sp,'Şüpheli (tahsil edilemeyen) alacaklar: '+tl(sp)+'. Sattığın malın parasını alamamışsın; vadeli satışta teminat ve limit uygula.');
    add(A(f,'stokK'),'Stok değer düşüklüğü: '+tl(A(f,'stokK'))+'. Bekleyen/bozulan stok para kaybettiriyor.');
    var nk=g(f,'netkar','c');if(nk!=null&&nk<0)add(-nk,'Dönem net zararı: '+tl(-nk)+'. Yukarıdaki kalemler bu zararın kaynağı.');
    add(A(f,'gecmis'),'Geçmiş yıllardan birikmiş zarar: '+tl(A(f,'gecmis'))+'. Özkaynağı aşındırıyor.');
    items.sort(function(a,b){return b.v-a.v});
    // paranın bağlandığı yerler (kayıp değil ama maliyetli)
    var al=A(f,'alacak'),st=A(f,'stok'),hz=A(f,'hazir'),ak=A(f,'aktif');
    if(al&&sa){var dso=al/sa*365;tied.push('Alacak tahsil süresi yaklaşık '+Math.round(dso)+' gün ('+tl(al)+' müşteride). '+(dso>60?'Uzun: yüksek enflasyonda geç tahsil edilen para değer kaybeder.':'Makul.'))}
    if(st&&smm){var dio=st/smm*365;tied.push('Stok bekleme süresi yaklaşık '+Math.round(dio)+' gün ('+tl(st)+' rafta). '+(dio>90?'Uzun: paran stokta bağlı.':'Makul.'))}
    var oa=A(f,'ortak');if(oa)tied.push('Ortaklardan alacak '+tl(oa)+': şirketten çekilen para. Adat faizi hesaplanmazsa vergi riski doğar.');
    if(hz&&ak&&hz/ak>0.25)tied.push('Varlıkların '+yuzde(hz/ak)+'\'i nakitte. Faizsiz bekleyen TL enflasyonda erir; vadeli hesap/nemalandırma değerlendir.');
    return {items:items,tied:tied};
  }
  function ratios(f,per){
    var d=g(f,'donen',per),kv=g(f,'kvyk',per),uv=g(f,'uvyk',per),st=g(f,'stok',per)||0,hz=g(f,'hazir',per),ak=g(f,'aktif',per),oz=g(f,'ozk',per),nk=g(f,'netkar',per),sa=g(f,'satis',per);
    var borc=kv!=null?kv+(uv||0):null;
    return {
      cari:div(d,kv),
      asit:d==null?null:div(d-st,kv),
      nakit:div(hz,kv),
      kaldirac:div(borc,ak),
      ozkOran:div(oz,ak),
      borcOzk:oz!=null&&oz>0?div(borc,oz):null,
      netMarj:div(nk,sa),
      roe:oz!=null&&oz>0?div(nk,oz):null,
      roa:div(nk,ak),
      isletme:d!=null&&kv!=null?d-kv:null
    };
  }
  function ch(a,b){return a==null||b==null||b===0?null:(a-b)/Math.abs(b)}

  function comments(f){
    var r=ratios(f,'c'),rp=ratios(f,'p'),out=[],warn=[];
    function trend(cur,prev,better){if(cur==null||prev==null)return '';var up=cur>prev;return ' (önceki dönem '+kat(prev).replace(' kat','')+'; '+(up===better?'iyileşmiş':'kötüleşmiş')+')'}
    var ak=g(f,'aktif','c'),ps=g(f,'pasif','c');
    if(ak!=null&&ps!=null&&Math.abs(ak-ps)>Math.max(1,Math.abs(ak)*0.005))warn.push('Aktif toplamı ('+tl(ak)+') ile pasif toplamı ('+tl(ps)+') tutmuyor. Okunan değerleri aşağıdaki tablodan kontrol et.');
    var miss=['donen','kvyk','aktif','ozk'].filter(function(k){return g(f,k,'c')==null}).map(function(k){return LABELS[k]});
    if(miss.length)warn.push('Bulunamadı: '+miss.join(', ')+'. Değeri tabloya elle girersen özet yeniden hesaplanır.');

    if(r.cari!=null)out.push({lv:r.cari>=1.5?'iyi':r.cari>=1?'orta':'kotu',t:'Likidite: kısa vadeli borçlar dönen varlıklarla '+kat(r.cari)+' karşılanıyor — '+(r.cari>=1.5?'rahat.':r.cari>=1?'sınırda; tahsilat gecikirse sıkışma olur.':'risk: kısa vadeli borç dönen varlıktan fazla.')+trend(r.cari,rp.cari,true)});
    if(r.asit!=null&&g(f,'stok','c')!=null)out.push({lv:r.asit>=1?'iyi':r.asit>=0.7?'orta':'kotu',t:'Stok hariç (asit-test) oran '+kat(r.asit)+' — '+(r.asit>=1?'stok satılmadan da borç ödenebiliyor.':r.asit>=0.7?'ödemeler kısmen stok satışına bağlı.':'ödemeler büyük ölçüde stok satışına bağlı.')});
    if(r.nakit!=null)out.push({lv:r.nakit>=0.2?'iyi':'orta',t:'Nakit oranı '+kat(r.nakit)+' — '+(r.nakit>=0.2?'kasada/bankada yeterli tampon var.':'eldeki nakit kısa vadeli borcun %20\'sinin altında; nakit tamponu ince.')});
    if(r.isletme!=null)out.push({lv:r.isletme>=0?'iyi':'kotu',t:'Net işletme sermayesi '+tl(r.isletme)+(r.isletme>=0?' (pozitif).':' (negatif: dönen varlıklar kısa vadeli borcu karşılamıyor).')});
    if(r.kaldirac!=null)out.push({lv:r.kaldirac<=0.5?'iyi':r.kaldirac<=0.7?'orta':'kotu',t:'Borçluluk: varlıkların '+yuzde(r.kaldirac)+'\'i borçla finanse ediliyor — '+(r.kaldirac<=0.5?'düşük.':r.kaldirac<=0.7?'orta.':'yüksek; yeni kredi almak zorlaşır.')+(rp.kaldirac!=null?' (önceki dönem '+yuzde(rp.kaldirac)+')':'')});
    var oz=g(f,'ozk','c'),se=g(f,'sermaye','c');
    if(oz!=null&&oz<0)out.push({lv:'kotu',t:'Özkaynak eksi ('+tl(oz)+'): borçlar varlıkları aşıyor; borca batıklık şüphesi (TTK 376/3). Mali müşavirle hemen değerlendir.'});
    else if(oz!=null&&se!=null&&se>0){
      if(oz<se/3)out.push({lv:'kotu',t:'Özkaynak sermayenin üçte birinin altında: sermayenin üçte ikisi karşılıksız kalmış olabilir (TTK 376/2 — sermaye tamamlama/azaltma gündemi).'});
      else if(oz<se/2)out.push({lv:'orta',t:'Özkaynak sermayenin yarısının altında: sermayenin yarısı karşılıksız kalmış olabilir (TTK 376/1 — genel kurul gündemi).'});
    }
    var nk=g(f,'netkar','c');
    if(nk!=null)out.push({lv:nk>0?'iyi':'kotu',t:'Dönem '+(nk>=0?'kârı ':'zararı ')+tl(Math.abs(nk))+(g(f,'netkar','p')!=null?' (önceki dönem '+(g(f,'netkar','p')>=0?'kârı ':'zararı ')+tl(Math.abs(g(f,'netkar','p')))+')':'')+'.'});
    if(r.netMarj!=null)out.push({lv:r.netMarj>=0.05?'iyi':r.netMarj>=0?'orta':'kotu',t:'Net kâr marjı '+yuzde(r.netMarj)+': her 100 TL satışta '+Math.abs(r.netMarj*100).toLocaleString('tr-TR',{maximumFractionDigits:1})+(r.netMarj>=0?' TL net kâr kalıyor.':' TL zarar ediliyor.')});
    if(r.roe!=null)out.push({lv:r.roe>=0.2?'iyi':r.roe>=0?'orta':'kotu',t:'Özkaynak kârlılığı '+yuzde(r.roe)+' — yüksek enflasyon döneminde tek başına değil, enflasyonla birlikte yorumla.'});
    var ca=ch(g(f,'aktif','c'),g(f,'aktif','p'));
    if(ca!=null)out.push({lv:'bilgi',t:'Aktif büyüklüğü önceki döneme göre '+yuzde(ca)+' '+(ca>=0?'arttı':'azaldı')+'.'});
    var cs=ch(g(f,'satis','c'),g(f,'satis','p'));
    if(cs!=null)out.push({lv:'bilgi',t:'Satışlar önceki döneme göre '+yuzde(cs)+' '+(cs>=0?'arttı':'azaldı')+'.'});
    return {out:out,warn:warn,r:r,rp:rp};
  }

  /* ---------- çıktı ---------- */
  var ORDER=['donen','hazir','alacak','supheli','supheliK','ortak','stok','stokK','duran','aktif','kvyk','mali','borc','uvyk','ozk','sermaye','gecmis','pasif','satis','iade','smm','brut','pazarlama','genel','fgider','faaliyet','digerGider','finansman','olagandisi','netkar'];
  function lossHtml(f){
    var L=losses(f);
    var h='<h2 class="sh">Nerede para kaybediyorsun</h2>';
    h+=L.items.length?'<ol class="blc-list blc-loss">'+L.items.map(function(o){return '<li><span class="blc-dot" style="background:#B42318"></span>'+esc(o.t)+'</li>'}).join('')+'</ol>':'<p class="src">Dosyada gider/zarar kalemi bulunamadı. Gelir tablosu da dosyadaysa gider kalemleri burada büyükten küçüğe listelenir.</p>';
    if(L.tied.length)h+='<h2 class="sh">Paranın bağlandığı yerler</h2><ul class="blc-list">'+L.tied.map(function(t){return '<li><span class="blc-dot" style="background:#C4570A"></span>'+esc(t)+(t.indexOf('Ortaklardan alacak')===0?' <a href="#adat">Adat hesapla →</a>':'')+'</li>'}).join('')+'</ul>';
    return h;
  }
  var RATIO_ROWS=[['cari','Cari oran',kat],['asit','Asit-test oranı',kat],['nakit','Nakit oranı',kat],['kaldirac','Toplam borç / aktif',yuzde],['ozkOran','Özkaynak / aktif',yuzde],['borcOzk','Toplam borç / özkaynak',kat],['netMarj','Net kâr marjı',yuzde],['roe','Özkaynak kârlılığı',yuzde],['roa','Aktif kârlılığı',yuzde]];
  var DOT={iyi:'#2E9C84',orta:'#C4570A',kotu:'#B42318',bilgi:'#5B8DEF'};

  function reportHtml(f,name,standalone){
    var c=comments(f),hasP=ORDER.some(function(k){return g(f,k,'p')!=null});
    var h='';
    if(c.warn.length)h+='<div class="blc-warn">'+c.warn.map(function(w){return '<p>⚠️ '+esc(w)+'</p>'}).join('')+'</div>';
    h+='<h2 class="sh">Özet</h2><ul class="blc-list">'+(c.out.length?c.out.map(function(o){return '<li><span class="blc-dot" style="background:'+DOT[o.lv]+'"></span>'+esc(o.t)+'</li>'}).join(''):'<li>Yorum için yeterli kalem bulunamadı.</li>')+'</ul>';
    h+=lossHtml(f);
    h+='<h2 class="sh">Oranlar</h2><div class="tbl"><table><thead><tr><th>Oran</th><th>Cari dönem</th>'+(hasP?'<th>Önceki dönem</th>':'')+'</tr></thead><tbody>'+RATIO_ROWS.filter(function(x){return c.r[x[0]]!=null||c.rp[x[0]]!=null}).map(function(x){return '<tr><td>'+x[1]+'</td><td>'+x[2](c.r[x[0]])+'</td>'+(hasP?'<td>'+x[2](c.rp[x[0]])+'</td>':'')+'</tr>'}).join('')+'</tbody></table></div>';
    h+='<h2 class="sh">Okunan kalemler</h2>'+(standalone?'':'<p class="src">Yanlış ya da eksik okunan değeri düzelt; özet anında yeniden hesaplanır.</p>');
    h+='<div class="tbl"><table><thead><tr><th>Kalem</th><th>Cari dönem</th><th>Önceki dönem</th></tr></thead><tbody>'+ORDER.map(function(k){
      var cv=g(f,k,'c'),pv=g(f,k,'p');
      if(standalone)return (cv==null&&pv==null)?'':'<tr><td>'+LABELS[k]+'</td><td>'+tl(cv)+'</td><td>'+tl(pv)+'</td></tr>';
      return '<tr><td>'+LABELS[k]+'</td><td><input class="blc-in" data-k="'+k+'" data-per="c" inputmode="decimal" value="'+(cv==null?'':cv.toLocaleString('tr-TR',{maximumFractionDigits:2}))+'" placeholder="—" aria-label="'+esc(LABELS[k])+' cari dönem, TL"> TL</td><td><input class="blc-in" data-k="'+k+'" data-per="p" inputmode="decimal" value="'+(pv==null?'':pv.toLocaleString('tr-TR',{maximumFractionDigits:2}))+'" placeholder="—" aria-label="'+esc(LABELS[k])+' önceki dönem, TL"> TL</td></tr>';
    }).join('')+'</tbody></table></div>';
    h+='<p class="src">Otomatik okumadır; resmi işlem öncesi mali müşavirinle doğrula. Kaynak dosya: '+esc(name)+' · dosya cihazdan çıkmadı, kaydedilmedi.</p>';
    return {html:h,c:c};
  }

  function textReport(f,name){
    var c=comments(f),L=[];
    L.push('ESNABIZ · BİLANÇO ÖZETİ');L.push('Dosya: '+name+' · Tarih: '+new Date().toLocaleDateString('tr-TR'));L.push('');
    if(c.warn.length){c.warn.forEach(function(w){L.push('UYARI: '+w)});L.push('')}
    L.push('ÖZET');c.out.forEach(function(o){L.push('- '+o.t)});L.push('');
    var ls=losses(f);
    L.push('NEREDE PARA KAYBEDİYORSUN (büyükten küçüğe)');if(ls.items.length)ls.items.forEach(function(o,i){L.push((i+1)+'. '+o.t)});else L.push('- Gider/zarar kalemi bulunamadı.');L.push('');
    if(ls.tied.length){L.push('PARANIN BAĞLANDIĞI YERLER');ls.tied.forEach(function(t){L.push('- '+t)});L.push('')}
    L.push('ORANLAR (cari / önceki)');RATIO_ROWS.forEach(function(x){if(c.r[x[0]]!=null||c.rp[x[0]]!=null)L.push('- '+x[1]+': '+x[2](c.r[x[0]])+' / '+x[2](c.rp[x[0]]))});L.push('');
    L.push('KALEMLER (cari / önceki)');ORDER.forEach(function(k){if(g(f,k,'c')!=null||g(f,k,'p')!=null)L.push('- '+LABELS[k]+': '+tl(g(f,k,'c'))+' / '+tl(g(f,k,'p')))});L.push('');
    L.push('Otomatik okumadır; resmi işlem öncesi mali müşavirinle doğrula.');
    return L.join('\r\n');
  }

  var REPORT_CSS='body{font-family:Inter,system-ui,sans-serif;color:#13221C;max-width:860px;margin:24px auto;padding:0 16px;line-height:1.5}h1{font-family:"Space Grotesk",sans-serif;margin:0}.sub{color:#3D4D46;margin:4px 0 16px}table{width:100%;border-collapse:collapse;font-size:14px;margin-bottom:8px}th,td{text-align:left;padding:8px 10px;border-bottom:1px solid #E3E7E4}th{color:#3D4D46;background:#FAFBFA}.sh{font-size:16px;margin:22px 0 8px}.src{font-size:12px;color:#3D4D46}'+
    '.blc-list{list-style:none;padding:0;margin:0}.blc-list li{display:flex;gap:10px;align-items:flex-start;padding:8px 0;border-bottom:1px solid #E3E7E4;font-size:14.5px}.blc-dot{flex:0 0 10px;height:10px;border-radius:50%;margin-top:6px}.blc-warn{background:#FDF3E7;color:#7A3E0A;border-radius:10px;padding:10px 14px;font-size:14px}.blc-warn p{margin:4px 0}.noprint button{font:inherit;padding:8px 14px;border-radius:8px;border:0;background:#0E6B5C;color:#fff;cursor:pointer}@media print{.noprint{display:none}}';

  function download(name,mime,content){
    var b=new Blob([content],{type:mime}),u=URL.createObjectURL(b),a=document.createElement('a');
    a.href=u;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(function(){URL.revokeObjectURL(u)},1000);
  }
  function stamp(){return new Date().toISOString().slice(0,10)}

  /* ---------- ekran ---------- */
  var STYLE='.blc-drop{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;background:var(--card);border:2px dashed #9FB0A8;border-radius:14px;padding:30px 18px;text-align:center;cursor:pointer;transition:border-color .15s,background .15s}.blc-drop:hover,.blc-drop.on{border-color:var(--accent);background:#EEF5F3}.blc-drop b{font-size:16px}.blc-drop span{font-size:14px;color:var(--muted)}'+
    '.blc-list{list-style:none;padding:0;margin:0;background:var(--card);border:1px solid var(--line);border-radius:12px}.blc-list li{display:flex;gap:10px;align-items:flex-start;padding:11px 14px;border-bottom:1px solid var(--line);font-size:14.5px;line-height:1.5}.blc-list li:last-child{border-bottom:0}.blc-dot{flex:0 0 10px;height:10px;border-radius:50%;margin-top:6px}'+
    '.blc-warn{background:#FDF3E7;color:#7A3E0A;border-radius:12px;padding:10px 14px;font-size:14px;margin-bottom:6px}.blc-warn p{margin:4px 0}.blc-in{font:inherit;font-size:14px;width:150px;max-width:100%;padding:6px 8px;border:1px solid #B9C3BE;border-radius:8px;text-align:right}.blc-in:focus-visible{outline:3px solid #2E9C84;outline-offset:1px}'+
    '.ad-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:12px}.ad-grid label{display:flex;flex-direction:column;gap:6px;font-size:13px;font-weight:600;color:var(--muted)}.ad-grid input,.ad-grid select{font:inherit;font-size:14px;padding:9px 10px;border:1px solid #B9C3BE;border-radius:8px;min-height:42px;background:#fff;color:var(--ink)}.ad-grid input:disabled{background:#F1F2F0}'+
    '.blc-actions{display:flex;gap:8px;flex-wrap:wrap;margin:16px 0}.blc-actions .btn{flex:0 1 auto}.blc-priv{font-size:13px;color:var(--muted);margin:10px 0 0}';

  function ensureStyle(){if(!document.getElementById('blc-style')){var st=document.createElement('style');st.id='blc-style';st.textContent=STYLE;document.head.appendChild(st)}}
  function mount(main,headHtml){
    ensureStyle();
    main.innerHTML=headHtml+
      '<label class="blc-drop" id="blcDrop" for="blcFile"><b>📄 Bilançoyu seç ya da buraya bırak</b><span>Excel (.xlsx, .xls, .csv) veya PDF · e-Beyanname bilançosu, Tekdüzen ya da TFRS formatı</span></label>'+
      '<input type="file" id="blcFile" accept=".xlsx,.xls,.csv,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv" hidden>'+
      '<p class="blc-priv">🔒 Dosya yalnız bu cihazda, tarayıcının içinde okunur. Sunucuya gönderilmez, kaydedilmez; sayfayı kapatınca bellekten silinir.</p>'+
      '<div id="blcOut"></div>';
    var drop=main.querySelector('#blcDrop'),inp=main.querySelector('#blcFile'),out=main.querySelector('#blcOut'),state=null;

    function draw(){
      var r=reportHtml(state.f,state.name,false);
      out.innerHTML='<div class="blc-actions"><button type="button" class="btn primary" id="blcHtml">⬇ Özeti indir (yazdırılabilir)</button><button type="button" class="btn ghost" id="blcTxt">⬇ Metin olarak indir (.txt)</button></div>'+r.html;
    }
    function handle(file){
      if(!file)return;
      var ext=(file.name.split('.').pop()||'').toLowerCase();
      if(['xlsx','xls','csv','pdf'].indexOf(ext)<0){out.innerHTML='<div class="empty">Yalnız Excel (.xlsx, .xls, .csv) ya da PDF yükleyebilirsin.</div>';return}
      if(file.size>15*1024*1024){out.innerHTML='<div class="empty">Dosya 15 MB\'tan büyük. Yalnız bilanço sayfalarını içeren bir dosya yükle.</div>';return}
      out.innerHTML='<div class="empty">Okunuyor… (dosya cihazından çıkmıyor)</div>';
      var name=file.name;
      file.arrayBuffer().then(function(buf){
        return ext==='pdf'?readPdf(new Uint8Array(buf)):readExcel(new Uint8Array(buf));
      }).then(function(rows){
        var f=fill(extract(rows));
        if(!Object.keys(f).length)throw new Error('Dosyada bilanço kalemi bulunamadı. Dosyanın bilanço (aktif/pasif) içerdiğinden emin ol.');
        state={f:f,name:name};draw();
      }).catch(function(e){out.innerHTML='<div class="empty">'+esc(e&&e.message?e.message:'Dosya okunamadı.')+'</div>'}).then(function(){inp.value=''});
    }
    inp.addEventListener('change',function(){handle(inp.files[0])});
    ['dragenter','dragover'].forEach(function(t){drop.addEventListener(t,function(e){e.preventDefault();drop.classList.add('on')})});
    ['dragleave','drop'].forEach(function(t){drop.addEventListener(t,function(e){e.preventDefault();drop.classList.remove('on')})});
    drop.addEventListener('drop',function(e){handle(e.dataTransfer.files[0])});
    out.addEventListener('change',function(e){
      var i=e.target.closest('.blc-in');if(!i||!state)return;
      var k=i.getAttribute('data-k'),per=i.getAttribute('data-per'),s=i.value.trim(),prev=LOCALE;LOCALE='tr';
      var v=s===''?null:pn(s.replace(/\s|TL/gi,''));LOCALE=prev;
      state.f[k]=state.f[k]||{c:null,p:null};state.f[k][per]=v;draw();
    });
    out.addEventListener('click',function(e){
      if(!state)return;
      if(e.target.closest('#blcHtml')){
        var r=reportHtml(state.f,state.name,true);
        download('Esnabiz-bilanco-ozeti-'+stamp()+'.html','text/html;charset=utf-8','<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Bilanço özeti · Esnabız</title><style>'+REPORT_CSS+'</style></head><body><h1>Bilanço özeti</h1><p class="sub">Esnabız · '+esc(state.name)+' · '+new Date().toLocaleDateString('tr-TR')+'</p><p class="noprint"><button onclick="print()">Yazdır / PDF olarak kaydet</button></p>'+r.html+'</body></html>');
      }
      if(e.target.closest('#blcTxt'))download('Esnabiz-bilanco-ozeti-'+stamp()+'.txt','text/plain;charset=utf-8','﻿'+textReport(state.f,state.name));
    });
  }

  window.Bilanco={mount:mount,ensureStyle:ensureStyle,_core:{segments:segments,wordsToTokens:wordsToTokens,groupPdfItems:groupPdfItems,extract:extract,fill:fill,ratios:ratios,comments:comments,losses:losses,textReport:textReport,pn:pn,detectLocale:detectLocale}};
})();
