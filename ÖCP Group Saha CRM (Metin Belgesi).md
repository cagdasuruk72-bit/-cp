<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>ÖCP Group Saha CRM</title>
  <style>
    :root { --navy:#0f2342; --blue:#1d4ed8; --bg:#f1f5f9; --card:#fff; --line:#cbd5e1; --line-light:#e2e8f0; --text:#0f172a; --muted:#64748b; }
    * { box-sizing:border-box; font-family:system-ui,-apple-system,"Segoe UI",Roboto,sans-serif; }
    body { margin:0; background:var(--bg); color:var(--text); }
    header { background:var(--navy); color:#fff; padding:14px 20px; display:flex; flex-wrap:wrap; gap:12px; justify-content:space-between; align-items:center; }
    .brand strong { font-size:17px; display:block; }
    .brand span { font-size:12px; color:#cbd5e1; }
    .tabs { display:flex; flex-wrap:wrap; gap:8px; }
    .tab { border:1px solid rgba(255,255,255,.3); background:transparent; color:#fff; padding:8px 14px; border-radius:6px; cursor:pointer; font-size:13px; }
    .tab.active { background:#fff; color:var(--navy); font-weight:700; }
    main { max-width:1220px; margin:20px auto; padding:0 16px 48px; }
    .toolbar { display:flex; flex-wrap:wrap; gap:10px; margin-bottom:14px; align-items:center; }
    input,select,textarea,button { padding:9px 12px; border:1px solid var(--line); border-radius:6px; font-size:14px; background:#fff; color:var(--text); }
    button { cursor:pointer; font-weight:500; }
    .btn-primary { background:var(--blue); color:#fff; border-color:var(--blue); font-weight:600; }
    .btn-danger { background:#fee2e2; color:#991b1b; border-color:#fecaca; }
    .card { background:var(--card); border:1px solid var(--line-light); border-radius:8px; overflow-x:auto; box-shadow:0 1px 3px rgba(0,0,0,.05); }
    table { width:100%; border-collapse:collapse; font-size:14px; min-width:720px; }
    th,td { padding:10px 12px; border-bottom:1px solid var(--line-light); text-align:left; vertical-align:top; }
    th { background:#f8fafc; font-size:12px; text-transform:uppercase; color:#334155; }
    tr.row-click { cursor:pointer; }
    tr.row-click:hover { background:#f1f5f9; }
    table.excel-table th,table.excel-table td { border:1px solid #cbd5e1; font-size:13px; }
    table.excel-table th { background:var(--navy); color:#fff; text-transform:none; }
    table.excel-table tfoot td { background:#e2e8f0; font-weight:700; }
    .stats { display:grid; grid-template-columns:repeat(auto-fit,minmax(160px,1fr)); gap:10px; margin-bottom:14px; }
    .stat-box { background:#fff; border:1px solid var(--line-light); border-radius:8px; padding:12px 14px; }
    .stat-box .lbl { font-size:12px; color:var(--muted); }
    .stat-box .val { font-size:22px; font-weight:700; color:var(--navy); margin-top:2px; }
    .plan-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(320px,1fr)); gap:12px; }
    .day-card { background:#fff; border:1px solid var(--line-light); border-radius:8px; padding:14px; display:flex; flex-direction:column; gap:10px; }
    .day-head { display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid var(--line-light); padding-bottom:8px; }
    .visit-row { display:flex; justify-content:space-between; align-items:center; gap:8px; padding:8px 10px; border:1px solid var(--line-light); border-radius:6px; background:#f8fafc; font-size:13px; }
    .badge { display:inline-block; padding:3px 8px; border-radius:999px; font-size:12px; font-weight:600; background:#dbeafe; color:#1e40af; }
    .backdrop { position:fixed; inset:0; background:rgba(15,23,42,.55); display:none; z-index:1000; padding:16px; }
    .backdrop.open { display:flex; }
    .modal-wrap { align-items:center; justify-content:center; }
    .drawer-wrap { justify-content:flex-end; padding:0; }
    .modal { width:100%; max-width:640px; background:#fff; border-radius:10px; padding:20px; display:flex; flex-direction:column; gap:12px; max-height:92vh; overflow-y:auto; }
    .drawer { width:100%; max-width:500px; background:#fff; height:100%; padding:20px; overflow-y:auto; display:flex; flex-direction:column; gap:14px; }
    .grid-2 { display:grid; grid-template-columns:1fr 1fr; gap:10px; }
    .contact-row { display:grid; grid-template-columns:1fr 1fr 1fr 1fr auto; gap:6px; margin-bottom:6px; }
    .log-item { border:1px solid var(--line-light); border-left:4px solid var(--blue); border-radius:6px; padding:10px; margin-bottom:8px; background:#f8fafc; font-size:13px; }
    .muted { color:var(--muted); font-size:12px; }
    .err-msg { color:#b91c1c; font-size:13px; min-height:18px; }
    .hidden { display:none!important; }
    .toast { position:fixed; bottom:20px; left:50%; transform:translateX(-50%); background:#0f172a; color:#fff; padding:10px 18px; border-radius:8px; font-size:13px; display:none; z-index:2000; }
    @media (max-width:680px) { .grid-2,.contact-row { grid-template-columns:1fr; } }
    @media print { header,.toolbar,.no-print { display:none!important; } body { background:#fff; } }
  </style>
</head>
<body>
<header>
  <div class="brand">
    <strong>ÖCP Group Saha CRM</strong>
    <span>Avrupa Yakası & Trakya · Müşteri, Rota & Yönetici Raporu</span>
  </div>
  <div class="tabs">
    <button type="button" class="tab active" id="tabCrm" onclick="switchTab('crm')">Müşteri Listesi</button>
    <button type="button" class="tab" id="tabPlan" onclick="switchTab('plan')">Haftalık Ziyaret Planı</button>
    <button type="button" class="tab" id="tabReport" onclick="switchTab('report')">Yönetici Raporu (Excel)</button>
  </div>
</header>

<main>
  <section id="view-crm">
    <div class="stats" id="statsBar"></div>
    <div class="toolbar">
      <input type="text" id="searchInput" placeholder="Firma, ilçe veya yetkili ara..." oninput="render()" style="flex:1;min-width:200px;">
      <select id="cityFilter" onchange="onFilterCityChange()"><option value="">Tüm İller</option></select>
      <select id="districtFilter" onchange="render()"><option value="">Tüm İlçeler</option></select>
      <button type="button" class="btn-primary" onclick="openAddModal()">+ Yeni Firma Ekle</button>
    </div>
    <div class="card">
      <table>
        <thead>
          <tr><th>Firma Adı</th><th>İl / İlçe</th><th>Tür</th><th>Yetkililer</th><th>Son Durum</th><th>Görüşme</th></tr>
        </thead>
        <tbody id="companyBody"></tbody>
      </table>
    </div>
  </section>

  <section id="view-plan" class="hidden">
    <div class="toolbar">
      <label class="muted">Günlük Hedef:
        <select id="dailyLimit" onchange="buildAutoPlan()">
          <option value="4">4 Ziyaret</option>
          <option value="5" selected>5 Ziyaret</option>
          <option value="6">6 Ziyaret</option>
        </select>
      </label>
      <button type="button" class="btn-primary" onclick="buildAutoPlan()">Otomatik Plan Oluştur (İl Bazlı)</button>
      <button type="button" onclick="copyPlanTsv()">Planı Kopyala (Excel)</button>
      <button type="button" onclick="exportPlanCsv()">Planı CSV İndir</button>
    </div>
    <div class="plan-grid" id="planGrid"></div>
  </section>

  <section id="view-report" class="hidden">
    <div class="toolbar">
      <button type="button" class="btn-primary" onclick="copyReportTsv()">Tabloyu Kopyala (Excel'e Yapıştır)</button>
      <button type="button" onclick="exportReportCsv()">Excel (.csv) İndir</button>
      <button type="button" onclick="exportJsonBackup()">JSON Yedek İndir</button>
      <button type="button" onclick="copyJsonBackup()">Yedek Kopyala</button>
      <button type="button" onclick="document.getElementById('jsonRestoreInput').click()">JSON Yedek Geri Yükle</button>
      <input type="file" id="jsonRestoreInput" accept=".json,application/json" class="hidden" onchange="restoreJsonBackup(event)">
      <button type="button" onclick="window.print()">Yazdır / PDF</button>
    </div>
    <div class="card">
      <table class="excel-table">
        <thead>
          <tr>
            <th>Sıra</th><th>İl</th><th>İlçe</th><th>Firma Adı</th><th>Tür</th>
            <th>Yetkililer (Ünvan / Tel / E-posta)</th><th>Son Tarih</th><th>Son Durum</th><th>Görüşme</th><th>Son Not</th>
          </tr>
        </thead>
        <tbody id="reportBody"></tbody>
        <tfoot id="reportFoot"></tfoot>
      </table>
    </div>
  </section>
</main>

<div class="backdrop modal-wrap" id="addModal" onclick="if(event.target===this) closeAddModal()">
  <div class="modal">
    <div style="display:flex;justify-content:space-between;align-items:center;">
      <h3 style="margin:0;">Yeni Firma Ekle</h3>
      <button type="button" onclick="closeAddModal()">Kapat</button>
    </div>
    <div class="grid-2">
      <input type="text" id="fName" placeholder="Firma Adı *">
      <select id="fType"><option>Tali Bayi</option><option>Cam Balkoncu</option><option>Müteahhit</option><option>Mimarlık / Proje</option></select>
      <select id="fCity" onchange="populateFormDistricts('fCity','fDistrict')"></select>
      <select id="fDistrict"></select>
      <input type="date" id="fDate">
      <select id="fStatus"><option>Ziyaret Edildi</option><option>Numune Bırakıldı</option><option>Çizimciye İletildi</option><option>Anlaşma Aşamasında</option><option>Takip Bekliyor</option></select>
    </div>
    <div>
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;">
        <strong>Yetkili Kişiler</strong>
        <button type="button" onclick="addFormContactRow()">+ Yetkili Ekle</button>
      </div>
      <div id="fContacts"></div>
    </div>
    <textarea id="fNote" rows="2" placeholder="İlk görüşme notu..."></textarea>
    <div class="err-msg" id="fError"></div>
    <div style="display:flex;gap:8px;justify-content:flex-end;">
      <button type="button" onclick="closeAddModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveCompany()">Firmayı Kaydet</button>
    </div>
  </div>
</div>

<div class="backdrop drawer-wrap" id="detailDrawer" onclick="if(event.target===this) closeDrawer()">
  <div class="drawer">
    <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;">
      <div><h3 id="dName" style="margin:0 0 4px 0;"></h3><div class="muted" id="dMeta"></div></div>
      <button type="button" onclick="closeDrawer()">Kapat</button>
    </div>
    <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
      <span class="badge" id="dCount">0 Görüşme</span>
      <button type="button" class="btn-danger" style="margin-left:auto;padding:5px 10px;font-size:12px;" onclick="deleteCompany()">Firmayı Sil</button>
    </div>
    <div class="card" style="padding:12px;background:#f8fafc;">
      <strong>Yetkili Kişiler</strong>
      <div id="dContacts" style="margin:8px 0;"></div>
      <div class="grid-2">
        <input type="text" id="cName" placeholder="Ad Soyad">
        <select id="cTitle"><option>Firma Sahibi</option><option>Satınalma Sorumlusu</option><option>Proje Müdürü</option><option>Müdür</option><option>Şantiye Şefi</option><option>Teknik Ofis / Çizim</option></select>
        <input type="text" id="cPhone" placeholder="Telefon">
        <input type="email" id="cEmail" placeholder="E-posta (opsiyonel)">
      </div>
      <button type="button" style="margin-top:8px;" onclick="addDrawerContact()">+ Yetkili Ekle</button>
    </div>
    <div class="card" style="padding:12px;background:#f8fafc;">
      <strong>Yeni Görüşme Ekle</strong>
      <div class="grid-2" style="margin-top:8px;">
        <input type="date" id="nDate">
        <select id="nStatus"><option>Ziyaret Edildi</option><option>Numune Bırakıldı</option><option>Çizimciye İletildi</option><option>Anlaşma Aşamasında</option><option>Takip Bekliyor</option></select>
      </div>
      <textarea id="nNote" rows="2" placeholder="Görüşme notu..." style="width:100%;margin-top:8px;"></textarea>
      <button type="button" class="btn-primary" style="margin-top:8px;width:100%;" onclick="addVisit()">Görüşmeyi Kaydet</button>
    </div>
    <div><strong>Geçmiş Görüşmeler</strong><div id="dLogs" style="margin-top:8px;"></div></div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
(function() {
  var CITIES = {
    "İstanbul":["Bahçelievler","Bağcılar","Güngören","Bakırköy","Küçükçekmece","Avcılar","Esenyurt","Beylikdüzü","Büyükçekmece","Başakşehir","Esenler","Zeytinburnu","Fatih","Eyüpsultan","Gaziosmanpaşa","Kağıthane","Şişli","Beşiktaş","Sarıyer","Sultangazi","Arnavutköy","Çatalca","Silivri"],
    "Tekirdağ":["Çorlu","Ergene","Süleymanpaşa","Çerkezköy","Kapaklı","Malkara","Hayrabolu","Muratlı","Saray"],
    "Edirne":["Merkez","Keşan","Uzunköprü","İpsala","Enez"],
    "Kırklareli":["Merkez","Lüleburgaz","Babaeski","Vize","Pınarhisar"],
    "Çanakkale":["Merkez","Biga","Çan","Gelibolu","Ezine"],
    "Kocaeli":["İzmit","Gebze","Darıca","Çayırova","Körfez"],
    "Bursa":["Nilüfer","Osmangazi","Yıldırım","İnegöl","Gemlik"]
  };
  var DAYS = ["Pazartesi","Salı","Çarşamba","Perşembe","Cuma","Cumartesi"];
  var STORAGE_KEY = "ocp_group_crm_v1";
  var DEFAULT_DATA = [
    { id:1, name:"Trakya Yapı Sistemleri", city:"Tekirdağ", district:"Çorlu", type:"Tali Bayi", contacts:[{name:"Murat Kaya",title:"Firma Sahibi",phone:"0532 000 00 00",email:""}], visits:[{date:"2026-12-22",status:"Çizimciye İletildi",note:"2 blok ölçü çizimciye aktarıldı."}] },
    { id:2, name:"Marmara Cam Balkon", city:"İstanbul", district:"Bahçelievler", type:"Cam Balkoncu", contacts:[{name:"Serkan Demir",title:"Satınalma Sorumlusu",phone:"0533 000 00 00",email:"serkan@ornek.com"}], visits:[{date:"2026-12-24",status:"Takip Bekliyor",note:"Haftaya tekrar aranacak."}] },
    { id:3, name:"Avrupa Cephe Proje", city:"İstanbul", district:"Bağcılar", type:"Müteahhit", contacts:[{name:"Ahmet Yılmaz",title:"Proje Müdürü",phone:"0535 000 00 00",email:""}], visits:[{date:"2026-12-23",status:"Numune Bırakıldı",note:"Numune seti bırakıldı."}] }
  ];
  var memData=null, memPlan=null, activeId=null;
  function loadJson(k,f){ try{ var r=window.localStorage.getItem(k); if(r) return JSON.parse(r); }catch(e){} return f; }
  function saveJson(k,v){ try{ window.localStorage.setItem(k,JSON.stringify(v)); }catch(e){} }
  var data = loadJson(STORAGE_KEY,null) || (memData=JSON.parse(JSON.stringify(DEFAULT_DATA)));
  var plan = loadJson(STORAGE_KEY+"_plan",null) || (memPlan={});
  function persist(){ memData=data; memPlan=plan; saveJson(STORAGE_KEY,data); saveJson(STORAGE_KEY+"_plan",plan); }
  function todayStr(){ return new Date().toISOString().slice(0,10); }
  function esc(s){ return String(s==null?"":s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;"); }
  function toast(m){ var t=document.getElementById("toast"); t.textContent=m; t.style.display="block"; clearTimeout(window.__tt); window.__tt=setTimeout(function(){ t.style.display="none"; },2200); }
  function initSelects(){
    var fCity=document.getElementById("fCity"), cFilter=document.getElementById("cityFilter"), names=Object.keys(CITIES);
    fCity.innerHTML=names.map(function(c){ return "<option>"+c+"</option>"; }).join("");
    cFilter.innerHTML='<option value="">Tüm İller</option>'+names.map(function(c){ return "<option>"+c+"</option>"; }).join("");
    populateFormDistricts("fCity","fDistrict"); onFilterCityChange();
  }
  window.populateFormDistricts=function(cityId,distId){
    var list=CITIES[document.getElementById(cityId).value]||["Merkez"];
    document.getElementById(distId).innerHTML=list.map(function(d){ return "<option>"+d+"</option>"; }).join("");
  };
  window.onFilterCityChange=function(){
    var city=document.getElementById("cityFilter").value, dSel=document.getElementById("districtFilter");
    dSel.innerHTML=!city||!CITIES[city]?'<option value="">Tüm İlçeler</option>':'<option value="">Tüm İlçeler</option>'+CITIES[city].map(function(d){ return "<option>"+d+"</option>"; }).join("");
    window.render();
  };
  window.switchTab=function(tab){
    ["crm","plan","report"].forEach(function(k){
      document.getElementById("view-"+k).classList.toggle("hidden",k!==tab);
      document.getElementById("tab"+k.charAt(0).toUpperCase()+k.slice(1)).classList.toggle("active",k===tab);
    });
    window.render();
  };
  function makeContactRow(c){
    c=c||{name:"",title:"Firma Sahibi",phone:"",email:""};
    var div=document.createElement("div"); div.className="contact-row";
    div.innerHTML='<input type="text" class="cr-name" placeholder="Ad Soyad" value="'+esc(c.name)+'"><select class="cr-title"><option>Firma Sahibi</option><option>Satınalma Sorumlusu</option><option>Proje Müdürü</option><option>Müdür</option><option>Şantiye Şefi</option><option>Teknik Ofis / Çizim</option></select><input type="text" class="cr-phone" placeholder="Telefon" value="'+esc(c.phone)+'"><input type="email" class="cr-email" placeholder="E-posta (ops.)" value="'+esc(c.email)+'"><button type="button" onclick="this.parentNode.remove()">×</button>';
    div.querySelector(".cr-title").value=c.title||"Firma Sahibi"; return div;
  }
  window.addFormContactRow=function(){ document.getElementById("fContacts").appendChild(makeContactRow()); };
  window.openAddModal=function(){ document.getElementById("fError").textContent=""; document.getElementById("fDate").value=todayStr(); var fc=document.getElementById("fContacts"); fc.innerHTML=""; fc.appendChild(makeContactRow()); document.getElementById("addModal").classList.add("open"); };
  window.closeAddModal=function(){ document.getElementById("addModal").classList.remove("open"); };
  window.saveCompany=function(){
    var name=document.getElementById("fName").value.trim();
    if(!name){ document.getElementById("fError").textContent="Firma adı zorunlu."; return; }
    var contacts=[];
    document.querySelectorAll("#fContacts .contact-row").forEach(function(row){
      var n=row.querySelector(".cr-name").value.trim(), p=row.querySelector(".cr-phone").value.trim(), e=row.querySelector(".cr-email").value.trim(), t=row.querySelector(".cr-title").value;
      if(n||p||e) contacts.push({name:n,title:t,phone:p,email:e});
    });
    data.unshift({ id:Date.now(), name:name, type:document.getElementById("fType").value, city:document.getElementById("fCity").value, district:document.getElementById("fDistrict").value, contacts:contacts, visits:[{date:document.getElementById("fDate").value||todayStr(),status:document.getElementById("fStatus").value,note:document.getElementById("fNote").value.trim()}] });
    persist(); document.getElementById("fName").value=""; document.getElementById("fNote").value=""; window.closeAddModal(); window.render(); toast("Firma kaydedildi.");
  };
  window.openDrawer=function(id){
    var c=data.find(function(x){ return x.id===id; }); if(!c) return; activeId=id;
    var visits=c.visits||[], contacts=c.contacts||[];
    document.getElementById("dName").textContent=c.name;
    document.getElementById("dMeta").textContent=c.city+" / "+c.district+" · "+c.type;
    document.getElementById("dCount").textContent=visits.length+" Görüşme";
    document.getElementById("dContacts").innerHTML=contacts.length?contacts.map(function(k){ return '<div style="padding:4px 0;border-bottom:1px solid #e2e8f0;font-size:13px;"><strong>'+esc(k.name||"-")+'</strong> <span class="muted">('+esc(k.title)+')</span> · '+esc(k.phone||"-")+(k.email?' · <a href="mailto:'+esc(k.email)+'">'+esc(k.email)+'</a>':'')+'</div>'; }).join(""): '<div class="muted">Yetkili eklenmemiş.</div>';
    document.getElementById("nDate").value=todayStr(); document.getElementById("nNote").value="";
    document.getElementById("dLogs").innerHTML=visits.slice().reverse().map(function(v){ return '<div class="log-item"><span class="badge">'+esc(v.status)+'</span> <span class="muted">· '+esc(v.date)+'</span><div style="margin-top:4px;">'+esc(v.note||"Not yok.")+'</div></div>'; }).join("")||'<div class="muted">Görüşme yok.</div>';
    document.getElementById("detailDrawer").classList.add("open");
  };
  window.closeDrawer=function(){ document.getElementById("detailDrawer").classList.remove("open"); };
  window.addDrawerContact=function(){
    var c=data.find(function(x){ return x.id===activeId; }); if(!c) return;
    var n=document.getElementById("cName").value.trim(), p=document.getElementById("cPhone").value.trim(), e=document.getElementById("cEmail").value.trim();
    if(!n&&!p&&!e) return;
    c.contacts=c.contacts||[]; c.contacts.push({name:n,title:document.getElementById("cTitle").value,phone:p,email:e});
    persist(); ["cName","cPhone","cEmail"].forEach(function(id){ document.getElementById(id).value=""; });
    window.openDrawer(activeId); window.render(); toast("Yetkili eklendi.");
  };
  window.addVisit=function(){
    var c=data.find(function(x){ return x.id===activeId; }); if(!c) return;
    c.visits.push({date:document.getElementById("nDate").value||todayStr(),status:document.getElementById("nStatus").value,note:document.getElementById("nNote").value.trim()});
    persist(); window.openDrawer(activeId); window.render(); toast("Görüşme kaydedildi.");
  };
  window.deleteCompany=function(){
    data=data.filter(function(x){ return x.id!==activeId; });
    DAYS.forEach(function(d){ plan[d]=(plan[d]||[]).filter(function(id){ return id!==activeId; }); });
    persist(); window.closeDrawer(); window.render(); toast("Firma silindi.");
  };
  window.buildAutoPlan=function(){
    var limit=parseInt(document.getElementById("dailyLimit").value,10)||5;
    var prio={"Takip Bekliyor":1,"Çizimciye İletildi":2,"Anlaşma Aşamasında":3,"Numune Bırakıldı":4,"Ziyaret Edildi":5};
    var byCity={};
    data.slice().sort(function(a,b){ return (prio[(a.visits[a.visits.length-1]||{}).status]||9)-(prio[(b.visits[b.visits.length-1]||{}).status]||9) || a.district.localeCompare(b.district,"tr"); }).forEach(function(c){ (byCity[c.city]=byCity[c.city]||[]).push(c.id); });
    plan={}; DAYS.forEach(function(d){ plan[d]=[]; });
    var dayIdx=0;
    Object.keys(byCity).forEach(function(city){
      var q=byCity[city].slice();
      while(q.length && dayIdx<DAYS.length){ var d=DAYS[dayIdx]; while(q.length && plan[d].length<limit) plan[d].push(q.shift()); if(plan[d].length>=limit||!q.length) dayIdx++; }
    });
    persist(); renderPlan(); toast("İl bazlı haftalık plan oluşturuldu.");
  };
  window.addManualToDay=function(day){ var id=parseInt(document.getElementById("addSel_"+day).value,10); if(!id) return; plan[day]=plan[day]||[]; if(plan[day].indexOf(id)===-1){ plan[day].push(id); persist(); renderPlan(); toast(day+" planına eklendi."); } };
  window.removeFromDay=function(day,id){ plan[day]=(plan[day]||[]).filter(function(x){ return x!==id; }); persist(); renderPlan(); };
  function renderPlan(){
    document.getElementById("planGrid").innerHTML=DAYS.map(function(day){
      var ids=plan[day]||[], items=ids.map(function(id){ return data.find(function(x){ return x.id===id; }); }).filter(Boolean);
      var dayCity=items.length?items[0].city:"Boş";
      var opts='<option value="">+ Bu güne firma ekle...</option>'+data.map(function(c){ return '<option value="'+c.id+'">'+esc(c.city+' / '+c.district+' - '+c.name)+'</option>'; }).join("");
      return '<div class="day-card"><div class="day-head"><strong>'+day+' · '+esc(dayCity)+'</strong><span class="badge">'+items.length+' Ziyaret</span></div>'+(items.map(function(c){ return '<div class="visit-row"><div><strong>'+esc(c.name)+'</strong><div class="muted">'+esc(c.city)+' / '+esc(c.district)+'</div></div><button type="button" onclick="removeFromDay(\''+day+'\','+c.id+')">×</button></div>'; }).join("")||'<div class="muted">Planlanmış ziyaret yok.</div>')+'<div style="display:flex;gap:6px;margin-top:auto;"><select id="addSel_'+day+'" style="flex:1;">'+opts+'</select><button type="button" onclick="addManualToDay(\''+day+'\')">Ekle</button></div></div>';
    }).join("");
  }
  function formatContacts(c){ return (c.contacts||[]).map(function(k){ return [k.name,k.title,k.phone,k.email].filter(Boolean).join(" - "); }).join(" | "); }
  function copyText(text,msg){ if(navigator.clipboard&&navigator.clipboard.writeText){ navigator.clipboard.writeText(text).then(function(){ toast(msg); },function(){ fallbackCopy(text,msg); }); } else fallbackCopy(text,msg); }
  function fallbackCopy(text,msg){ var ta=document.createElement("textarea"); ta.value=text; document.body.appendChild(ta); ta.select(); try{ document.execCommand("copy"); toast(msg); }catch(e){ toast("Kopyalama desteklenmedi."); } document.body.removeChild(ta); }
  function downloadBlob(filename,text,mime){
    try{
      var blob=new Blob([text],{type:mime}); var a=document.createElement("a"); var url=URL.createObjectURL(blob);
      a.href=url; a.download=filename; document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(function(){ URL.revokeObjectURL(url); },1500); toast(filename+" indirildi.");
    }catch(e){ toast("İndirme engellendi; Kopyala butonunu kullan."); }
  }
  function downloadCsv(filename,rows){ var csv="\uFEFF"+rows.map(function(r){ return r.map(function(v){ return '"'+String(v||"").replace(/"/g,'""')+'"'; }).join(";"); }).join("\n"); downloadBlob(filename,csv,"text/csv;charset=utf-8;"); }
  window.exportJsonBackup=function(){ downloadBlob("ocp_group_yedek_"+todayStr()+".json",JSON.stringify({brand:"ÖCP Group",exportedAt:new Date().toISOString(),data:data,plan:plan},null,2),"application/json;charset=utf-8;"); };
  window.copyJsonBackup=function(){ copyText(JSON.stringify({brand:"ÖCP Group",exportedAt:new Date().toISOString(),data:data,plan:plan}),"JSON yedek panoya kopyalandı."); };
  window.restoreJsonBackup=function(ev){
    var file=ev.target.files&&ev.target.files[0]; if(!file) return;
    var reader=new FileReader();
    reader.onload=function(){
      try{
        var parsed=JSON.parse(reader.result);
        var nextData=Array.isArray(parsed)?parsed:parsed.data;
        if(!Array.isArray(nextData)) throw new Error("format");
        data=nextData; plan=(parsed && parsed.plan && typeof parsed.plan==="object")?parsed.plan:{};
        persist(); window.render(); toast("JSON yedek geri yüklendi.");
      }catch(e){ toast("Geçersiz JSON yedek dosyası."); }
      ev.target.value="";
    };
    reader.readAsText(file,"utf-8");
  };
  window.copyPlanTsv=function(){ var lines=["Gün\tİl\tİlçe\tFirma Adı\tTür"]; DAYS.forEach(function(d){ (plan[d]||[]).forEach(function(id){ var c=data.find(function(x){ return x.id===id; }); if(c) lines.push([d,c.city,c.district,c.name,c.type].join("\t")); }); }); copyText(lines.join("\n"),"Plan panoya kopyalandı."); };
  window.exportPlanCsv=function(){ var rows=[["Gün","İl","İlçe","Firma Adı","Tür"]]; DAYS.forEach(function(d){ (plan[d]||[]).forEach(function(id){ var c=data.find(function(x){ return x.id===id; }); if(c) rows.push([d,c.city,c.district,c.name,c.type]); }); }); downloadCsv("ocp_group_haftalik_ziyaret_plani.csv",rows); };
  window.copyReportTsv=function(){ var lines=["Sıra\tİl\tİlçe\tFirma Adı\tTür\tYetkililer\tSon Tarih\tSon Durum\tGörüşme\tSon Not"]; data.forEach(function(c,i){ var v=c.visits[c.visits.length-1]||{}; lines.push([i+1,c.city,c.district,c.name,c.type,formatContacts(c),v.date||"",v.status||"",c.visits.length,v.note||""].join("\t")); }); copyText(lines.join("\n"),"Tablo Excel için kopyalandı."); };
  window.exportReportCsv=function(){ var rows=[["Sıra","İl","İlçe","Firma Adı","Tür","Yetkililer","Son Tarih","Son Durum","Görüşme","Son Not"]]; data.forEach(function(c,i){ var v=c.visits[c.visits.length-1]||{}; rows.push([i+1,c.city,c.district,c.name,c.type,formatContacts(c),v.date||"",v.status||"",c.visits.length,v.note||""]); }); downloadCsv("ocp_group_saha_raporu.csv",rows); };
  window.render=function(){
    var q=(document.getElementById("searchInput").value||"").toLowerCase().trim(), city=document.getElementById("cityFilter").value, dist=document.getElementById("districtFilter").value;
    var totalV=0,cizim=0,anlasma=0;
    data.forEach(function(c){ totalV+=c.visits.length; var st=(c.visits[c.visits.length-1]||{}).status; if(st==="Çizimciye İletildi") cizim++; if(st==="Anlaşma Aşamasında") anlasma++; });
    document.getElementById("statsBar").innerHTML='<div class="stat-box"><div class="lbl">Toplam Firma</div><div class="val">'+data.length+'</div></div><div class="stat-box"><div class="lbl">Toplam Görüşme</div><div class="val">'+totalV+'</div></div><div class="stat-box"><div class="lbl">Çizimciye İletilen</div><div class="val">'+cizim+'</div></div><div class="stat-box"><div class="lbl">Anlaşma Aşamasında</div><div class="val">'+anlasma+'</div></div>';
    var filtered=data.filter(function(c){ if(city&&c.city!==city) return false; if(dist&&c.district!==dist) return false; if(!q) return true; return (c.name+" "+c.district+" "+formatContacts(c)).toLowerCase().indexOf(q)!==-1; });
    document.getElementById("companyBody").innerHTML=filtered.map(function(c){ var v=c.visits[c.visits.length-1]||{}; var k=(c.contacts&&c.contacts[0])?esc(c.contacts[0].name)+' <span class="muted">('+esc(c.contacts[0].title)+')</span>':"-"; return '<tr class="row-click" onclick="openDrawer('+c.id+')"><td><strong>'+esc(c.name)+'</strong></td><td>'+esc(c.city)+' / '+esc(c.district)+'</td><td>'+esc(c.type)+'</td><td>'+k+'</td><td><span class="badge">'+esc(v.status||"-")+'</span></td><td>'+c.visits.length+'</td></tr>'; }).join("")||'<tr><td colspan="6" class="muted">Kayıt yok.</td></tr>';
    document.getElementById("reportBody").innerHTML=data.map(function(c,i){ var v=c.visits[c.visits.length-1]||{}; return '<tr><td>'+(i+1)+'</td><td>'+esc(c.city)+'</td><td>'+esc(c.district)+'</td><td>'+esc(c.name)+'</td><td>'+esc(c.type)+'</td><td>'+esc(formatContacts(c))+'</td><td>'+esc(v.date||"")+'</td><td>'+esc(v.status||"")+'</td><td>'+c.visits.length+'</td><td>'+esc(v.note||"")+'</td></tr>'; }).join("");
    document.getElementById("reportFoot").innerHTML='<tr><td colspan="8">TOPLAM ('+data.length+' Firma)</td><td>'+totalV+'</td><td></td></tr>';
    renderPlan();
  };
  initSelects(); if(!Object.keys(plan).length) window.buildAutoPlan(); window.render();
})();
</script>
</body>
</html>