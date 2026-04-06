// ═══════════════════════════════════════════════════
// APP RÉSERVATION PRO v5 — Google Apps Script
// ═══════════════════════════════════════════════════

var CONFIG = {
  NOM: "Mon Salon Pro",
  ADRESSE: "12 rue de la Paix, Lyon",
  TEL: "04 72 00 00 00",
  EMAIL_PRO: "",
  COULEUR: "#6366F1",
  EMOJI: "💈",
  DUREE: 30,
  HEURE_DEBUT: "09:00",
  HEURE_FIN: "19:00",
  SERVICES: [
    { nom: "Coupe homme", duree: 30, prix: 20 },
    { nom: "Coupe femme", duree: 45, prix: 35 },
    { nom: "Barbe", duree: 20, prix: 15 },
    { nom: "Coupe et Barbe", duree: 50, prix: 30 },
    { nom: "Coloration", duree: 90, prix: 65 },
    { nom: "Brushing", duree: 30, prix: 25 }
  ]
};

function doGet(e) {
  var page = e.parameter.page || "home";
  if (page === "creneaux") return getCreneaux(e);
  if (page === "confirmer") return confirmerRDV(e);
  if (page === "admin") return showAdmin(e);
  return showHome();
}

function timeToMin(t) {
  var p = t.split(":"); return parseInt(p[0]) * 60 + parseInt(p[1]);
}
function minToTime(m) {
  var h = Math.floor(m / 60), mn = m % 60;
  return (h < 10 ? "0" : "") + h + ":" + (mn < 10 ? "0" : "") + mn;
}
function getTomorrow() {
  var d = new Date(); d.setDate(d.getDate() + 1);
  return d.toISOString().split("T")[0];
}
function getMaxDate() {
  var d = new Date(); d.setDate(d.getDate() + 60);
  return d.toISOString().split("T")[0];
}

function getCreneaux(e) {
  var date = e.parameter.date;
  var duree = parseInt(e.parameter.duree) || CONFIG.DUREE;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName("RDV");
  var pris = [];
  if (ws && ws.getLastRow() > 1) {
    var vals = ws.getRange(2, 1, ws.getLastRow() - 1, 10).getValues();
    vals.forEach(function(r) {
      if (r[1] === date && r[9] !== "Annule") {
        pris.push({ heure: r[2], duree: parseInt(r[8]) || 30 });
      }
    });
  }
  var creneaux = [];
  var debut = timeToMin(CONFIG.HEURE_DEBUT);
  var fin = timeToMin(CONFIG.HEURE_FIN);
  for (var t = debut; t + duree <= fin; t += CONFIG.DUREE) {
    var h = minToTime(t);
    var ok = true;
    pris.forEach(function(p) {
      var ps = timeToMin(p.heure), pe = ps + p.duree;
      if (t < pe && t + duree > ps) ok = false;
    });
    if (ok) creneaux.push(h);
  }
  return ContentService.createTextOutput(JSON.stringify({ creneaux: creneaux }))
    .setMimeType(ContentService.MimeType.JSON);
}

function confirmerRDV(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName("RDV");
  if (!ws) { ss.insertSheet("RDV").getRange(1,1,1,10).setValues([["ID","Date","Heure","Client","Tel","Email","Service","Prix","Duree","Statut"]]); ws = ss.getSheetByName("RDV"); }
  var id = "RDV-" + ws.getLastRow().toString().padStart(4,"0");
  ws.appendRow([id, e.parameter.date, e.parameter.heure, e.parameter.nom, e.parameter.tel, e.parameter.email||"", e.parameter.service, e.parameter.prix, e.parameter.duree, "Confirme"]);
  if (e.parameter.email && e.parameter.email.indexOf("@") > 0) {
    try {
      MailApp.sendEmail(e.parameter.email, "RDV confirme - " + CONFIG.NOM,
        "Bonjour " + e.parameter.nom + ",\n\nVotre RDV est confirme !\n\nDate : " + e.parameter.date + "\nHeure : " + e.parameter.heure + "\nService : " + e.parameter.service + "\nPrix : " + e.parameter.prix + " eu\n\n" + CONFIG.ADRESSE + "\n" + CONFIG.TEL);
    } catch(err) {}
  }
  return HtmlService.createHtmlOutput(getConfirmPage(e.parameter, id))
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getConfirmPage(d, id) {
  var url = ScriptApp.getService().getUrl();
  return '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><meta charset="UTF-8"><style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:sans-serif;background:#0F0F1A;color:#fff;min-height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:24px;text-align:center}.icon{font-size:80px;margin-bottom:20px}.titre{font-size:24px;font-weight:800;color:#10B981;margin-bottom:8px}.sous{font-size:14px;color:#888;margin-bottom:24px}.card{background:#161622;border-radius:16px;padding:20px;width:100%;max-width:340px;text-align:left;margin-bottom:24px}.row{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px solid #21213A;font-size:14px}.row:last-child{border-bottom:none;font-weight:700;font-size:16px;color:#6366F1}.lbl{color:#888}.ref{color:#444;font-size:11px;margin-bottom:20px}.btn{display:block;width:100%;max-width:340px;padding:16px;border:none;border-radius:12px;font-size:15px;font-weight:700;cursor:pointer;text-decoration:none;text-align:center;margin-bottom:10px;color:#fff;background:#6366F1}</style></head><body>'
  + '<div class="icon">✅</div>'
  + '<div class="titre">RDV Confirme !</div>'
  + '<div class="sous">Votre reservation est enregistree</div>'
  + '<div class="card">'
  + '<div class="row"><span class="lbl">Service</span><span>' + d.service + '</span></div>'
  + '<div class="row"><span class="lbl">Date</span><span>' + d.date + '</span></div>'
  + '<div class="row"><span class="lbl">Heure</span><span>' + d.heure + '</span></div>'
  + '<div class="row"><span class="lbl">Client</span><span>' + d.nom + '</span></div>'
  + '<div class="row"><span class="lbl">Prix</span><span>' + d.prix + ' EU</span></div>'
  + '</div>'
  + '<div class="ref">Ref : ' + id + '</div>'
  + '<a href="' + url + '" class="btn">Nouveau RDV</a>'
  + '</body></html>';
}

function showAdmin(e) {
  var url = ScriptApp.getService().getUrl();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName("RDV");
  var rdvs = [];
  if (ws && ws.getLastRow() > 1) {
    rdvs = ws.getRange(2, 1, ws.getLastRow() - 1, 10).getValues();
    rdvs.sort(function(a,b){ return a[1] > b[1] ? -1 : 1; });
    rdvs = rdvs.slice(0, 30);
  }
  var total = rdvs.length;
  var ca = rdvs.reduce(function(s,r){ return s + (parseFloat(r[7])||0); }, 0);
  var cards = rdvs.map(function(r) {
    return '<div style="background:#161622;border-radius:10px;padding:12px;margin-bottom:8px;border-left:3px solid #6366F1">'
    + '<div style="display:flex;justify-content:space-between;margin-bottom:4px">'
    + '<span style="font-size:13px;font-weight:600">' + r[1] + ' a ' + r[2] + '</span>'
    + '<span style="font-size:12px;color:#10B981">' + r[9] + '</span>'
    + '</div>'
    + '<div style="font-size:12px;color:#aaa">' + r[3] + ' - ' + r[4] + '</div>'
    + '<div style="font-size:12px;color:#888">' + r[6] + ' - ' + r[7] + ' EU</div>'
    + '</div>';
  }).join("");

  return HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><meta charset="UTF-8">'
    + '<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:sans-serif;background:#0F0F1A;color:#fff}'
    + '.hdr{background:#6366F1;padding:16px;display:flex;justify-content:space-between;align-items:center}'
    + '.hdr h1{font-size:16px;font-weight:700}.hdr a{color:rgba(255,255,255,0.8);font-size:13px;text-decoration:none}'
    + '.stats{display:grid;grid-template-columns:1fr 1fr;gap:10px;padding:16px}'
    + '.stat{background:#161622;border-radius:12px;padding:14px;text-align:center}'
    + '.sv{font-size:22px;font-weight:800;color:#6366F1}.sl{font-size:10px;color:#888;margin-top:3px}'
    + '.sec{padding:0 16px}.st{font-size:11px;font-weight:700;color:#6366F1;text-transform:uppercase;letter-spacing:1px;margin-bottom:10px}'
    + '.empty{text-align:center;color:#888;padding:32px}.safe{height:32px}'
    + '</style></head><body>'
    + '<div class="hdr"><h1>Admin - ' + CONFIG.NOM + '</h1><a href="' + url + '">Retour</a></div>'
    + '<div class="stats">'
    + '<div class="stat"><div class="sv">' + total + '</div><div class="sl">Total RDV</div></div>'
    + '<div class="stat"><div class="sv">' + ca.toFixed(0) + ' EU</div><div class="sl">CA Total</div></div>'
    + '</div>'
    + '<div class="sec"><div class="st">Derniers RDV</div>'
    + (cards || '<div class="empty">Aucun RDV</div>')
    + '</div><div class="safe"></div></body></html>'
  ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function showHome() {
  var url = ScriptApp.getService().getUrl();

  // Générer les services en JSON pour JS
  var servicesJSON = JSON.stringify(CONFIG.SERVICES);

  var html = '<!DOCTYPE html>'
  + '<html><head>'
  + '<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1">'
  + '<meta charset="UTF-8">'
  + '<title>' + CONFIG.NOM + '</title>'
  + '<style>'
  + '*{margin:0;padding:0;box-sizing:border-box;-webkit-tap-highlight-color:transparent}'
  + 'body{font-family:sans-serif;background:#0F0F1A;color:#fff;min-height:100vh}'
  + '.hdr{background:linear-gradient(135deg,#6366F1,#0F0F1A);padding:28px 20px 20px;text-align:center}'
  + '.logo{font-size:48px;margin-bottom:8px}'
  + '.titre{font-size:22px;font-weight:800}'
  + '.sous{font-size:13px;color:rgba(255,255,255,0.6);margin-top:4px}'
  + '.adr{font-size:11px;color:rgba(255,255,255,0.4);margin-top:6px}'
  + '.steps{display:flex;justify-content:center;align-items:center;gap:6px;padding:14px 20px;background:#161622}'
  + '.step{font-size:11px;font-weight:600;color:#888;display:flex;align-items:center;gap:4px}'
  + '.step.on{color:#6366F1}'
  + '.step.ok{color:#10B981}'
  + '.sn{width:20px;height:20px;border-radius:50%;background:#21213A;display:flex;align-items:center;justify-content:center;font-size:10px;font-weight:700}'
  + '.step.on .sn{background:#6366F1;color:#fff}'
  + '.step.ok .sn{background:#10B981;color:#fff}'
  + '.sep{flex:1;height:1px;background:#21213A;max-width:16px}'
  + '.content{padding:18px}'
  + '.stitle{font-size:10px;font-weight:700;color:#6366F1;text-transform:uppercase;letter-spacing:1.5px;margin-bottom:12px}'
  + '.sgrid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:20px}'
  + '.scard{background:#161622;border:2px solid #21213A;border-radius:12px;padding:14px 12px;cursor:pointer;display:block;width:100%;text-align:left;color:#fff;font-family:sans-serif}'
  + '.scard.sel{border-color:#6366F1;background:rgba(99,102,241,0.15)}'
  + '.sname{font-size:13px;font-weight:600;margin-bottom:8px}'
  + '.sinfo{display:flex;justify-content:space-between;align-items:center}'
  + '.sprix{font-size:15px;font-weight:800;color:#6366F1}'
  + '.sdur{font-size:10px;color:#888;background:#21213A;padding:2px 6px;border-radius:4px}'
  + '.field{margin-bottom:14px}'
  + '.field label{display:block;font-size:10px;font-weight:700;color:#888;text-transform:uppercase;letter-spacing:.5px;margin-bottom:6px}'
  + '.field input,.field select{width:100%;padding:14px;background:#161622;border:2px solid #21213A;border-radius:10px;color:#fff;font-size:15px;font-family:sans-serif}'
  + '.field input:focus,.field select:focus{outline:none;border-color:#6366F1}'
  + '.clist{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:20px}'
  + '.citem{background:#161622;border:2px solid #21213A;border-radius:8px;padding:10px 4px;text-align:center;font-size:13px;font-weight:600;cursor:pointer;display:block;width:100%;color:#fff;font-family:sans-serif}'
  + '.citem.sel{background:#6366F1;border-color:#6366F1}'
  + '.mbox{background:#161622;border:2px solid #21213A;border-radius:10px;padding:12px;text-align:center;margin-bottom:14px}'
  + '.mval{font-size:22px;font-weight:800;color:#10B981}'
  + '.mlbl{font-size:10px;color:#888}'
  + '.recap{background:#161622;border:2px solid rgba(99,102,241,0.4);border-radius:12px;padding:16px;margin-bottom:18px}'
  + '.rrow{display:flex;justify-content:space-between;padding:7px 0;border-bottom:1px solid #21213A;font-size:14px}'
  + '.rrow:last-child{border-bottom:none;font-weight:700;color:#6366F1;font-size:16px}'
  + '.rlbl{color:#888}'
  + '.btn{display:block;width:100%;padding:16px;border:none;border-radius:12px;font-size:16px;font-weight:700;cursor:pointer;text-align:center;font-family:sans-serif;margin-bottom:10px}'
  + '.bp{background:#6366F1;color:#fff}'
  + '.bs{background:#21213A;color:#888}'
  + '.safe{height:40px}'
  + '.adm{text-align:center;padding:12px;color:#333;font-size:12px}'
  + '.adm a{color:#333;text-decoration:none}'
  + '.etape{display:none}'
  + '.etape.show{display:block}'
  + '.nocrn{text-align:center;color:#888;font-size:13px;padding:20px;background:#161622;border-radius:10px}'
  + '.load{text-align:center;padding:20px;color:#6366F1;font-size:13px}'
  + '</style>'
  + '</head><body>'

  + '<div class="hdr">'
  + '<div class="logo">' + CONFIG.EMOJI + '</div>'
  + '<div class="titre">' + CONFIG.NOM + '</div>'
  + '<div class="sous">Reservez en ligne facilement</div>'
  + '<div class="adr">📍 ' + CONFIG.ADRESSE + ' · 📞 ' + CONFIG.TEL + '</div>'
  + '</div>'

  + '<div class="steps" id="steps">'
  + '<div class="step on" id="st1"><div class="sn">1</div><span>Service</span></div>'
  + '<div class="sep"></div>'
  + '<div class="step" id="st2"><div class="sn">2</div><span>Creneau</span></div>'
  + '<div class="sep"></div>'
  + '<div class="step" id="st3"><div class="sn">3</div><span>Infos</span></div>'
  + '<div class="sep"></div>'
  + '<div class="step" id="st4"><div class="sn">4</div><span>Confirmer</span></div>'
  + '</div>'

  + '<div class="content">'

  // ÉTAPE 1
  + '<div class="etape show" id="e1">'
  + '<div class="stitle">Choisissez votre service</div>'
  + '<div class="sgrid" id="sgrid"></div>'
  + '<button class="btn bp" id="btn1" onclick="go(2)" style="opacity:0.4" disabled>Continuer</button>'
  + '</div>'

  // ÉTAPE 2
  + '<div class="etape" id="e2">'
  + '<div class="stitle">Choisissez une date</div>'
  + '<div class="field"><label>Date du rendez-vous</label>'
  + '<input type="date" id="dateIn" min="' + getTomorrow() + '" max="' + getMaxDate() + '" onchange="loadC()"></div>'
  + '<div class="stitle" style="margin-top:16px">Creneaux disponibles</div>'
  + '<div id="czone"><div class="nocrn">Selectionnez une date</div></div>'
  + '<button class="btn bs" onclick="go(1)" style="margin-top:10px">Retour</button>'
  + '</div>'

  // ÉTAPE 3
  + '<div class="etape" id="e3">'
  + '<div class="stitle">Vos coordonnees</div>'
  + '<div class="field"><label>Nom complet *</label><input type="text" id="nom" placeholder="Jean Martin"></div>'
  + '<div class="field"><label>Telephone *</label><input type="tel" id="tel" placeholder="06 00 00 00 00"></div>'
  + '<div class="field"><label>Email (confirmation)</label><input type="email" id="email" placeholder="jean@email.fr"></div>'
  + '<button class="btn bp" onclick="go(4)">Continuer</button>'
  + '<button class="btn bs" onclick="go(2)">Retour</button>'
  + '</div>'

  // ÉTAPE 4
  + '<div class="etape" id="e4">'
  + '<div class="stitle">Recapitulatif</div>'
  + '<div class="recap" id="recap"></div>'
  + '<button class="btn bp" id="btnC" onclick="conf()">Confirmer mon RDV</button>'
  + '<button class="btn bs" onclick="go(3)">Modifier</button>'
  + '</div>'

  + '<div class="safe"></div>'
  + '</div>'
  + '<div class="adm"><a href="' + url + '?page=admin">Acces pro</a></div>'

  + '<script>'
  + 'var SERVICES = ' + servicesJSON + ';'
  + 'var URL = "' + url + '";'
  + 'var sel = null, date = null, heure = null;'

  // Générer les cartes services
  + 'var grid = document.getElementById("sgrid");'
  + 'SERVICES.forEach(function(s, i) {'
  + '  var btn = document.createElement("button");'
  + '  btn.className = "scard";'
  + '  btn.type = "button";'
  + '  btn.innerHTML = "<div class=\\"sname\\">" + s.nom + "</div><div class=\\"sinfo\\"><span class=\\"sprix\\">" + s.prix + " EU</span><span class=\\"sdur\\">" + s.duree + " min</span></div>";'
  + '  btn.addEventListener("click", function() {'
  + '    sel = s;'
  + '    document.querySelectorAll(".scard").forEach(function(c){ c.classList.remove("sel"); });'
  + '    btn.classList.add("sel");'
  + '    var b1 = document.getElementById("btn1");'
  + '    b1.removeAttribute("disabled");'
  + '    b1.style.opacity = "1";'
  + '  });'
  + '  grid.appendChild(btn);'
  + '});'

  + 'function go(n) {'
  + '  if (n === 2 && !sel) { alert("Choisissez un service"); return; }'
  + '  if (n === 4) {'
  + '    var nom = document.getElementById("nom").value.trim();'
  + '    var tel = document.getElementById("tel").value.trim();'
  + '    if (!nom || !tel) { alert("Nom et telephone obligatoires"); return; }'
  + '    if (!heure) { alert("Choisissez un creneau"); go(2); return; }'
  + '    showRecap();'
  + '  }'
  + '  for (var i = 1; i <= 4; i++) {'
  + '    document.getElementById("e" + i).className = "etape" + (i === n ? " show" : "");'
  + '    var st = document.getElementById("st" + i);'
  + '    st.className = "step" + (i === n ? " on" : i < n ? " ok" : "");'
  + '  }'
  + '}'

  + 'function loadC() {'
  + '  date = document.getElementById("dateIn").value;'
  + '  if (!date) return;'
  + '  heure = null;'
  + '  var z = document.getElementById("czone");'
  + '  z.innerHTML = "<div class=\\"load\\">Chargement...</div>";'
  + '  fetch(URL + "?page=creneaux&date=" + date + "&duree=" + (sel ? sel.duree : 30))'
  + '  .then(function(r) { return r.json(); })'
  + '  .then(function(d) {'
  + '    if (!d.creneaux || d.creneaux.length === 0) {'
  + '      z.innerHTML = "<div class=\\"nocrn\\">Aucun creneau disponible<br>Essayez une autre date</div>";'
  + '      return;'
  + '    }'
  + '    var div = document.createElement("div");'
  + '    div.className = "clist";'
  + '    d.creneaux.forEach(function(h) {'
  + '      var btn = document.createElement("button");'
  + '      btn.className = "citem";'
  + '      btn.type = "button";'
  + '      btn.textContent = h;'
  + '      btn.addEventListener("click", function() {'
  + '        heure = h;'
  + '        document.querySelectorAll(".citem").forEach(function(c){ c.classList.remove("sel"); });'
  + '        btn.classList.add("sel");'
  + '      });'
  + '      div.appendChild(btn);'
  + '    });'
  + '    z.innerHTML = "";'
  + '    z.appendChild(div);'
  + '    var nb = document.createElement("button");'
  + '    nb.className = "btn bp";'
  + '    nb.style.marginTop = "14px";'
  + '    nb.textContent = "Continuer";'
  + '    nb.addEventListener("click", function() { go(3); });'
  + '    z.appendChild(nb);'
  + '  })'
  + '  .catch(function() { z.innerHTML = "<div class=\\"nocrn\\">Erreur - Reessayez</div>"; });'
  + '}'

  + 'function showRecap() {'
  + '  var nom = document.getElementById("nom").value.trim();'
  + '  var r = document.getElementById("recap");'
  + '  r.innerHTML = "<div class=\\"rrow\\"><span class=\\"rlbl\\">Service</span><span>" + sel.nom + "</span></div>"'
  + '    + "<div class=\\"rrow\\"><span class=\\"rlbl\\">Date</span><span>" + date + "</span></div>"'
  + '    + "<div class=\\"rrow\\"><span class=\\"rlbl\\">Heure</span><span>" + heure + "</span></div>"'
  + '    + "<div class=\\"rrow\\"><span class=\\"rlbl\\">Duree</span><span>" + sel.duree + " min</span></div>"'
  + '    + "<div class=\\"rrow\\"><span class=\\"rlbl\\">Client</span><span>" + nom + "</span></div>"'
  + '    + "<div class=\\"rrow\\"><span class=\\"rlbl\\">Prix</span><span>" + sel.prix + " EU</span></div>";'
  + '}'

  + 'function conf() {'
  + '  var btn = document.getElementById("btnC");'
  + '  btn.disabled = true; btn.textContent = "Confirmation...";'
  + '  var nom = document.getElementById("nom").value.trim();'
  + '  var tel = document.getElementById("tel").value.trim();'
  + '  var email = document.getElementById("email").value.trim();'
  + '  window.location.href = URL + "?page=confirmer&nom=" + encodeURIComponent(nom)'
  + '    + "&tel=" + encodeURIComponent(tel)'
  + '    + "&email=" + encodeURIComponent(email)'
  + '    + "&date=" + date'
  + '    + "&heure=" + heure'
  + '    + "&service=" + encodeURIComponent(sel.nom)'
  + '    + "&prix=" + sel.prix'
  + '    + "&duree=" + sel.duree;'
  + '}'
  + '</script></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle(CONFIG.NOM)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
