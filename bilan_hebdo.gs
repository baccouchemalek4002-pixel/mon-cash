// À AJOUTER dans votre projet Apps Script (fichier séparé), puis exécuter UNE fois installerBilan().
const FEUILLE = "Transactions";   // nom de votre onglet de mouvements
// La réserve de secours est lue depuis l'app (propriété RESERVE), plus besoin de la saisir ici.
const DEVISE_ = "DT";

function installerBilan() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "bilanHebdo").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("bilanHebdo").timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(20).create(); // entre 20h et 21h
}

function bilanHebdo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone();
  const v = ss.getSheetByName(FEUILLE).getDataRange().getValues();
  const nm = s => String(s).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
  const h = v[0].map(x => { const n = nm(x); return ["id","date","type","categorie","montant","note"].find(k => n === k || n.indexOf(k) === 0) || n; });
  const nombre = x => typeof x === "number" ? x : Number(String(x).replace(/\s|\u00a0|dt|tnd/gi, "").replace(",", ".")) || 0;
  const ix = k => h.indexOf(k), iso = d => d instanceof Date ? Utilities.formatDate(d, tz, "yyyy-MM-dd") : String(d).slice(0, 10);
  const now = new Date(), today = iso(now), mois = today.slice(0, 7);
  const lundi = new Date(now); lundi.setDate(now.getDate() - ((now.getDay() + 6) % 7));
  const debut = iso(lundi), jour = now.getDate();
  const transfert = c => /^(Prêt|Emprunt|Remboursé)\|/.test(c);
  const detteEnCours = c => /^(Prêt|Emprunt)\|/.test(c);   // ne touche jamais le solde
  let total = 0, wIn = 0, wOut = 0, mOut = 0; const cats = {}, wSrc = {}, mCats = {};
  v.slice(1).forEach(r => {
    const d = iso(r[ix("date")]), m = nombre(r[ix("montant")]), ty = r[ix("type")], rev = ty === "revenu", c = String(r[ix("categorie")]);
    // Solde : tout sauf les prêts/dettes en cours (seul le remboursement fait bouger l'argent)
    if (!detteEnCours(c)) { if (ty === "revenu") total += m; else if (ty === "depense") total -= m; }
    // Statistiques : sans prêts, dettes ni remboursements
    if (transfert(c)) return;
    if (ty !== "revenu" && ty !== "depense") return;
    if (d >= debut && d <= today) { if (rev) { wIn += m; wSrc[c] = (wSrc[c] || 0) + m; } else { wOut += m; cats[c] = (cats[c] || 0) + m; } }
    if (d.slice(0, 7) === mois && !rev) { mOut += m; mCats[c] = (mCats[c] || 0) + m; }
  });
  const top = Object.entries(cats).sort((a, b) => b[1] - a[1])[0];
  const moy = mOut / jour, dispo = total - (Number(PropertiesService.getScriptProperties().getProperty("RESERVE")) || 0);
  const autonomie = moy > 0 ? Math.floor(Math.max(0, dispo) / moy) + " jour(s)" : "—";
  const f = n => n.toFixed(2) + " " + DEVISE_;
  const sources = Object.entries(wSrc).sort((a, b) => b[1] - a[1]).map(([c, x]) => c + " " + f(x)).join(", ");
  const budgets = JSON.parse(PropertiesService.getScriptProperties().getProperty("BUDGETS") || "{}");
  const lignesBudget = Object.keys(budgets).map(c => { const s = mCats[c] || 0, b = budgets[c];
    return `<li>${c} : <b>${f(s)}</b> / ${f(b)}${s >= b ? " ⚠️ dépassé" : s >= 0.8 * b ? " (attention, plus de 80 %)" : ""}</li>`; }).join("");
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: "Bilan de la semaine — Mon Cash Étudiant",
    htmlBody: `<h3>Bilan de la semaine</h3><ul>
      <li>Reçu : <b>${f(wIn)}</b>${sources ? " (" + sources + ")" : ""}</li><li>Dépensé : <b>${f(wOut)}</b></li>
      <li>Catégorie n°1 : <b>${top ? top[0] + " (" + f(top[1]) + ")" : "—"}</b></li>
      <li>Disponible (hors réserve) : <b>${f(dispo)}</b></li>
      <li>Autonomie estimée : <b>${autonomie}</b> (à ${f(moy)}/jour ce mois-ci)</li></ul>${lignesBudget ? "<h4>Budgets du mois</h4><ul>" + lignesBudget + "</ul>" : ""}`
  });
}
