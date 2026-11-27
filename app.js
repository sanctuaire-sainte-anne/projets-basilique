"use strict";
/*
  Projets de la Basilique
  Page web : connexion Microsoft (MSAL), lecture et modification des listes SharePoint
  « Registre des projets », « Tâches des projets » et « Priorités de la semaine » par Microsoft Graph.
  La page ne peut jamais faire plus que ce que la personne connectée peut déjà faire dans SharePoint.
  Les rôles (Administrateur, Directeur, Collaborateur) viennent d'Entra.
*/
const C = window.CONFIG;
const SCOPES = ["User.Read", "Sites.ReadWrite.All"];
const GRAPH = "https://graph.microsoft.com/v1.0";
const ORDRE = ["À faire", "En cours", "En attente", "Terminé"];
const MOIS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juill.", "août", "sept.", "oct.", "nov.", "déc."];
const ROLES = {
  Administrateur: "Voit tout, modifie tout, choisit les priorités de la semaine.",
  Directeur: "Voit tous les projets, met à jour ses tâches et peut en ajouter.",
  Collaborateur: "Voit les projets où il a une tâche et met à jour ses tâches."
};
const RANG = ["Administrateur", "Directeur", "Collaborateur"];

/* ---------- Dates et petits outils ---------- */
const auj = new Date(); auj.setHours(0, 0, 0, 0);
const lundi = (d) => { const x = new Date(d); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); x.setHours(0, 0, 0, 0); return x; };
const ajout = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const cle = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const jma = (s) => { const [a, m, j] = s.split("-").map(Number); return new Date(a, m - 1, j); };
const fr = (d) => `${d.getDate()} ${MOIS[d.getMonth()]}`;
const frA = (d) => fr(d) + (d.getFullYear() !== auj.getFullYear() ? " " + d.getFullYear() : "");
const quand = (iso) => { if (!iso) return ""; const d = new Date(iso); return `${frA(d)} à ${d.getHours()} h ${String(d.getMinutes()).padStart(2, "0")}`; };
const versSP = (s) => (s ? s + "T12:00:00Z" : null);   // date seule, midi UTC : même jour partout en Amérique
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const court = (n) => (n ? n.split(" ")[0] : n);

/* ---------- État ---------- */
const S = {
  etat: "demarrage",          // demarrage | connexion | sansRole | chargement | pret | erreur
  erreur: "", compte: null, role: null, moiId: null, siteId: null,
  projets: [], taches: [], personnes: [], priorites: {}, choix: { comites: [], effort: [] }, chargeLe: 0
};
const U = {
  semaine: lundi(auj), ouverts: new Set(), filtre: "", mesTaches: false, voirTerminees: new Set(), voirFermes: false,
  edition: null,              // { type: tache|nouvelleTache|projet|nouveauProjet, id, projetId, v: {...}, initial, conflit }
  occupe: false, supprimer: null
};

/* ---------- Connexion Microsoft ---------- */
const pca = new msal.PublicClientApplication({
  // Retour au dossier de la page : http://localhost:5173/ sur le portable, …github.io/projets-basilique/ en ligne
  auth: { clientId: C.clientId, authority: `https://login.microsoftonline.com/${C.tenantId}`, redirectUri: new URL(".", location.href).href },
  cache: { cacheLocation: "localStorage" }
});

async function demarrer() {
  try {
    await pca.initialize();
    const r = await pca.handleRedirectPromise();
    const compte = r?.account || pca.getActiveAccount() || pca.getAllAccounts()[0];
    if (!compte) { S.etat = "connexion"; return render(); }
    pca.setActiveAccount(compte);
    S.compte = compte;
    const roles = compte.idTokenClaims?.roles || [];
    S.role = RANG.find((x) => roles.includes(x)) || null;
    if (!S.role) { S.etat = "sansRole"; return render(); }
    S.etat = "chargement"; render();
    await charger();
    S.etat = "pret"; render();
  } catch (e) {
    console.error(e);
    const m = String(e?.errorMessage || e?.message || e);
    if (/AADSTS50105/.test(m)) { S.etat = "connexion"; S.erreur = "Votre compte n'a pas accès à cette plateforme. Demandez l'accès à l'administrateur."; }
    else { S.etat = S.compte ? "erreur" : "connexion"; S.erreur = m; }
    render();
  }
}
const connecter = () => pca.loginRedirect({ scopes: SCOPES });
// Déconnexion de la plateforme seulement : la session Microsoft du navigateur reste ouverte.
const deconnecter = () => pca.logoutRedirect({ account: S.compte, onRedirectNavigate: () => false }).then(() => location.reload());

async function jeton() {
  try {
    return (await pca.acquireTokenSilent({ scopes: SCOPES, account: S.compte })).accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) { await pca.acquireTokenRedirect({ scopes: SCOPES, account: S.compte }); return new Promise(() => {}); }
    throw e;
  }
}

/* ---------- Microsoft Graph ---------- */
async function graph(methode, chemin, corps, entetes = {}) {
  const h = { Authorization: "Bearer " + (await jeton()), ...entetes };
  if (corps !== undefined) h["Content-Type"] = "application/json";
  const r = await fetch(chemin.startsWith("http") ? chemin : GRAPH + chemin, { method: methode, headers: h, body: corps === undefined ? undefined : JSON.stringify(corps) });
  if (r.status === 204) return null;
  const t = await r.text();
  let j = null; try { j = t ? JSON.parse(t) : null; } catch { /* réponse non JSON */ }
  if (!r.ok) { const e = new Error(j?.error?.message || r.statusText || "Erreur " + r.status); e.status = r.status; throw e; }
  return j;
}
async function tout(chemin) {
  const out = []; let url = chemin;
  while (url) { const j = await graph("GET", url); out.push(...j.value); url = j["@odata.nextLink"]; }
  return out;
}
const L = (liste) => `/sites/${S.siteId}/lists/${liste}`;

/* Conversion d'une ligne SharePoint en objet de la page */
const auteur = (it) => it.lastModifiedBy?.user?.displayName || "";
const versProjet = (it) => { const f = it.fields; return {
  id: String(it.id), etag: it.eTag, no: f.NoProjet ?? null, titre: f.Title || "", effort: f.NiveauEffort || "", statut: f.StatutProjet || "",
  comites: Array.isArray(f.Comites) ? f.Comites : [], etape: f.ProchaineEtape || "", porteurId: f.PorteurProjetLookupId ? String(f.PorteurProjetLookupId) : "",
  porteurAutre: f.AutrePorteur || "", description: f.DescriptionProjet || "", ferme: !!f.ProjetFerme, modifPar: auteur(it), modifLe: it.lastModifiedDateTime }; };
const versTache = (it) => { const f = it.fields; return {
  id: String(it.id), etag: it.eTag, projetId: f.ProjetLookupId ? String(f.ProjetLookupId) : "", titre: f.Title || "",
  respId: f.ResponsableLookupId ? String(f.ResponsableLookupId) : "", respAutre: f.AutreResponsable || "", statut: f.Statut || "À faire",
  echeance: (f.Echeance || "").slice(0, 10), notes: f.NotesEtape || "", modifPar: auteur(it), modifLe: it.lastModifiedDateTime }; };
const versPriorite = (it) => { const f = it.fields; return {
  id: String(it.id), semaine: (f.Semaine || "").slice(0, 10),
  projets: (Array.isArray(f.Projets) ? f.Projets : []).map((x) => String(x.LookupId)) }; };

async function charger() {
  if (!S.siteId) S.siteId = (await graph("GET", `/sites/${C.site}?$select=id`)).id;
  const [p, t, pr] = await Promise.all([
    tout(`${L(C.listes.projets)}/items?$expand=fields&$top=500`),
    tout(`${L(C.listes.taches)}/items?$expand=fields&$top=999`),
    tout(`${L(C.listes.priorites)}/items?$expand=fields&$top=500`),
    S.personnes.length ? null : chargerPersonnes(),
    S.choix.comites.length ? null : chargerChoix()
  ]);
  S.projets = p.map(versProjet);
  S.taches = t.map(versTache);
  S.priorites = {};
  for (const x of pr.map(versPriorite)) if (x.semaine) S.priorites[x.semaine] = x;
  S.chargeLe = Date.now();
}
async function chargerPersonnes() {
  // Seulement les personnes (pas les groupes) qui ont un compte du Sanctuaire
  const items = await tout(`${L(C.listes.personnes)}/items?$expand=fields($select=Title,EMail,UserName,ContentType,Deleted)&$top=999`);
  S.personnes = items.filter((it) => it.fields.ContentType === "Person" && !it.fields.Deleted)
    .map((it) => ({ id: String(it.id), nom: it.fields.Title || "", courriel: (it.fields.EMail || it.fields.UserName || "").toLowerCase() }))
    .filter((x) => x.courriel.includes("@") && x.nom).sort((a, b) => a.nom.localeCompare(b.nom, "fr"));
  const moi = (S.compte.username || "").toLowerCase();
  S.moiId = S.personnes.find((x) => x.courriel === moi)?.id || items.find((it) => (it.fields.UserName || "").toLowerCase() === moi)?.id || null;
  if (S.moiId) S.moiId = String(S.moiId);
}
async function chargerChoix() {
  const cols = (await graph("GET", `${L(C.listes.projets)}/columns?$select=name,choice`)).value;
  S.choix.comites = cols.find((c) => c.name === "Comites")?.choice?.choices || [];
  S.choix.effort = cols.find((c) => c.name === "NiveauEffort")?.choice?.choices || [];
}
async function relireItem(liste, id) { return graph("GET", `${L(liste)}/items/${id}?$expand=fields`); }
function remplacer(tableau, objet) { const i = tableau.findIndex((x) => x.id === objet.id); if (i >= 0) tableau[i] = objet; else tableau.push(objet); }

/* ---------- Calculs ---------- */
const tachesDe = (p) => S.taches.filter((t) => t.projetId === p.id);
const projetDe = (t) => S.projets.find((p) => p.id === t.projetId);
const nomPersonne = (id) => S.personnes.find((x) => x.id === id)?.nom || "";
const nomResp = (t) => (t.respId ? nomPersonne(t.respId) || "(personne inconnue)" : t.respAutre);
const nomPorteur = (p) => (p.porteurId ? nomPersonne(p.porteurId) || "(personne inconnue)" : p.porteurAutre);

function signaux(p, debut) {
  const fin = ajout(debut, 6), de = debut > auj ? debut : auj, ouv = tachesDe(p).filter((t) => t.statut !== "Terminé");
  return {
    late: ouv.filter((t) => t.echeance && jma(t.echeance) < auj).length,
    sem: ouv.filter((t) => t.echeance && jma(t.echeance) >= de && jma(t.echeance) <= fin).length,
    nodate: ouv.filter((t) => !t.echeance).length,
    cours: ouv.filter((t) => t.statut === "En cours").length,
    ouv: ouv.length
  };
}
function statutProjet(p) {
  const ts = tachesDe(p);
  if (!ts.length) return "Tâches à définir";
  if (ts.every((t) => t.statut === "Terminé")) return "Terminé";
  if (ts.some((t) => t.statut !== "À faire")) return "En cours";
  return "À faire";
}
function prochaine(p) {
  const ouv = tachesDe(p).filter((t) => t.statut !== "Terminé");
  ouv.sort((a, b) => (a.statut === "En cours" ? 0 : 1) - (b.statut === "En cours" ? 0 : 1) || (a.echeance || "9999").localeCompare(b.echeance || "9999") || a.id - b.id);
  return ouv[0];
}
function texteEtape(p) {
  const n = prochaine(p);
  if (!n) return "";
  return `${n.titre} (${nomResp(n) || "responsable à désigner"}, ${n.echeance ? fr(jma(n.echeance)) : "sans échéance"})`;
}

/* ---------- Droits (appliqués par la page) ---------- */
const estAdmin = () => S.role === "Administrateur";
const aMoi = (t) => !!S.moiId && t.respId === S.moiId;
const peutModifierTache = (t) => estAdmin() || aMoi(t);
const peutAjouterTache = () => estAdmin() || S.role === "Directeur";
const peutVoir = (p) => S.role !== "Collaborateur" || tachesDe(p).some(aMoi);

/* ---------- Affichage ---------- */
function toast(m, err) {
  const t = document.getElementById("toast"); t.textContent = m; t.className = "toast" + (err ? " err" : ""); t.hidden = false;
  clearTimeout(toast.h); toast.h = setTimeout(() => (t.hidden = true), err ? 7000 : 3000);
}

function render() {
  const app = document.getElementById("app");
  if (S.etat === "demarrage") { app.innerHTML = `<div class="centre">Chargement…</div>`; return; }
  if (S.etat === "connexion") { app.innerHTML = ecranConnexion(); document.getElementById("ms").onclick = connecter; return; }
  if (S.etat === "sansRole") {
    app.innerHTML = ecranMessage("Accès non attribué", `Votre compte (${esc(S.compte.username)}) est reconnu, mais aucun rôle ne lui est donné dans cette plateforme. Demandez l'accès à l'administrateur.`);
    return lierSortie();
  }
  if (S.etat === "chargement") { app.innerHTML = `<div class="centre">Lecture des projets…</div>`; return; }
  if (S.etat === "erreur") {
    app.innerHTML = ecranMessage("Les projets n'ont pas pu être lus", `<div class="err">${esc(S.erreur)}</div><p style="margin-top:14px"><button class="btn" id="reessayer">Réessayer</button></p>`);
    document.getElementById("reessayer").onclick = () => { S.etat = "chargement"; render(); charger().then(() => { S.etat = "pret"; render(); }).catch((e) => { S.etat = "erreur"; S.erreur = e.message; render(); }); };
    return lierSortie();
  }
  const y = window.scrollY;
  const k = cle(U.semaine), prio = S.priorites[k]?.projets || [];
  const visibles = S.projets.filter(peutVoir);
  const actifs = visibles.filter((p) => !p.ferme), fermes = visibles.filter((p) => p.ferme);
  let liste = actifs.filter((p) => !U.filtre || p.comites.includes(U.filtre));
  if (U.mesTaches) liste = liste.filter((p) => tachesDe(p).some(aMoi) || (S.moiId && p.porteurId === S.moiId));
  liste.sort((a, b) => (prio.includes(b.id) - prio.includes(a.id)) || (a.no ?? 9999) - (b.no ?? 9999));
  const comites = [...new Set(actifs.flatMap((p) => p.comites))];
  app.innerHTML = `<div class="wrap">
    <header class="top">
      <div><div class="kicker">Basilique Sainte-Anne-de-Beaupré</div><h1>Projets de la Basilique</h1></div>
      <div class="me"><b>${esc(S.compte.name || S.compte.username)}</b><span class="role">${esc(S.role)}</span>
        <div class="rights">${esc(ROLES[S.role])}</div>
        <div class="links"><button class="link" id="actualiser">Actualiser</button><button class="link" id="sortir">Se déconnecter</button></div></div>
    </header>
    ${S.moiId ? "" : `<div class="alerte" style="margin-top:14px">Votre compte n'est pas encore connu du site Comité des directions : vous ne pouvez donc pas être porteur de tâches. L'administrateur peut vous y ajouter.</div>`}
    ${blocSemaine(actifs, prio)}
    <div class="filters" role="group" aria-label="Filtres">
      <button class="chip" data-f="" aria-pressed="${!U.filtre}">Tous les comités</button>
      ${comites.map((c) => `<button class="chip" data-f="${esc(c)}" aria-pressed="${U.filtre === c}">${esc(c)}</button>`).join("")}
      <span class="sep"></span>
      <button class="chip" id="mes" aria-pressed="${U.mesTaches}">Seulement mes tâches</button>
      ${estAdmin() ? `<button class="btn push" id="nouveauProjet">+ Nouveau projet</button>` : ""}
    </div>
    ${U.edition?.type === "nouveauProjet" ? formProjet(null) : ""}
    <div class="list">${liste.map((p) => ligne(p, prio)).join("") || `<div class="empty-week">Aucun projet avec ces filtres.</div>`}</div>
    ${fermes.length ? `<div class="fermes"><button class="link" id="voirFermes">${U.voirFermes ? "Masquer" : "Afficher"} les projets terminés (${fermes.length})</button>
      ${U.voirFermes ? `<div class="list" style="margin-top:8px">${fermes.sort((a, b) => (a.no ?? 0) - (b.no ?? 0)).map((p) => ligne(p, prio)).join("")}</div>` : ""}</div>` : ""}
    ${estAdmin() ? blocAcces() : ""}
  </div>`;
  lier();
  window.scrollTo(0, y);
}

function ecranConnexion() {
  return `<div class="login"><div class="login-box">
    <div class="kicker">Basilique Sainte-Anne-de-Beaupré</div>
    <h1>Projets de la Basilique</h1>
    <p>Connectez-vous avec votre compte Microsoft du Sanctuaire.</p>
    ${S.erreur ? `<p class="err">${esc(S.erreur)}</p>` : ""}
    <button class="ms" id="ms">Se connecter avec Microsoft</button>
  </div></div>`;
}
function ecranMessage(titre, corps) {
  return `<div class="login"><div class="login-box">
    <div class="kicker">Projets de la Basilique</div><h1>${titre}</h1><div style="color:var(--muted);margin-top:10px">${corps}</div>
    <p style="margin-top:18px"><button class="link" id="sortir">Se déconnecter</button></p></div></div>`;
}
function lierSortie() { const b = document.getElementById("sortir"); if (b) b.onclick = deconnecter; }

function blocSemaine(actifs, prio) {
  const fin = ajout(U.semaine, 6), courante = cle(U.semaine) === cle(lundi(auj));
  const titre = courante ? "Cette semaine" : U.semaine > auj ? "Semaine à venir" : "Semaine passée";
  const retenus = prio.map((id) => S.projets.find((p) => p.id === id)).filter((p) => p && peutVoir(p));
  const admin = estAdmin();
  const sugg = actifs.filter((p) => !prio.includes(p.id)).map((p) => ({ p, s: signaux(p, U.semaine) }))
    .map((x) => ({ ...x, poids: x.s.late * 3 + x.s.sem * 2 + x.s.cours })).filter((x) => x.poids > 0)
    .sort((a, b) => b.poids - a.poids).slice(0, 3);
  return `<section class="week" aria-label="Priorités de la semaine">
    <div class="week-head"><h2>${titre} : nos priorités</h2>
      <div class="nav-week"><button id="prec" aria-label="Semaine précédente">‹</button><span>du ${fr(U.semaine)} au ${fr(fin)} ${fin.getFullYear()}</span><button id="suiv" aria-label="Semaine suivante">›</button></div></div>
    <p class="hint">${admin ? `Choisissez au plus ${C.maxPriorites} projets où mettre l'effort cette semaine (étoile ☆ ou bouton « Retenir »). Les autres projets restent dans la liste, sans pression.` : "Les projets choisis par la direction pour cette semaine."}</p>
    ${retenus.length ? `<div class="pcards">${retenus.map((p) => carte(p, true)).join("")}</div>` : `<div class="empty-week">Aucune priorité choisie pour cette semaine${admin ? " : voyez les suggestions ci-dessous." : "."}</div>`}
    ${admin && sugg.length && retenus.length < C.maxPriorites ? `<div class="sub">Suggestions selon les échéances</div><div class="pcards">${sugg.map((x) => carte(x.p, false)).join("")}</div>` : ""}
  </section>`;
}
function carte(p, retenu) {
  const s = signaux(p, U.semaine), fin = ajout(U.semaine, 6);
  const raisons = [s.late && `${s.late} en retard`, s.sem && `${s.sem} à faire cette semaine`, s.cours && `${s.cours} en cours`].filter(Boolean).join(" · ");
  const aFaire = tachesDe(p).filter((t) => t.statut !== "Terminé" && ((t.echeance && jma(t.echeance) <= fin) || t.statut === "En cours")).slice(0, 4);
  return `<div class="pcard ${retenu ? "" : "sugg"}">
    <h3>${esc(p.titre)}</h3>
    <div class="why">N° ${esc(p.no)}${nomPorteur(p) ? ` · porté par ${esc(court(nomPorteur(p)))}` : ""} · ${raisons || "aucune échéance cette semaine"}</div>
    ${aFaire.length ? `<ul>${aFaire.map((t) => `<li>${esc(t.titre)} — <i>${esc(court(nomResp(t)) || "à désigner")}</i>${t.echeance ? `, ${fr(jma(t.echeance))}` : ""}</li>`).join("")}</ul>` : ""}
    <div class="actions">${estAdmin() ? (retenu ? `<button class="btn ghost" data-prio="${p.id}">Retirer</button>` : `<button class="btn" data-prio="${p.id}">Retenir</button>`) : ""}
      <button class="btn ghost" data-voir="${p.id}">Voir les tâches</button></div>
  </div>`;
}

function ligne(p, prio) {
  const s = signaux(p, lundi(auj)), ouvert = U.ouverts.has(p.id), estPrio = prio.includes(p.id);
  const ts = tachesDe(p), fait = ts.filter((t) => t.statut === "Terminé").length, tot = ts.length, pc = tot ? Math.round(fait / tot * 100) : 0;
  const n = prochaine(p), st = p.ferme ? "Projet terminé" : statutProjet(p), porteur = nomPorteur(p);
  const taches = ts.filter((t) => !U.mesTaches || aMoi(t));
  const finies = taches.filter((t) => t.statut === "Terminé");
  const montrer = U.voirTerminees.has(p.id) ? taches : taches.filter((t) => t.statut !== "Terminé" || (U.edition?.type === "tache" && U.edition.id === t.id));
  const admin = estAdmin();
  return `<div class="proj ${ouvert ? "open" : ""} ${estPrio ? "prio" : ""} ${p.ferme ? "ferme" : ""}">
    <div class="head" data-ouvrir="${p.id}" role="button" tabindex="0" aria-expanded="${ouvert}">
      <span class="no">${esc(p.no)}</span>
      <div style="min-width:0"><div class="pname">${esc(p.titre)}</div>
        <div class="meta">${porteur ? `<span class="tag porteur">Porteur : ${esc(porteur)}</span>` : ""}${p.comites.map((c) => `<span class="tag">${esc(c)}</span>`).join("")}
          ${!p.ferme && s.late ? `<span class="sig s-late">${s.late} en retard</span>` : ""}
          ${!p.ferme && s.sem ? `<span class="sig s-week">${s.sem} cette semaine</span>` : ""}
          ${!p.ferme && s.nodate ? `<span class="sig s-nodate">${s.nodate} sans échéance</span>` : ""}</div>
        ${n && !p.ferme ? `<div class="next">Prochaine étape : <b>${esc(n.titre)}</b> — ${esc(court(nomResp(n)) || "responsable à désigner")}</div>` : ""}
      </div>
      <div class="prog"><div class="bar"><i style="width:${pc}%"></i></div><div class="pct"><span class="pstat">${st}</span><span>${fait} / ${tot} tâches</span></div></div>
      <button class="star ${estPrio ? "on" : ""}" data-prio="${p.id}" ${admin && !p.ferme ? "" : "disabled"} title="${estPrio ? "Priorité de la semaine" : admin ? "Mettre en priorité cette semaine" : ""}" aria-label="Priorité">${estPrio ? "★" : "☆"}</button>
    </div>
    ${ouvert ? `
      ${U.edition?.type === "projet" && U.edition.id === p.id ? formProjet(p) : `<div class="pdetail">
        ${p.description ? `<div class="desc">${esc(p.description)}</div>` : ""}
        ${p.effort ? `<span><span class="lab">Niveau d'effort :</span> ${esc(p.effort)}</span>` : ""}
        ${!porteur && admin ? `<span class="lab">Aucun porteur du projet</span>` : ""}
        ${admin ? `<button class="btn ghost push" data-modif-projet="${p.id}">Modifier le projet</button>` : ""}
      </div>`}
      <div class="tasks">
        ${montrer.map((t) => tache(t)).join("") || `<div class="tnote" style="padding:8px 0">${U.mesTaches ? "Aucune tâche à votre nom." : "Aucune tâche ouverte."}</div>`}
        ${U.edition?.type === "nouvelleTache" && U.edition.projetId === p.id ? formTache(U.edition) : ""}
        <div class="tasks-foot">
          ${peutAjouterTache() && !p.ferme && !(U.edition?.type === "nouvelleTache" && U.edition.projetId === p.id) ? `<button class="btn ghost" data-ajout="${p.id}">+ Ajouter une tâche</button>` : ""}
          ${finies.length ? `<button class="link" data-terminees="${p.id}">${U.voirTerminees.has(p.id) ? "Masquer" : "Afficher"} les tâches terminées (${finies.length})</button>` : ""}
        </div>
      </div>` : ""}
  </div>`;
}

function tache(t) {
  if (U.edition?.type === "tache" && U.edition.id === t.id) return formTache(U.edition, t);
  const d = t.echeance ? jma(t.echeance) : null, late = d && d < auj && t.statut !== "Terminé";
  const modif = peutModifierTache(t), qui = nomResp(t);
  return `<div class="task ${t.statut === "Terminé" ? "done" : ""} ${modif ? "edit" : ""}" ${modif ? `data-modif-tache="${t.id}" tabindex="0" title="Cliquer pour modifier"` : ""}>
    <div>${modif ? `<button class="pill" data-s="${esc(t.statut)}" data-cycle="${t.id}" title="Cliquer pour passer au statut suivant">${esc(t.statut)}</button>` : `<span class="pill" data-s="${esc(t.statut)}">${esc(t.statut)}</span>`}</div>
    <div><div class="ttext">${esc(t.titre)}</div>${t.notes ? `<div class="tnote">${esc(t.notes)}</div>` : ""}</div>
    <div class="who ${qui ? "" : "none"}">${esc(qui || "À désigner")}${!t.respId && t.respAutre ? ` <span class="tnote">(sans compte)</span>` : ""}</div>
    <div class="due ${late ? "late" : d ? "" : "none"}">${d ? frA(d) : "—"}</div>
  </div>`;
}

function optionsPersonnes(v) {
  return `<option value="" ${!v ? "selected" : ""}>— À désigner —</option>
    ${S.personnes.map((x) => `<option value="${x.id}" ${v === x.id ? "selected" : ""}>${esc(x.nom)}</option>`).join("")}
    <option value="autre" ${v === "autre" ? "selected" : ""}>Autre personne (sans compte)…</option>`;
}
function blocConflit(e) {
  if (!e.conflit) return "";
  if (e.conflit.supprime) return `<div class="alerte">Cette ligne a été supprimée par quelqu'un d'autre pendant que vous la modifiiez. Vos changements ne sont pas enregistrés.
    <div class="f-actions"><button class="btn ghost" data-annuler>Fermer</button></div></div>`;
  return `<div class="alerte">Pendant que vous travailliez, <b>${esc(e.conflit.par)}</b> a modifié cette ligne (${esc(quand(e.conflit.le))}). Rien n'a encore été enregistré.
    <div class="f-actions"><button class="btn" data-forcer>Garder mes changements</button><button class="btn ghost" data-voir-version>Voir sa version (abandonner les miens)</button></div></div>`;
}
function formTache(e, t) {
  const v = e.v, admin = estAdmin(), nouvelle = e.type === "nouvelleTache";
  return `<div class="form" data-form>
    ${nouvelle ? `<h3>Nouvelle tâche</h3>` : ""}
    <label class="plein">Tâche<textarea data-champ="titre" rows="2" maxlength="255">${esc(v.titre)}</textarea></label>
    <label>Porteur<select data-champ="porteur">${optionsPersonnes(v.porteur)}</select></label>
    ${v.porteur === "autre" ? `<label>Nom de la personne<input data-champ="autre" maxlength="100" value="${esc(v.autre)}" placeholder="Prénom et nom"></label>` : ""}
    <div class="champ statut">Statut<div class="seg" role="group" aria-label="Statut">${ORDRE.map((s) => `<button type="button" data-s="${s}" data-statut="${s}" aria-pressed="${v.statut === s}">${s}</button>`).join("")}</div></div>
    <label>Échéance<input type="date" data-champ="echeance" value="${esc(v.echeance)}"></label>
    <label class="plein">Notes / prochaine étape<textarea data-champ="notes" rows="2">${esc(v.notes)}</textarea></label>
    ${blocConflit(e)}
    <div class="f-actions">
      <button class="btn" data-enregistrer ${U.occupe ? "disabled" : ""}>Enregistrer</button>
      <button class="btn ghost" data-annuler>Annuler</button>
      ${admin && !nouvelle ? `<button class="btn danger ${U.supprimer === t.id ? "sure" : ""}" data-supprimer="${t.id}">${U.supprimer === t.id ? "Confirmer la suppression" : "Supprimer"}</button>` : ""}
      ${t?.modifLe ? `<span class="f-info">Dernière modification : ${esc(t.modifPar)}, ${esc(quand(t.modifLe))}</span>` : ""}
    </div>
  </div>`;
}
function formProjet(p) {
  const e = U.edition, v = e.v;
  return `<div class="form ${p ? "projet" : "nouveau"}" data-form>
    <h3>${p ? "Modifier le projet" : "Nouveau projet"}</h3>
    <label class="plein">Nom du projet<input data-champ="titre" maxlength="255" value="${esc(v.titre)}"></label>
    <label>N°<input type="number" min="1" step="1" data-champ="no" value="${esc(v.no)}"></label>
    <label>Porteur du projet<select data-champ="porteur">${optionsPersonnes(v.porteur)}</select></label>
    ${v.porteur === "autre" ? `<label>Nom de la personne<input data-champ="autre" maxlength="100" value="${esc(v.autre)}" placeholder="Prénom et nom"></label>` : ""}
    <label>Niveau d'effort<select data-champ="effort"><option value="">—</option>${S.choix.effort.map((c) => `<option ${v.effort === c ? "selected" : ""}>${esc(c)}</option>`).join("")}</select></label>
    <div class="champ plein">Comités<div class="coches">${S.choix.comites.map((c) => `<label><input type="checkbox" data-comite="${esc(c)}" ${v.comites.includes(c) ? "checked" : ""}>${esc(c)}</label>`).join("")}</div></div>
    <label class="plein">Description<textarea data-champ="description" rows="3" placeholder="En deux ou trois phrases : le but du projet.">${esc(v.description)}</textarea></label>
    ${blocConflit(e)}
    <div class="f-actions">
      <button class="btn" data-enregistrer ${U.occupe ? "disabled" : ""}>Enregistrer</button>
      <button class="btn ghost" data-annuler>Annuler</button>
      ${p ? `<button class="btn ghost" data-fermer-projet="${p.id}">${p.ferme ? "Rouvrir le projet" : "Terminer le projet"}</button>` : ""}
      ${p?.modifLe ? `<span class="f-info">Dernière modification : ${esc(p.modifPar)}, ${esc(quand(p.modifLe))}</span>` : ""}
    </div>
  </div>`;
}

function blocAcces() {
  return `<section class="access" aria-label="Accès">
    <h2>Accès à la plateforme</h2>
    <p class="hint">Visible par l'administrateur seulement. Seules les personnes inscrites dans Entra peuvent ouvrir la page, avec le rôle qui leur est donné. Une personne doit se déconnecter puis se reconnecter pour voir un nouveau rôle.</p>
    <table><thead><tr><th>Rôle</th><th>Ce qu'il permet</th></tr></thead><tbody>
      ${RANG.map((r) => `<tr><td>${r}</td><td class="tnote">${esc(ROLES[r])}</td></tr>`).join("")}
    </tbody></table>
    <p style="margin:12px 0 0"><a class="btn ghost" href="${esc(C.lienAcces)}" target="_blank" rel="noopener" style="text-decoration:none">Donner ou retirer un accès dans Entra</a></p>
  </section>`;
}

/* ---------- Fiches : ouverture, saisie ---------- */
const sale = () => U.edition && JSON.stringify(U.edition.v) !== U.edition.initial;
function ouvrir(edition) {
  if (U.edition && sale()) { toast("Enregistrez ou annulez d'abord la fiche ouverte."); return false; }
  edition.initial = JSON.stringify(edition.v);
  U.edition = edition; U.supprimer = null; render();
  document.querySelector("[data-form] [data-champ]")?.focus();
  return true;
}
const valeursTache = (t) => ({ titre: t.titre, porteur: t.respId || (t.respAutre ? "autre" : ""), autre: t.respAutre, statut: t.statut, echeance: t.echeance, notes: t.notes });
const valeursProjet = (p) => ({ titre: p.titre, no: p.no ?? "", porteur: p.porteurId || (p.porteurAutre ? "autre" : ""), autre: p.porteurAutre, effort: p.effort, comites: [...p.comites], description: p.description });
function fermerFiche() { U.edition = null; U.supprimer = null; render(); }

/* ---------- Enregistrement ---------- */
async function occuper(f) {
  if (U.occupe) return;
  U.occupe = true; document.querySelectorAll("[data-enregistrer]").forEach((b) => (b.disabled = true));
  try { await f(); }
  catch (e) { console.error(e); toast("Rien n'a été enregistré : " + e.message, true); }
  finally { U.occupe = false; document.querySelectorAll("[data-enregistrer]").forEach((b) => (b.disabled = false)); }
}

// Vérifie que personne n'a modifié la ligne depuis qu'on l'a lue. Retourne null si tout va bien.
async function conflit(liste, obj) {
  try {
    const it = await graph("GET", `${L(liste)}/items/${obj.id}?$select=id,eTag,lastModifiedBy,lastModifiedDateTime`);
    return it.eTag === obj.etag ? null : { par: auteur(it) || "quelqu'un", le: it.lastModifiedDateTime };
  } catch (e) { if (e.status === 404) return { supprime: true }; throw e; }
}
async function ecrire(liste, obj, champs, forcer) {
  if (!forcer) { const c = await conflit(liste, obj); if (c) return c; }
  try { await graph("PATCH", `${L(liste)}/items/${obj.id}/fields`, champs, forcer ? {} : { "If-Match": obj.etag }); }
  catch (e) {
    if (e.status === 412) return { par: "quelqu'un", le: new Date().toISOString() };
    if (e.status === 404) return { supprime: true };
    throw e;
  }
  return null;
}

// Garde à jour le statut et la prochaine étape du projet dans le registre (comme dans l'Excel).
async function majProjet(p) {
  if (!p) return;
  const st = p.ferme ? "Terminé" : statutProjet(p), et = texteEtape(p);
  if (st === p.statut && et === p.etape) return;
  await graph("PATCH", `${L(C.listes.projets)}/items/${p.id}/fields`, { StatutProjet: st, ProchaineEtape: et });
  remplacer(S.projets, versProjet(await relireItem(C.listes.projets, p.id)));
}

function champsTache(v) {
  const autre = v.porteur === "autre" ? v.autre.trim() : "";
  return {
    Title: v.titre.trim().slice(0, 255), Statut: v.statut, Echeance: versSP(v.echeance), NotesEtape: v.notes.trim(),
    ResponsableLookupId: v.porteur && v.porteur !== "autre" ? v.porteur : null, AutreResponsable: autre, MiseAJour: versSP(cle(auj))
  };
}
async function enregistrerTache(forcer) {
  const e = U.edition, v = e.v;
  if (!v.titre.trim()) return toast("Écrivez d'abord la tâche.", true);
  if (v.porteur === "autre" && !v.autre.trim()) return toast("Écrivez le nom de la personne sans compte.", true);
  const champs = champsTache(v);
  if (e.type === "nouvelleTache") {
    for (const k of Object.keys(champs)) if (champs[k] === null || champs[k] === "") delete champs[k];
    champs.ProjetLookupId = e.projetId;
    const it = await graph("POST", `${L(C.listes.taches)}/items`, { fields: champs });
    S.taches.push(versTache(await relireItem(C.listes.taches, it.id)));
  } else {
    const t = S.taches.find((x) => x.id === e.id);
    const c = await ecrire(C.listes.taches, t, champs, forcer);
    if (c) { e.conflit = c; return render(); }
    remplacer(S.taches, versTache(await relireItem(C.listes.taches, t.id)));
  }
  await majProjet(S.projets.find((p) => p.id === (e.projetId || S.taches.find((x) => x.id === e.id)?.projetId)));
  U.edition = null; render(); toast("Enregistré.");
}
async function changerStatut(id) {
  const t = S.taches.find((x) => x.id === id);
  const statut = ORDRE[(ORDRE.indexOf(t.statut) + 1) % ORDRE.length];
  const c = await ecrire(C.listes.taches, t, { Statut: statut, MiseAJour: versSP(cle(auj)) });
  if (c) {
    toast(c.supprime ? "Cette tâche a été supprimée entre-temps." : `${c.par} vient de modifier cette tâche : la page est mise à jour, recommencez au besoin.`, true);
    await charger(); return render();
  }
  remplacer(S.taches, versTache(await relireItem(C.listes.taches, t.id)));
  await majProjet(projetDe(t));
  render(); toast(`Statut : ${statut}. Enregistré.`);
}
async function supprimerTache(id) {
  const t = S.taches.find((x) => x.id === id), p = projetDe(t);
  await graph("DELETE", `${L(C.listes.taches)}/items/${id}`);
  S.taches = S.taches.filter((x) => x.id !== id);
  await majProjet(p);
  U.edition = null; U.supprimer = null; render();
  toast("Tâche supprimée. Elle reste récupérable dans la corbeille du site pendant 93 jours.");
}

function champsProjet(v) {
  return {
    Title: v.titre.trim().slice(0, 255), NoProjet: Number(v.no), NiveauEffort: v.effort || null,
    "Comites@odata.type": "Collection(Edm.String)", Comites: v.comites,
    PorteurProjetLookupId: v.porteur && v.porteur !== "autre" ? v.porteur : null,
    AutrePorteur: v.porteur === "autre" ? v.autre.trim() : "", DescriptionProjet: v.description.trim()
  };
}
async function enregistrerProjet(forcer) {
  const e = U.edition, v = e.v;
  if (!v.titre.trim()) return toast("Écrivez le nom du projet.", true);
  if (!Number.isInteger(Number(v.no)) || Number(v.no) < 1) return toast("Le N° doit être un nombre entier.", true);
  if (S.projets.some((p) => p.no === Number(v.no) && p.id !== e.id)) return toast(`Le N° ${v.no} est déjà pris par un autre projet.`, true);
  if (v.porteur === "autre" && !v.autre.trim()) return toast("Écrivez le nom de la personne sans compte.", true);
  const champs = champsProjet(v);
  if (e.type === "nouveauProjet") {
    for (const k of Object.keys(champs)) if (champs[k] === null || champs[k] === "") delete champs[k];
    if (!v.comites.length) { delete champs.Comites; delete champs["Comites@odata.type"]; }
    champs.StatutProjet = "Tâches à définir";
    const it = await graph("POST", `${L(C.listes.projets)}/items`, { fields: champs });
    const p = versProjet(await relireItem(C.listes.projets, it.id));
    S.projets.push(p); U.ouverts.add(p.id);
  } else {
    const p = S.projets.find((x) => x.id === e.id);
    const c = await ecrire(C.listes.projets, p, champs, forcer);
    if (c) { e.conflit = c; return render(); }
    remplacer(S.projets, versProjet(await relireItem(C.listes.projets, p.id)));
    await majProjet(S.projets.find((x) => x.id === e.id));   // le nom du porteur peut changer la prochaine étape
  }
  U.edition = null; render(); toast("Projet enregistré.");
}
async function fermerProjet(id) {
  const p = S.projets.find((x) => x.id === id), ferme = !p.ferme;
  const c = await ecrire(C.listes.projets, p, { ProjetFerme: ferme, StatutProjet: ferme ? "Terminé" : statutProjet(p) });
  if (c) { U.edition.conflit = c; return render(); }
  remplacer(S.projets, versProjet(await relireItem(C.listes.projets, id)));
  U.edition = null;
  if (ferme) U.ouverts.delete(id);
  render(); toast(ferme ? "Projet terminé : il est rangé dans « Projets terminés »." : "Projet rouvert.");
}

async function basculerPrio(pid) {
  if (!estAdmin()) return;
  const k = cle(U.semaine), actuel = S.priorites[k], l = actuel ? [...actuel.projets] : [];
  if (l.includes(pid)) l.splice(l.indexOf(pid), 1);
  else { if (l.length >= C.maxPriorites) return toast(`${C.maxPriorites} priorités au plus par semaine : retirez-en une d'abord.`, true); l.push(pid); }
  const champs = { "ProjetsLookupId@odata.type": "Collection(Edm.Int32)", ProjetsLookupId: l.map(Number) };
  const avant = actuel ? { ...actuel } : null;
  S.priorites[k] = { id: actuel?.id, semaine: k, projets: l }; render();   // affichage immédiat
  try {
    let id = actuel?.id;
    if (id) await graph("PATCH", `${L(C.listes.priorites)}/items/${id}/fields`, champs);
    else id = (await graph("POST", `${L(C.listes.priorites)}/items`, { fields: { Title: `${fr(U.semaine)} ${U.semaine.getFullYear()}`, Semaine: versSP(k), ...champs } })).id;
    S.priorites[k] = versPriorite(await relireItem(C.listes.priorites, id)); render();
  } catch (e) {
    console.error(e);
    if (avant) S.priorites[k] = avant; else delete S.priorites[k];
    render(); toast("La priorité n'a pas été enregistrée : " + e.message, true);
  }
}

/* ---------- Événements ---------- */
const $$ = (sel, f) => document.querySelectorAll(sel).forEach(f);
function basculerOuvert(id) { U.ouverts.has(id) ? U.ouverts.delete(id) : U.ouverts.add(id); render(); }
function lier() {
  document.getElementById("sortir").onclick = deconnecter;
  document.getElementById("actualiser").onclick = () => actualiser(true);
  document.getElementById("prec").onclick = () => { U.semaine = ajout(U.semaine, -7); render(); };
  document.getElementById("suiv").onclick = () => { U.semaine = ajout(U.semaine, 7); render(); };
  document.getElementById("mes").onclick = () => { U.mesTaches = !U.mesTaches; render(); };
  const vf = document.getElementById("voirFermes"); if (vf) vf.onclick = () => { U.voirFermes = !U.voirFermes; render(); };
  const np = document.getElementById("nouveauProjet");
  if (np) np.onclick = () => ouvrir({ type: "nouveauProjet", v: { titre: "", no: Math.max(0, ...S.projets.map((p) => p.no || 0)) + 1, porteur: "", autre: "", effort: "", comites: [], description: "" } });
  $$("[data-f]", (b) => (b.onclick = () => { U.filtre = b.dataset.f; render(); }));
  $$("[data-ouvrir]", (h) => {
    h.onclick = (e) => { if (!e.target.closest("button")) basculerOuvert(h.dataset.ouvrir); };
    h.onkeydown = (e) => { if ((e.key === "Enter" || e.key === " ") && e.target === h) { e.preventDefault(); basculerOuvert(h.dataset.ouvrir); } };
  });
  $$("[data-prio]", (b) => (b.onclick = () => occuper(() => basculerPrio(b.dataset.prio))));
  $$("[data-voir]", (b) => (b.onclick = () => {
    const id = b.dataset.voir; U.ouverts.add(id); U.filtre = ""; render();
    document.querySelector(`[data-ouvrir="${id}"]`)?.scrollIntoView({ behavior: "smooth", block: "start" });
  }));
  $$("[data-terminees]", (b) => (b.onclick = () => { const id = b.dataset.terminees; U.voirTerminees.has(id) ? U.voirTerminees.delete(id) : U.voirTerminees.add(id); render(); }));
  $$("[data-cycle]", (b) => (b.onclick = (e) => { e.stopPropagation(); occuper(() => changerStatut(b.dataset.cycle)); }));
  $$("[data-modif-tache]", (r) => {
    const f = () => { const t = S.taches.find((x) => x.id === r.dataset.modifTache); ouvrir({ type: "tache", id: t.id, v: valeursTache(t) }); };
    r.onclick = (e) => { if (!e.target.closest("button")) f(); };
    r.onkeydown = (e) => { if (e.key === "Enter" && e.target === r) { e.preventDefault(); f(); } };
  });
  $$("[data-ajout]", (b) => (b.onclick = () => ouvrir({ type: "nouvelleTache", projetId: b.dataset.ajout,
    v: { titre: "", porteur: estAdmin() ? "" : S.moiId || "", autre: "", statut: "À faire", echeance: "", notes: "" } })));
  $$("[data-modif-projet]", (b) => (b.onclick = () => { const p = S.projets.find((x) => x.id === b.dataset.modifProjet); ouvrir({ type: "projet", id: p.id, v: valeursProjet(p) }); }));
  $$("[data-fermer-projet]", (b) => (b.onclick = () => occuper(() => fermerProjet(b.dataset.fermerProjet))));

  // Fiche ouverte
  const e = U.edition;
  if (!e) return;
  $$("[data-form] [data-champ]", (c) => {
    c.oninput = () => { e.v[c.dataset.champ] = c.value; };
    if (c.dataset.champ === "porteur") c.onchange = () => { e.v.porteur = c.value; render(); };
  });
  $$("[data-form] [data-statut]", (b) => (b.onclick = () => { e.v.statut = b.dataset.statut; $$("[data-form] [data-statut]", (x) => x.setAttribute("aria-pressed", x === b)); }));
  $$("[data-form] [data-comite]", (c) => (c.onchange = () => { const n = c.dataset.comite; e.v.comites = c.checked ? [...new Set([...e.v.comites, n])] : e.v.comites.filter((x) => x !== n); }));
  const estProjet = e.type === "projet" || e.type === "nouveauProjet";
  $$("[data-enregistrer]", (b) => (b.onclick = () => occuper(() => (estProjet ? enregistrerProjet(false) : enregistrerTache(false)))));
  $$("[data-forcer]", (b) => (b.onclick = () => { e.conflit = null; occuper(() => (estProjet ? enregistrerProjet(true) : enregistrerTache(true))); }));
  $$("[data-voir-version]", (b) => (b.onclick = () => occuper(async () => { U.edition = null; await charger(); render(); toast("Version à jour affichée."); })));
  $$("[data-annuler]", (b) => (b.onclick = fermerFiche));
  $$("[data-supprimer]", (b) => (b.onclick = () => {
    if (U.supprimer !== b.dataset.supprimer) { U.supprimer = b.dataset.supprimer; return render(); }
    occuper(() => supprimerTache(b.dataset.supprimer));
  }));
  const form = document.querySelector("[data-form]");
  if (form) form.onkeydown = (ev) => { if (ev.key === "Escape") fermerFiche(); };
}

async function actualiser(manuel) {
  if (S.etat !== "pret") return;
  if (U.edition && sale()) { if (manuel) toast("Enregistrez ou annulez d'abord la fiche ouverte."); return; }
  try { U.edition = null; await charger(); render(); if (manuel) toast("Projets à jour."); }
  catch (e) { console.error(e); toast("Impossible d'actualiser : " + e.message, true); }
}
// Quand on revient sur l'onglet après quelques minutes, on relit les listes.
window.addEventListener("focus", () => { if (Date.now() - S.chargeLe > 3 * 60 * 1000) actualiser(false); });

demarrer();
