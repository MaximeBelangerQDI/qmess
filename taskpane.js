/*
 * QMess web 2.0 – volet Outlook (nouvel Outlook, Outlook sur le web).
 * Exporte les courriels sélectionnés en .eml dans un fichier ZIP téléchargé localement.
 */
(function () {
  "use strict";

  var VERSION = "2.0.1";
  var CATEGORIE = "QMess";
  var MAX_SELECTION = 100; // limite imposée par Outlook

  var el = {};
  var selection = [];      // éléments retournés par getSelectedItemsAsync
  var enCours = false;
  var annulation = false;
  var dernierUrl = null;

  // ---------- Enveloppes « promesse » autour des API Office ----------
  function appel(fn) {
    return new Promise(function (resolve, reject) {
      fn(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
        else reject(new Error(r.error && r.error.message ? r.error.message : "Erreur Outlook"));
      });
    });
  }

  function lireSelection() {
    return appel(function (cb) { Office.context.mailbox.getSelectedItemsAsync(cb); });
  }
  function charger(itemId) {
    return appel(function (cb) { Office.context.mailbox.loadItemByIdAsync(itemId, cb); });
  }
  function decharger(item) {
    return appel(function (cb) { item.unloadAsync(cb); }).catch(function () { /* sans gravité */ });
  }
  function enEml(item) {
    return appel(function (cb) { item.getAsFileAsync(cb); });
  }

  // ---------- Affichage ----------
  function etat(html) { el.etat.innerHTML = html; }

  function echapper(s) {
    return String(s).replace(/[&<>"]/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c];
    });
  }

  function afficherSelection() {
    el.apercu.textContent = "";
    selection.forEach(function (it) {
      var li = document.createElement("li");
      li.textContent = it.subject || "(sans objet)";
      li.title = li.textContent;
      el.apercu.appendChild(li);
    });
    var n = selection.length;
    if (n === 0) etat("Aucun courriel sélectionné.");
    else etat("<strong>" + n + "</strong> courriel" + (n > 1 ? "s" : "") + " à exporter" +
      (n >= MAX_SELECTION ? " (maximum d’Outlook atteint)" : "") + ".");
    el.exporter.disabled = n === 0 || enCours;
  }

  function rafraichir() {
    if (enCours) return;
    lireSelection().then(function (items) {
      selection = items || [];
      afficherSelection();
    }).catch(function (e) {
      selection = [];
      afficherSelection();
      etat("Impossible de lire la sélection : " + echapper(e.message));
    });
  }

  function bilan(classe, html) {
    el.bilan.className = classe;
    el.bilan.innerHTML = html;
    el.bilan.hidden = false;
  }

  // ---------- Catégorie « QMess » (remplace la propriété et la colonne du VSTO) ----------
  function preparerCategorie() {
    var maitres = Office.context.mailbox.masterCategories;
    return appel(function (cb) { maitres.getAsync(cb); }).then(function (liste) {
      var existe = (liste || []).some(function (c) { return c.displayName === CATEGORIE; });
      if (existe) return true;
      return appel(function (cb) {
        var couleurs = Office.MailboxEnums && Office.MailboxEnums.CategoryColor;
        maitres.addAsync([{ displayName: CATEGORIE, color: couleurs ? couleurs.Preset7 : "Preset7" }], cb);
      }).then(function () { return true; });
    }).catch(function () { return false; }); // ex. boîte partagée : on exporte quand même
  }

  function marquer(item) {
    return appel(function (cb) { item.categories.addAsync([CATEGORIE], cb); })
      .then(function () { return true; }, function () { return false; });
  }

  // ---------- Export ----------
  async function exporter() {
    if (enCours || selection.length === 0) return;
    enCours = true; annulation = false;
    el.exporter.disabled = true; el.annuler.hidden = false; el.annuler.disabled = false; el.bilan.hidden = true;
    el.progression.hidden = false; el.progression.max = selection.length; el.progression.value = 0;

    var zip = new QMessCore.ZipBuilder();
    var noms = {};
    var ignores = 0, nonMarques = 0, erreurs = [];
    var veutMarquer = el.marquer.checked;
    var peutMarquer = veutMarquer ? await preparerCategorie() : false;
    var lignes = el.apercu.children;
    var items = selection.slice();

    for (var i = 0; i < items.length; i++) {
      if (annulation) break;
      var it = items[i], li = lignes[i];
      etat("Export " + (i + 1) + " de " + items.length + "…");
      var charge = null;
      try {
        if (String(it.itemMode || "").toLowerCase() === "compose") {
          throw new Error("brouillon non pris en charge");
        }
        charge = await charger(it.itemId);
        var expediteur = (charge.from && charge.from.displayName) ||
          (charge.sender && charge.sender.displayName) || "";
        var date = charge.dateTimeCreated || new Date();
        var nom = QMessCore.buildFileName(date, charge.subject != null ? charge.subject : it.subject, expediteur);

        if (noms[nom.toLowerCase()]) {
          // Même règle que le VSTO : un fichier du même nom déjà présent est ignoré.
          ignores++;
          if (li) { li.className = "saute"; li.textContent = "Ignoré (doublon) : " + nom; }
        } else {
          var eml = await enEml(charge);
          zip.add(nom, QMessCore.base64ToBytes(eml), date);
          noms[nom.toLowerCase()] = true;
          if (veutMarquer) {
            var ok = peutMarquer ? await marquer(charge) : false;
            if (!ok) nonMarques++;
          }
          if (li) { li.className = "fait"; li.textContent = nom; li.title = nom; }
        }
      } catch (e) {
        erreurs.push((it.subject || "(sans objet)") + " : " + e.message);
        if (li) { li.className = "echec"; }
      } finally {
        if (charge) await decharger(charge);
      }
      el.progression.value = i + 1;
    }

    terminer(zip, ignores, nonMarques, erreurs);
  }

  function terminer(zip, ignores, nonMarques, erreurs) {
    enCours = false;
    el.annuler.hidden = true; el.progression.hidden = true;
    el.exporter.disabled = selection.length === 0;

    if (zip.count === 0) {
      etat(annulation ? "Annulé par l’utilisateur." : "Aucun courriel exporté.");
      if (erreurs.length) bilan("erreur", "Aucun fichier créé." + listeErreurs(erreurs));
      return;
    }

    var nomZip = QMessCore.zipName(new Date());
    var blob;
    try {
      blob = new Blob(zip.finish(), { type: "application/zip" });
    } catch (e) {
      bilan("erreur", "Le ZIP est trop volumineux pour être créé. Exportez moins de courriels à la fois.");
      etat("Export interrompu.");
      return;
    }
    if (dernierUrl) URL.revokeObjectURL(dernierUrl);
    dernierUrl = URL.createObjectURL(blob);

    var a = document.createElement("a");
    a.href = dernierUrl; a.download = nomZip; a.style.display = "none";
    document.body.appendChild(a); a.click(); document.body.removeChild(a);

    var html = zip.count + " courriel" + (zip.count > 1 ? "s" : "") + " dans <strong>" + echapper(nomZip) +
      "</strong> (" + taille(blob.size) + "), envoyé vers votre dossier Téléchargements.";
    if (ignores) html += "<br>Nombre de fichiers ignorés : " + ignores + ".";
    if (nonMarques) html += "<br>Catégorie « QMess » non appliquée sur " + nonMarques + " courriel(s).";
    if (annulation) html += "<br>Export interrompu avant la fin.";
    html += '<br><a href="' + dernierUrl + '" download="' + echapper(nomZip) + '">Télécharger de nouveau</a>';
    html += listeErreurs(erreurs);
    bilan(erreurs.length ? "erreur" : (ignores || nonMarques || annulation ? "alerte" : ""), html);
    etat("Export terminé.");
  }

  function listeErreurs(erreurs) {
    if (!erreurs.length) return "";
    return "<br>Non exportés : <ul>" + erreurs.map(function (e) { return "<li>" + echapper(e) + "</li>"; }).join("") + "</ul>";
  }

  function taille(o) {
    return o > 1048576 ? (o / 1048576).toFixed(1).replace(".", ",") + " Mo" : Math.max(1, Math.round(o / 1024)) + " Ko";
  }

  // ---------- Démarrage ----------
  Office.onReady(function (info) {
    ["etat", "apercu", "marquer", "progression", "exporter", "annuler", "bilan", "version"].forEach(function (id) {
      el[id] = document.getElementById(id);
    });
    el.version.textContent = "v. " + VERSION;

    if (info.host !== Office.HostType.Outlook) {
      etat("Ce volet fonctionne seulement dans Outlook.");
      return;
    }
    if (!Office.context.requirements.isSetSupported("Mailbox", "1.15")) {
      etat("Cette version d’Outlook est trop ancienne pour QMess (Mailbox 1.15 requis).");
      return;
    }

    el.exporter.addEventListener("click", exporter);
    el.annuler.addEventListener("click", function () { annulation = true; el.annuler.disabled = true; });

    Office.context.mailbox.addHandlerAsync(Office.EventType.SelectedItemsChanged, rafraichir, function () {});
    rafraichir();
  });
})();
