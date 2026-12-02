/* Extracteur des fiches navette complétées, LSDEF NOF 27.
   Lit les fiches Word retournées par les équipes, contrôle leur contenu au regard de la
   base principale et constitue la base intermédiaire, qui attend les décisions de relecture.
   Tout se passe dans le navigateur : aucun fichier n'est envoyé.
   Dépend de JSZip et de SheetJS (dossier vendor). */
(function (global) {
  'use strict';

  var W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  var W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  var VERSION = '1.1 du 2 décembre 2026';

  /* Phrases de consigne du modèle : une case qui les porte encore n'a pas été remplie. */
  var CONSIGNES = ['Code(s) de la section 2', 'La tâche, le contexte', "Ce que l'étudiant rend",
    'Ce que l’étudiant rend', 'Noms des intervenants', 'Nom, prénom, courriel'];
  var NATURES = ['E', 'O', 'TP', 'M', 'S', 'A'];
  var REGIMES_DEFAUT = [
    { nom: 'Évaluation initiale', nb: 3, nature: 4, duree: 5 },
    { nom: 'RSE avec aménagement des examens', nb: 6, nature: 7, duree: 8 },
    { nom: 'Seconde chance', nb: 9, nature: 10, duree: 11 }
  ];

  /* Colonnes de la base intermédiaire. Les feuilles de contenu reprennent exactement les
     colonnes de la base principale, précédées de l'identifiant de la fiche d'origine. */
  var COLONNES = {
    Registre_fiches: ['ID_fiche', 'Date de dépôt', 'Fichier', 'Empreinte SHA-256', 'ID_UE', 'N° UE',
      'Titre de la fiche', 'Statut', 'Bloquants', 'À vérifier', 'À discuter',
      'Relecteur 1', 'Avis relecteur 1', 'Relecteur 2', 'Décision relecteur 2', 'Intégrée le'],
    Transit: ['ID_fiche', 'ID_UE', 'Feuille cible', 'Champ', 'Valeur en base', 'Valeur extraite',
      'Écart', 'Décision', 'Valeur retenue', 'Relecteur', 'Commentaire'],
    Controles: ['ID_fiche', 'ID_UE', 'Contrôle', 'Famille', 'Résultat', 'Constat', 'Qui tranche',
      'Décision', 'Relecteur', 'Commentaire'],
    Situations: ['ID_fiche', 'ID_situation', 'ID_UE', 'Intitulé de la situation',
      'Codes des compétences visées', 'Contexte de la situation et activités des étudiants',
      'Organisation', 'Production des étudiants', 'Évaluation de cette production', 'ID_famille',
      'Niveau visé', 'Statut', 'Remarque'],
    MCCC: ['ID_fiche', 'ID_epreuve', 'ID_UE', 'ID_EC', 'Coefficient de l EC', 'Type de contrôle',
      'Pourcentage EvC', 'Régime', 'Nombre d épreuves', 'Nature de l épreuve', 'Durée de l épreuve',
      'Modalité décrite dans la fiche 2026-27', 'Destination', 'Provenance', 'Précisions (fiche 2027)'],
    Seances: ['ID_fiche', 'ID_seance', 'ID_UE', 'Ordre', 'Type', 'Intitulé de la séance', 'Intervenant',
      'Extérieur', 'Institution', 'Courriel', 'Salle souhaitée ou lieu', 'Matériel particulier',
      'Destination', 'Provenance'],
    UE_complements: ['ID_fiche', 'ID_UE', 'Responsable (fiche)', 'Équipe pédagogique',
      'Usage de l IA dans les enseignements', 'Usage de l IA dans les évaluations',
      'Indisponibilités des intervenants', 'Sorties, visites et événements',
      'Validation, nom', 'Validation, date'],
    Journal: ['ID_modif', 'Date', 'ID_UE', 'Feuille', 'Champ', 'Ancienne valeur', 'Nouvelle valeur',
      'Source (ID_fiche)', 'Raison', 'Décision', 'Validé par']
  };
  var FEUILLES_CONTENU = ['Transit', 'Controles', 'Situations', 'MCCC', 'Seances', 'UE_complements'];

  function val(x) { return (x === null || x === undefined) ? '' : String(x).trim(); }
  function norm(s) {
    return val(s).replace(/[’`]/g, "'").replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
  }
  function els(n, ns, nom) { return Array.prototype.slice.call(n.getElementsByTagNameNS(ns, nom)); }
  function enfants(n, nom) {
    return Array.prototype.slice.call(n.childNodes).filter(function (c) {
      return c.namespaceURI === W && c.localName === nom;
    });
  }

  /* ----------------------------------------------------------- lecture Word */
  function texteRun(r, sansBarre) {
    if (sansBarre) {
      var rpr = enfants(r, 'rPr')[0];
      if (rpr && (enfants(rpr, 'strike').length || enfants(rpr, 'dstrike').length)) {
        var s = enfants(rpr, 'strike')[0] || enfants(rpr, 'dstrike')[0];
        var v = s.getAttributeNS(W, 'val');
        if (v !== '0' && v !== 'false') return '';
      }
    }
    var t = '';
    Array.prototype.slice.call(r.childNodes).forEach(function (c) {
      if (c.namespaceURI !== W) return;
      if (c.localName === 't') t += c.textContent;
      else if (c.localName === 'tab') t += ' ';
      else if (c.localName === 'br' || c.localName === 'cr') t += '\n';
    });
    return t;
  }
  function texteParagraphe(p, sansBarre) {
    return els(p, W, 'r').filter(function (r) {
      /* une case à cocher porte son glyphe dans un run : on l'écarte du texte */
      var a = r.parentNode;
      while (a && a !== p) { if (a.localName === 'sdt' && els(a, W14, 'checkbox').length) return false; a = a.parentNode; }
      return true;
    }).map(function (r) { return texteRun(r, sansBarre); }).join('');
  }
  function texteBloc(n, sansBarre) {
    return els(n, W, 'p').map(function (p) { return texteParagraphe(p, sansBarre); })
      .join('\n').replace(/\n{3,}/g, '\n\n').trim();
  }
  function cases(n) {
    return els(n, W14, 'checkbox').map(function (cb) {
      var c = els(cb, W14, 'checked')[0];
      var v = c ? c.getAttributeNS(W14, 'val') : '0';
      return v === '1' || v === 'true';
    });
  }
  /* Lignes d'un tableau, chaque cellule placée à sa colonne de grille (fusions comprises). */
  function lignes(tbl) {
    return enfants(tbl, 'tr').map(function (tr) {
      var col = 0, cel = [];
      enfants(tr, 'tc').forEach(function (tc) {
        var pr = enfants(tc, 'tcPr')[0], span = 1;
        if (pr) { var g = enfants(pr, 'gridSpan')[0]; if (g) span = parseInt(g.getAttributeNS(W, 'val'), 10) || 1; }
        cel.push({ col: col, span: span, tc: tc, texte: texteBloc(tc), cases: cases(tc) });
        col += span;
      });
      return { tr: tr, cellules: cel, a: function (c) {
        for (var i = 0; i < cel.length; i++) if (c >= cel[i].col && c < cel[i].col + cel[i].span) return cel[i];
        return { texte: '', cases: [] };
      } };
    });
  }
  function rempli(t) {
    var s = norm(t);
    if (!s) return '';
    for (var i = 0; i < CONSIGNES.length; i++) if (s.indexOf(norm(CONSIGNES[i])) === 0) return '';
    return s === '§' ? '' : val(t);
  }

  function lireFiche(buf) {
    return global.JSZip.loadAsync(buf).then(function (zip) {
      var fd = zip.file('word/document.xml');
      if (!fd) throw new Error("ce fichier n'est pas un document Word (.docx).");
      var core = zip.file('docProps/core.xml');
      return Promise.all([fd.async('string'), core ? core.async('string') : Promise.resolve('')]);
    }).then(function (r) {
      var doc = new global.DOMParser().parseFromString(r[0], 'application/xml');
      var titre = '', niveau = '';
      var m = /<dc:title>([\s\S]*?)<\/dc:title>/.exec(r[1]); if (m) titre = m[1];
      m = /<cp:category>([\s\S]*?)<\/cp:category>/.exec(r[1]); if (m) niveau = m[1];
      titre = titre.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
      var corps = els(doc, W, 'body')[0];
      /* Les zones de saisie de niveau bloc (contrôles de contenu) sont dépliées : leurs
         paragraphes et tableaux prennent place dans le fil du document. */
      var blocs = [];
      (function deplier(n) {
        Array.prototype.slice.call(n.childNodes).forEach(function (c) {
          if (c.namespaceURI !== W) return;
          if (c.localName === 'p' || c.localName === 'tbl') blocs.push(c);
          else if (c.localName === 'sdt') enfants(c, 'sdtContent').forEach(deplier);
        });
      })(corps);
      return { doc: doc, titre: titre, niveau: niveau, blocs: blocs };
    });
  }

  /* Repère chaque tableau par le libellé de sa première cellule, non par son rang. */
  function decouper(f) {
    var t = { situations: [] };
    f.blocs.forEach(function (b) {
      if (b.localName !== 'tbl') return;
      var L = lignes(b); if (!L.length) return;
      var c0 = norm(L[0].a(0).texte), tout = norm(texteBloc(b));
      if (/^Responsable de l'UE/i.test(c0)) t.ident = L;
      else if (/^Semestre/i.test(c0)) t.maquette = L;
      else if (L[0].cellules.some(function (c) { return /^Code$/.test(norm(c.texte)); })) t.competences = L;
      else if (/^Situation/i.test(c0)) t.situations.push(L);
      else if (/^Coeff des EC/i.test(c0)) t.mccc = L;
      else if (/^Type d'épreuve/i.test(c0)) t.evaluation = L;
      else if (/^N°/.test(c0)) t.seances = L;
      else if (/Nom\s*:/.test(tout) && /Date\s*:/.test(tout)) t.validation = L;
    });
    var paras = f.blocs.filter(function (b) { return b.localName === 'p'; });
    t.paragraphes = paras.map(function (p) {
      return { brut: els(p, W, 'p').length ? texteBloc(p) : texteParagraphe(p),
               sansBarre: texteParagraphe(p, true), cases: cases(p) };
    });
    return t;
  }

  /* Modèle 2027 de la Forge : deux cases, « non permis » puis « permis ». */
  function lireIACases(c) {
    if (c.length < 2 || c[0] === c[1]) return 'À renseigner';
    return c[0] ? 'Non permis selon la charte de l UCA' : 'Permis selon la charte de l UCA';
  }
  function lireIA(txt) {
    var s = norm(txt).toLowerCase();
    if (!s) return 'À renseigner';
    if (/est\s*\/\s*n'est pas/.test(s)) return 'À renseigner';
    if (/n'est pas permis/.test(s)) return 'Non permis selon la charte de l UCA';
    if (/est permis/.test(s)) return 'Permis selon la charte de l UCA';
    return 'À renseigner';
  }

  /* ---------------------------------------------------------- lecture base */
  function feuille(classeur, nom) {
    var ws = classeur.Sheets[nom];
    return ws ? global.XLSX.utils.sheet_to_json(ws, { defval: '' }) : null;
  }
  function lireBase(classeur) {
    var requises = ['UE', 'Competences_UE', 'MCCC', 'Seances', 'Listes'];
    var manquantes = requises.filter(function (n) { return !classeur.Sheets[n]; });
    if (manquantes.length) throw new Error('Feuille(s) absente(s) du classeur de base : ' + manquantes.join(', ') + '.');
    var b = { UE: {}, parNumero: {}, parTitre: {}, competences: {}, mccc: {}, seances: {}, regimes: REGIMES_DEFAUT };
    feuille(classeur, 'UE').forEach(function (u) {
      var id = val(u.ID_UE); if (!id) return;
      b.UE[id] = u;
      if (val(u['N° UE'])) b.parNumero[val(u['N° UE']).replace(/\s/g, '').toUpperCase()] = id;
      if (val(u['Titre de la fiche'])) b.parTitre[norm(u['Titre de la fiche'])] = id;
    });
    feuille(classeur, 'Competences_UE').forEach(function (c) {
      var id = val(c.ID_UE), code = val(c.Code_bloc) || val(c.Code_BC);
      if (id && code) (b.competences[id] = b.competences[id] || []).push(code);
    });
    feuille(classeur, 'MCCC').forEach(function (e) {
      var id = val(e.ID_UE); if (id) (b.mccc[id] = b.mccc[id] || []).push(e);
    });
    feuille(classeur, 'Seances').forEach(function (s) {
      var id = val(s.ID_UE); if (id && val(s.Type)) (b.seances[id] = b.seances[id] || []).push(s);
    });
    var gab = feuille(classeur, 'Ref_Gabarit_fiche');
    if (gab && gab.length) {
      b.regimes = gab.map(function (g) {
        var nom = val(g['Régime']);
        var long = REGIMES_DEFAUT.filter(function (r) { return r.nom.indexOf(nom) === 0; })[0];
        return { nom: long ? long.nom : nom, nb: +g["Colonne Nb d'épreuves"], nature: +g['Colonne Nature'], duree: +g['Colonne Durée'] };
      });
    }
    return b;
  }

  /* ------------------------------------------------------------ extraction */
  function extraire(fiche, nomFichier, b) {
    var t = decouper(fiche), x = { champs: [], situations: [], mccc: [], seances: [], ue: {} };

    /* Identité */
    var parFichier = (/(S[1-6]-[A-D]\d{2})/.exec(nomFichier) || [])[1] || '';
    var num = (/UE\s?(\d{3})/.exec(fiche.titre) || [])[1];
    var parTitre = b.parTitre[norm(fiche.titre)] || (num ? b.parNumero['UE' + num] : '') || '';
    x.idFichier = parFichier; x.idTitre = parTitre;
    x.id = parTitre || parFichier;
    x.numero = num ? 'UE' + num : '';
    x.titre = fiche.titre; x.niveau = fiche.niveau;

    /* Section 1 */
    if (t.ident) {
      x.ue['Responsable (fiche)'] = rempli(t.ident[0].a(1).texte);
      x.ue['Équipe pédagogique'] = t.ident[1] ? rempli(t.ident[1].a(1).texte) : '';
    }
    x.maquette = {};
    if (t.maquette) t.maquette.forEach(function (l) {
      for (var c = 0; c < 4; c += 2) {
        var cle = norm(l.a(c).texte);
        if (cle) x.maquette[cle] = norm(l.a(c + 1).texte);
      }
    });

    /* Section 2 */
    x.codesSection2 = [];
    if (t.competences) t.competences.slice(1).forEach(function (l) {
      l.cellules.forEach(function (c) {
        var m = /^(BC0[1-8])\b/.exec(norm(c.texte)); if (m && x.codesSection2.indexOf(m[1]) < 0) x.codesSection2.push(m[1]);
      });
    });

    /* Section 3, une ou plusieurs situations */
    t.situations.forEach(function (L, i) {
      var s = {}, lab = function (re) {
        for (var k = 0; k < L.length; k++) if (re.test(norm(L[k].a(0).texte))) return L[k];
        return null;
      };
      var entete = norm(L[0].cellules.map(function (c) { return c.texte; }).join(' '))
        .replace(/^Situation\s*/i, '').replace(/^Situation\s*/i, '').trim();
      s['Intitulé de la situation'] = entete;
      var l;
      l = lab(/^Compétence/i); s['Codes des compétences visées'] = l ? rempli(l.a(1).texte) : '';
      l = lab(/^Contexte/i); s['Contexte de la situation et activités des étudiants'] = l ? rempli(l.a(1).texte) : '';
      l = lab(/^Organisation/i);
      s['Organisation'] = l ? ['Individuel', 'En groupe'].filter(function (n, k) { return l.a(1).cases[k]; }).join(' ; ') : '';
      l = lab(/^Production/i); s['Production des étudiants'] = l ? rempli(l.a(1).texte) : '';
      l = lab(/^Évaluation/i);
      s['Évaluation de cette production'] = l ? ['Individuelle évaluée', 'Travail de groupe',
        'Non évaluée, situation d entraînement ou formative'].filter(function (n, k) { return l.a(1).cases[k]; }).join(' ; ') : '';
      var vide = ['Codes des compétences visées', 'Contexte de la situation et activités des étudiants',
        'Production des étudiants', 'Organisation', 'Évaluation de cette production'].every(function (k) { return !s[k]; });
      if (!vide || i === 0) x.situations.push(s);
    });

    /* Section 4, grille des MCCC */
    if (t.mccc) t.mccc.slice(3).forEach(function (l) {
      var type = norm(l.a(1).texte), pct = norm(l.a(2).texte).replace(/\s*%$/, ''), coeff = norm(l.a(0).texte);
      var any = l.cellules.some(function (c) { return norm(c.texte); });
      if (!any) return;
      b.regimes.forEach(function (g) {
        var nb = norm(l.a(g.nb).texte), nat = norm(l.a(g.nature).texte), du = norm(l.a(g.duree).texte);
        x.mccc.push({ 'Coefficient de l EC': coeff, 'Type de contrôle': type, 'Pourcentage EvC': pct,
          'Régime': g.nom, 'Nombre d épreuves': nb, 'Nature de l épreuve': nat, 'Durée de l épreuve': du });
      });
    });

    /* Section 4, modèle 2027 de la Forge : cases à cocher et précisions */
    x.modeleEvaluation = t.evaluation ? 'cases' : (t.mccc ? 'grille' : 'absente');
    if (t.evaluation) {
      var ligne = function (re) { for (var k = 0; k < t.evaluation.length; k++) if (re.test(norm(t.evaluation[k].a(0).texte))) return t.evaluation[k]; return null; };
      var lt = ligne(/^Type d'épreuve/i), ln = ligne(/^Nature/i), lr = ligne(/^Remarques/i);
      var dernier = function (l) { return l ? rempli(l.cellules[l.cellules.length - 1].texte) : ''; };
      var types = lt ? ['EvC', 'EvT'].filter(function (n, k) { return lt.a(1).cases[k]; }) : [];
      var natures = ln ? NATURES.filter(function (n, k) { return ln.a(1).cases[k]; }) : [];
      var precisions = [['Type', dernier(lt)], ['Nature', dernier(ln)], ['Remarques', dernier(lr)]]
        .filter(function (p) { return p[1]; }).map(function (p) { return p[0] + ' : ' + p[1]; }).join(' | ');
      x.eval2027 = { types: types, natures: natures, precisions: precisions, autre: dernier(lr) || dernier(ln) };
      if (types.length || natures.length || precisions) {
        x.mccc.push({ 'Type de contrôle': types.join(' ; '), 'Régime': 'Évaluation initiale',
          'Nature de l épreuve': natures.join(' ; '), 'Précisions (fiche 2027)': precisions });
      }
    }

    /* Point IA, sections 5 et fin */
    var P = t.paragraphes;
    var caseIA = function (re) { return P.filter(function (p) { return re.test(p.brut) && p.cases.length >= 2; })[0]; };
    var ensC = caseIA(/Dans les enseignements/i), evaC = caseIA(/Dans les évaluations/i);
    var ens = P.filter(function (p) { return /pour les enseignements/i.test(p.brut); })[0];
    var eva = P.filter(function (p) { return /pour les évaluations/i.test(p.brut); })[0];
    x.ue['Usage de l IA dans les enseignements'] = ensC ? lireIACases(ensC.cases) : lireIA(ens ? ens.sansBarre : '');
    x.ue['Usage de l IA dans les évaluations'] = evaC ? lireIACases(evaC.cases) : lireIA(eva ? eva.sansBarre : '');
    var bloc = [], dedans = false, commune = false;
    P.forEach(function (p) {
      if (/^Indisponibilités des intervenants/i.test(norm(p.brut))) {
        dedans = true; commune = /Sorties, visites/i.test(p.brut);
        bloc.push(p.brut.replace(/^[\s\S]*?Indisponibilités des intervenants\s*:?/i, '')
          .replace(/^\s*Sorties, visites, événements prévus \(dates si connues\)/i, commune ? '' : '$&'));
        return;
      }
      if (/^(Validation par|Annexe, pour information)/i.test(norm(p.brut))) dedans = false;
      if (dedans) bloc.push(p.brut);
    });
    if (commune) {
      /* Modèle 2027 : une seule zone pour les indisponibilités et les sorties. */
      x.ue['Indisponibilités des intervenants'] = val(bloc.join('\n'));
      x.ue['Sorties, visites et événements'] = '';
    } else {
      var parties = bloc.join('\n').split(/Sorties, visites, événements prévus \(dates si connues\)/i);
      x.ue['Indisponibilités des intervenants'] = val(parties[0] || '');
      x.ue['Sorties, visites et événements'] = val(parties[1] || '');
    }
    x.validationPresente = !!t.validation;

    /* Section 5, séances */
    if (t.seances) t.seances.slice(1).forEach(function (l) {
      var c = function (k) { return norm(l.a(k).texte); };
      var s = { 'Ordre': c(0), 'Type': c(1).toUpperCase(), 'Intervenant': c(2),
        'Extérieur': l.a(3).cases.some(Boolean) ? 'Oui' : '', 'Institution': c(4), 'Courriel': c(5),
        'Salle souhaitée ou lieu': c(6), 'Matériel particulier': c(7), 'Intitulé de la séance': c(8) };
      if (s.Type || s.Intervenant || s['Intitulé de la séance'] || s.Courriel) x.seances.push(s);
    });

    /* Validation */
    var vt = t.validation ? t.validation.map(function (l) { return l.cellules.map(function (c) { return c.texte; }).join('\n'); }).join('\n') : '';
    x.ue['Validation, nom'] = val((/Nom\s*:[ \t]*([^\n]*)/.exec(vt) || [])[1]).replace(/_+/g, '').trim();
    x.ue['Validation, date'] = val((/Date\s*:[ \t]*([^\n]*)/.exec(vt) || [])[1]).replace(/_+/g, '').trim();
    return x;
  }

  /* -------------------------------------------------------------- contrôles */
  function controler(x, b, annuaire) {
    var R = [], u = b.UE[x.id];
    function C(code, fam, res, msg, qui) { R.push({ code: code, famille: fam, resultat: res, constat: msg, qui: qui }); }
    if (!u) {
      C('K1', 'Identité', 'Bloquant', "UE introuvable dans la base : ni le titre « " + x.titre + " » ni le nom du fichier ne désignent une UE connue.", 'Pilote de la base');
      return R;
    }
    if (x.idFichier && x.idTitre && x.idFichier !== x.idTitre)
      C('K1', 'Identité', 'À vérifier', 'Le nom du fichier désigne ' + x.idFichier + ', le titre de la fiche ' + x.idTitre + '. La fiche est rattachée à ' + x.id + '.', 'Pilote de la base');
    if (x.niveau && x.niveau !== val(u['Niveau visé']))
      C('K1', 'Identité', 'Bloquant', 'Niveau porté par le fichier ' + x.niveau + ', niveau de l’UE ' + val(u['Niveau visé']) + '.', 'Pilote de la base');

    /* K2, cases verrouillées */
    var mq = x.maquette, nums = function (s) { return (val(s).match(/\d+(?:[.,]\d+)?/g) || []).map(Number); };
    var semF = mq['Semestre'] || '', ectsF = nums(mq['ECTS'])[0], volF = nums(mq['CM / TD / TP']);
    var attendu = [+u['CM (h)'] || 0, +u['TD (h)'] || 0, +u['TP (h)'] || 0];
    if (semF && semF !== val(u.Semestre)) C('K2', 'Maquette', 'Bloquant', 'Semestre modifié dans la fiche : « ' + semF + ' » au lieu de ' + val(u.Semestre) + '.', 'Responsable de formation');
    if (ectsF !== undefined && ectsF !== +u.ECTS) C('K2', 'Maquette', 'Bloquant', 'ECTS modifiés dans la fiche : ' + ectsF + ' au lieu de ' + u.ECTS + '.', 'Responsable de formation');
    if (volF.length >= 3 && (volF[0] !== attendu[0] || volF[1] !== attendu[1] || volF[2] !== attendu[2]))
      C('K2', 'Maquette', 'Bloquant', 'Volumes modifiés dans la fiche : ' + volF.slice(0, 3).join(' / ') + ' h au lieu de ' + attendu.join(' / ') + ' h (CM / TD / TP).', 'Responsable de formation');

    /* K3, référentiel */
    var s2 = (b.competences[x.id] || []).slice().sort();
    var lu = x.codesSection2.slice().sort();
    if (lu.length && lu.join() !== s2.join())
      C('K3', 'Référentiel RNCP', 'Bloquant', 'La section 2 a été modifiée : la fiche porte ' + (lu.join(', ') || 'aucun code') + ', la base ' + (s2.join(', ') || 'aucun code') + '.', 'Responsable d’année');
    x.situations.forEach(function (s, i) {
      var codes = (s['Codes des compétences visées'].match(/BC0[1-8]/g) || []);
      var hors = codes.filter(function (c) { return s2.indexOf(c) < 0; });
      if (hors.length) C('K3', 'Référentiel RNCP', 'Bloquant', 'Situation ' + (i + 1) + ' : code(s) ' + hors.join(', ') + ' absent(s) de la section 2 (' + s2.join(', ') + ').', 'Responsable d’année');
      else if (s['Codes des compétences visées'] && !codes.length) C('K3', 'Référentiel RNCP', 'Bloquant', 'Situation ' + (i + 1) + ' : les compétences visées ne citent aucun code BC01 à BC08.', 'Retour à l’équipe');
    });

    /* K4, complétude */
    if (!x.situations.length) C('K4', 'Complétude', 'Bloquant', 'Aucune situation décrite en section 3.', 'Retour à l’équipe');
    x.situations.forEach(function (s, i) {
      ['Codes des compétences visées', 'Contexte de la situation et activités des étudiants', 'Organisation',
        'Production des étudiants', 'Évaluation de cette production'].forEach(function (k) {
        if (!s[k]) C('K4', 'Complétude', 'Bloquant', 'Situation ' + (i + 1) + ' : « ' + k + ' » non renseigné.', 'Retour à l’équipe');
      });
    });
    if (!x.ue['Équipe pédagogique']) C('K4', 'Complétude', 'À vérifier', 'Équipe pédagogique non renseignée.', 'Retour à l’équipe');
    ['Usage de l IA dans les enseignements', 'Usage de l IA dans les évaluations'].forEach(function (k) {
      if (x.ue[k] === 'À renseigner') C('K4', 'Complétude', 'À vérifier', 'Point IA, ' + (/enseignements/.test(k) ? 'enseignements' : 'évaluations') + ' : ni « permis » ni « non permis » n’est indiqué.', 'Retour à l’équipe');
    });

    /* K5, MCCC */
    if (x.modeleEvaluation === 'cases') {
      var ev = x.eval2027;
      if (!ev.types.length) C('K5', 'MCCC', 'Bloquant', 'Type d’épreuve non coché : contrôle continu ou contrôle terminal.', 'Retour à l’équipe');
      if (!ev.natures.length) C('K5', 'MCCC', 'Bloquant', 'Nature des épreuves non cochée.', 'Retour à l’équipe');
      if (ev.natures.indexOf('A') >= 0 && !ev.autre) C('K5', 'MCCC', 'À vérifier', 'Nature « Autre » cochée sans précision.', 'Retour à l’équipe');
    } else if (!x.mccc.length) C('K5', 'MCCC', 'Bloquant', 'Grille des MCCC vide.', 'Retour à l’équipe');
    var vus = {};
    if (x.modeleEvaluation === 'grille') x.mccc.forEach(function (e) {
      var cle = e['Type de contrôle'] + '|' + e['Pourcentage EvC'];
      if (!vus[cle]) {
        vus[cle] = 1;
        if (['EVC', 'EVT'].indexOf(e['Type de contrôle'].toUpperCase()) < 0)
          C('K5', 'MCCC', 'Bloquant', 'Type de contrôle « ' + (e['Type de contrôle'] || 'vide') + ' » : EvC ou EvT attendu.', 'Retour à l’équipe');
        var p = e['Pourcentage EvC'];
        if (p && !(/^\d+([.,]\d+)?$/.test(p) && +p.replace(',', '.') <= 100))
          C('K5', 'MCCC', 'Bloquant', 'Pourcentage EvC « ' + p + ' » : nombre de 0 à 100 attendu.', 'Retour à l’équipe');
      }
      var reg = e['Régime'];
      var codes = e['Nature de l épreuve'].split(/[;,+\/]|\set\s/).map(function (c) { return norm(c).split(' ')[0].toUpperCase(); }).filter(Boolean);
      if (!e['Nature de l épreuve']) C('K5', 'MCCC', 'Bloquant', reg + ' : nature de l’épreuve non renseignée.', 'Retour à l’équipe');
      else {
        var hors = codes.filter(function (c) { return NATURES.indexOf(c) < 0; });
        if (hors.length) C('K5', 'MCCC', 'Bloquant', reg + ' : nature « ' + e['Nature de l épreuve'] + ' » hors des codes E, O, TP, M, S, A.', 'Retour à l’équipe');
        if (codes.indexOf('A') >= 0 && norm(e['Nature de l épreuve']).length <= 2)
          C('K5', 'MCCC', 'À vérifier', reg + ' : nature « A autre » sans précision.', 'Retour à l’équipe');
      }
      if (!e['Nombre d épreuves']) C('K5', 'MCCC', 'Bloquant', reg + ' : nombre d’épreuves non renseigné.', 'Retour à l’équipe');
      if (!e['Durée de l épreuve']) C('K5', 'MCCC', 'Bloquant', reg + ' : durée non renseignée.', 'Retour à l’équipe');
    });

    /* K6, séances et volumes : une ligne par heure */
    if (!x.seances.length) {
      /* Le modèle 2027 ne demande la section 5 que pour les UE de N1. */
      if (x.modeleEvaluation !== 'cases' || val(u['Niveau visé']) === 'N1')
        C('K6', 'Séances', 'Bloquant', 'Aucune séance renseignée en section 5.', 'Retour à l’équipe');
    }
    else {
      var nb = { CM: 0, TD: 0, TP: 0 }, autres = [];
      x.seances.forEach(function (s) { if (nb[s.Type] !== undefined) nb[s.Type]++; else autres.push(s.Ordre + ' « ' + (s.Type || 'vide') + ' »'); });
      if (autres.length) C('K6', 'Séances', 'Bloquant', 'Type de séance hors CM, TD, TP : ligne(s) ' + autres.join(', ') + '.', 'Retour à l’équipe');
      ['CM', 'TD', 'TP'].forEach(function (k, i) {
        if (!attendu[i] && nb[k]) C('K6', 'Séances', 'Bloquant', nb[k] + ' ligne(s) ' + k + ' alors que la maquette ne prévoit pas de ' + k + '.', 'Retour à l’équipe');
        else if (attendu[i] && nb[k] !== attendu[i]) C('K6', 'Séances', 'À vérifier', nb[k] + ' ligne(s) ' + k + ' pour ' + attendu[i] + ' h en maquette (une ligne par heure).', 'Retour à l’équipe');
      });
    }

    /* K7, annuaire */
    x.seances.forEach(function (s) {
      if (s.Courriel && !/^[^@\s]+@[^@\s]+\.[a-z]{2,}$/i.test(s.Courriel))
        C('K7', 'Annuaire', 'Bloquant', 'Courriel invalide « ' + s.Courriel + ' » (' + (s.Intervenant || 'séance ' + s.Ordre) + ').', 'Pilote de la base');
      if (s['Extérieur'] && !s.Courriel)
        C('K7', 'Annuaire', 'À vérifier', 'Intervenant extérieur sans courriel : ' + (s.Intervenant || 'séance ' + s.Ordre) + '.', 'Retour à l’équipe');
      if (s.Courriel && s.Intervenant) {
        var k = s.Courriel.toLowerCase(), connu = annuaire[k];
        if (connu && norm(connu.nom).toLowerCase() !== norm(s.Intervenant).toLowerCase())
          C('K7', 'Annuaire', 'À vérifier', 'Le courriel ' + s.Courriel + ' est associé à « ' + connu.nom + ' » (' + connu.ue + ') et ici à « ' + s.Intervenant + ' ».', 'Pilote de la base');
        else if (!connu) annuaire[k] = { nom: s.Intervenant, ue: x.id };
      }
    });

    /* K8, validation */
    if (x.validationPresente && (!x.ue['Validation, nom'] || !x.ue['Validation, date']))
      C('K8', 'Validation', 'Bloquant', 'Validation de l’équipe incomplète : nom « ' + (x.ue['Validation, nom'] || 'vide') + ' », date « ' + (x.ue['Validation, date'] || 'vide') + ' ».', 'Retour à l’équipe');

    /* K9, cohérence didactique : décision humaine */
    var evaluees = x.situations.filter(function (s) { return s['Évaluation de cette production']; });
    if (evaluees.length && !evaluees.some(function (s) { return /Individuelle/.test(s['Évaluation de cette production']); }))
      C('K9', 'Cohérence didactique', 'À discuter', 'Aucune situation n’est évaluée individuellement : la certification individuelle des compétences ciblées est à examiner.', 'Comité');
    return R;
  }

  /* ---------------------------------------------- base intermédiaire, lecture */
  function baseVide() {
    var bi = {};
    Object.keys(COLONNES).forEach(function (k) { bi[k] = []; });
    return bi;
  }
  function lireIntermediaire(classeur) {
    if (!classeur.Sheets.Registre_fiches) throw new Error("ce classeur n'est pas une base intermédiaire : la feuille Registre_fiches est absente.");
    var bi = baseVide();
    Object.keys(COLONNES).forEach(function (k) { bi[k] = feuille(classeur, k) || []; });
    return bi;
  }

  /* --------------------------------------- base intermédiaire, ajout d'une fiche */
  function prochainId(bi) {
    var max = 0;
    bi.Registre_fiches.forEach(function (r) { var n = parseInt(val(r.ID_fiche).replace(/\D/g, ''), 10); if (n > max) max = n; });
    return 'F' + String(max + 1).padStart(3, '0');
  }
  function annuaireDe(bi) {
    var a = {};
    bi.Seances.forEach(function (s) {
      var k = val(s.Courriel).toLowerCase();
      if (k && val(s.Intervenant) && !a[k]) a[k] = { nom: val(s.Intervenant), ue: val(s.ID_UE) };
    });
    return a;
  }
  function transit(bi, idf, x, b) {
    var u = b.UE[x.id] || {};
    function T(feuilleCible, champ, avant, apres) {
      avant = val(avant); apres = val(apres);
      var ecart = !apres && !avant ? 'Vide' : (!avant ? 'Nouveau' : (norm(avant) === norm(apres) ? 'Identique' : (!apres ? 'Effacé' : 'Modifié')));
      bi.Transit.push({ ID_fiche: idf, ID_UE: x.id, 'Feuille cible': feuilleCible, 'Champ': champ,
        'Valeur en base': avant, 'Valeur extraite': apres, 'Écart': ecart,
        'Décision': ecart === 'Identique' || ecart === 'Vide' ? 'Sans objet' : '' });
    }
    COLONNES.UE_complements.slice(3).forEach(function (k) { T('UE', k, u[k], x.ue[k]); });
    x.situations.forEach(function (s, i) {
      Object.keys(s).forEach(function (k) { T('Situations', 'Situation ' + (i + 1) + ', ' + k, '', s[k]); });
    });
    var avant = (b.mccc[x.id] || []);
    x.mccc.forEach(function (e) {
      var anc = avant.filter(function (a) { return norm(a['Régime']).indexOf(norm(e['Régime']).slice(0, 12)) === 0; })[0] || {};
      var f = function (o) { return [o['Type de contrôle'], o['Pourcentage EvC'] ? o['Pourcentage EvC'] + ' %' : '', o['Nombre d épreuves'], o['Nature de l épreuve'], o['Durée de l épreuve']].map(val).filter(Boolean).join(' ; '); };
      T('MCCC', e['Régime'], f(anc), f(e));
    });
    var sAvant = (b.seances[x.id] || []).length;
    T('Seances', 'Nombre de séances renseignées', sAvant ? String(sAvant) : '', String(x.seances.length));
  }
  function ajouter(bi, buf, nomFichier, empreinte, b, date) {
    var doublon = bi.Registre_fiches.filter(function (r) { return val(r['Empreinte SHA-256']) === empreinte; })[0];
    if (doublon) return Promise.resolve({ ignoree: true, raison: 'fichier identique déjà déposé sous ' + doublon.ID_fiche + '.', idFiche: doublon.ID_fiche });
    return lireFiche(buf).then(function (fiche) {
      var x = extraire(fiche, nomFichier, b);
      var idf = prochainId(bi);
      /* Une seule version active par UE : la précédente est marquée remplacée et ses lignes retirées. */
      var remplacees = [];
      if (x.id) bi.Registre_fiches.forEach(function (r) {
        if (val(r.ID_UE) === x.id && val(r.Statut) !== 'Remplacée') { r.Statut = 'Remplacée'; remplacees.push(val(r.ID_fiche)); }
      });
      FEUILLES_CONTENU.forEach(function (k) {
        bi[k] = bi[k].filter(function (l) { return remplacees.indexOf(val(l.ID_fiche)) < 0; });
      });
      var R = controler(x, b, annuaireDe(bi));
      var compte = function (r) { return R.filter(function (c) { return c.resultat === r; }).length; };
      bi.Registre_fiches.push({ ID_fiche: idf, 'Date de dépôt': date, Fichier: nomFichier, 'Empreinte SHA-256': empreinte,
        ID_UE: x.id || '?', 'N° UE': x.numero, 'Titre de la fiche': x.titre, Statut: 'Active',
        Bloquants: compte('Bloquant'), 'À vérifier': compte('À vérifier'), 'À discuter': compte('À discuter') });
      R.forEach(function (c) {
        bi.Controles.push({ ID_fiche: idf, ID_UE: x.id, 'Contrôle': c.code, Famille: c.famille, 'Résultat': c.resultat,
          Constat: c.constat, 'Qui tranche': c.qui });
      });
      if (x.id && b.UE[x.id]) {
        var ue = { ID_fiche: idf, ID_UE: x.id };
        Object.keys(x.ue).forEach(function (k) { ue[k] = x.ue[k]; });
        bi.UE_complements.push(ue);
        x.situations.forEach(function (s, i) {
          var l = { ID_fiche: idf, ID_situation: x.id + '-SIT' + (i + 1), ID_UE: x.id };
          Object.keys(s).forEach(function (k) { l[k] = s[k]; });
          l['Niveau visé'] = val(b.UE[x.id]['Niveau visé']); l.Statut = 'Proposition équipe';
          bi.Situations.push(l);
        });
        x.mccc.forEach(function (e, i) {
          var l = { ID_fiche: idf, ID_epreuve: idf + '-E' + (i + 1), ID_UE: x.id };
          Object.keys(e).forEach(function (k) { l[k] = e[k]; });
          l.Destination = 'Base principale, feuille MCCC'; l.Provenance = 'Fiche navette retournée ' + idf;
          bi.MCCC.push(l);
        });
        x.seances.forEach(function (s, i) {
          var l = { ID_fiche: idf, ID_seance: idf + '-S' + String(i + 1).padStart(2, '0'), ID_UE: x.id };
          Object.keys(s).forEach(function (k) { l[k] = s[k]; });
          l.Destination = 'Base principale, feuille Seances'; l.Provenance = 'Fiche navette retournée ' + idf;
          bi.Seances.push(l);
        });
        transit(bi, idf, x, b);
      }
      return { ignoree: false, idFiche: idf, id: x.id, titre: x.titre, remplacees: remplacees, controles: R, extrait: x };
    });
  }

  /* ------------------------------------------------- base intermédiaire, écriture */
  function lisezMoi(bi, nomBase, date) {
    var actives = bi.Registre_fiches.filter(function (r) { return val(r.Statut) === 'Active'; });
    var L = [
      ['BASE INTERMÉDIAIRE NOF 27 LSDEF'],
      ['Produite le', date],
      ['Base principale de référence', nomBase],
      ['Outil', 'Dépôt des fiches complétées, version ' + VERSION],
      ['Fiches actives', actives.length],
      ['Fiches remplacées', bi.Registre_fiches.length - actives.length],
      [],
      ['À quoi sert ce classeur'],
      ['Il recueille le contenu des fiches navette retournées par les équipes, en attente de relecture. Rien n’y est encore validé. La base principale n’est pas modifiée par cet outil.'],
      [],
      ['Les feuilles'],
      ['Registre_fiches', 'Une ligne par fichier déposé, avec son empreinte. Une seule fiche active par UE ; une fiche plus récente remplace la précédente, qui reste au registre avec le statut Remplacée.'],
      ['Controles', 'Résultat des contrôles automatiques K1 à K9 : Bloquant, À vérifier, À discuter.'],
      ['Transit', 'Chaque champ de la fiche face à la valeur de la base principale. C’est la feuille de relecture.'],
      ['Situations, MCCC, Seances', 'Le contenu extrait, aux colonnes exactes de la base principale, précédées de l’identifiant de la fiche.'],
      ['UE_complements', 'Les champs de la feuille UE remplis par les équipes : équipe, usage de l’IA, indisponibilités, sorties, validation.'],
      ['Journal', 'Vide à ce stade. Il est rempli lors de l’intégration dans la base principale.'],
      [],
      ['Comment relire'],
      ['1', 'Le relecteur 1 (responsable d’année) lit la feuille Controles et la feuille Transit pour ses UE, puis porte son avis dans Registre_fiches.'],
      ['2', 'Le relecteur 2 (pilote de la base) décide, ligne par ligne, dans la colonne Décision : Accepté, Corrigé, Renvoyé à l’équipe, Comité. Une ligne Corrigé indique la valeur retenue.'],
      ['3', 'Une alerte Bloquant ne peut pas être acceptée telle quelle : elle est corrigée, renvoyée ou portée en comité.'],
      ['4', 'Une même personne ne relit pas deux fois la même fiche.'],
      ['5', 'Pour ajouter de nouvelles fiches, redéposez ce classeur dans l’outil avec les fiches : il est complété, sans perte des décisions déjà portées sur les autres UE.']
    ];
    return global.XLSX.utils.aoa_to_sheet(L);
  }
  function ecrire(bi, nomBase, date) {
    var wb = global.XLSX.utils.book_new();
    global.XLSX.utils.book_append_sheet(wb, lisezMoi(bi, nomBase, date), 'Lisez-moi');
    ['Registre_fiches', 'Controles', 'Transit', 'Situations', 'MCCC', 'Seances', 'UE_complements', 'Journal'].forEach(function (k) {
      var ws = global.XLSX.utils.json_to_sheet(bi[k], { header: COLONNES[k] });
      ws['!cols'] = COLONNES[k].map(function (c) { return { wch: Math.max(12, Math.min(48, c.length + 4)) }; });
      ws['!autofilter'] = { ref: global.XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(1, bi[k].length), c: COLONNES[k].length - 1 } }) };
      global.XLSX.utils.book_append_sheet(wb, ws, k);
    });
    return global.XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  }

  function empreinte(buf) {
    if (global.crypto && global.crypto.subtle) {
      return global.crypto.subtle.digest('SHA-256', buf).then(function (h) {
        return Array.prototype.map.call(new Uint8Array(h), function (x) { return x.toString(16).padStart(2, '0'); }).join('');
      });
    }
    return Promise.resolve('');
  }

  global.NOF27X = { lireBase: lireBase, lireIntermediaire: lireIntermediaire, baseVide: baseVide,
    ajouter: ajouter, ecrire: ecrire, empreinte: empreinte, lireFiche: lireFiche, extraire: extraire,
    controler: controler, COLONNES: COLONNES, VERSION: VERSION };
})(typeof window !== 'undefined' ? window : globalThis);
