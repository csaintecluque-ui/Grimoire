/* =========================================================================
   Grimoire — formules Excel 365 pour le moteur de calcul (HyperFormula)
   ---------------------------------------------------------------------------
   Ce que HyperFormula ne sait pas faire et que ce module ajoute :
   - LET, LAMBDA (dans les formules et en noms définis, récursives, paramètres
     facultatifs [x] et ESTOMIS), MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY ;
   - ASSEMB.V / ASSEMB.H, PRENDRE, EXCLURE, CHOISIRCOLS, CHOISIRLIGNES, TRIERPAR,
     FRACTIONNER.TEXTE, TEXTE.AVANT / TEXTE.APRES, ORGA.COLS / ORGA.LIGNES,
     ETENDRE, DANSCOL / DANSLIGNE, FILTRE (avec si_vide), SUBSTITUE avec "", INDEX
     complet (ligne ou colonne entière, indices en tableau), CTXT, PREVISION.ETS
     (lissage exponentiel triple, approché), RECHERCHEX / EQUIVX sur un tableau
     de valeurs cherchées ;
   - les tableaux dynamiques qui débordent (A2#) avec une taille qui suit le
     résultat : la formule est enveloppée dans X365SPILL(h;l;formule;dépendances)
     et la taille est corrigée après chaque calcul (R.tailles, R.aCorriger :
     l'appli relance la case avec la taille trouvée) ;
   - les références structurées : tblDevis[Montant HT], tblDevis[@Date],
     [@[N° devis]], tbl[#En-têtes], tbl[[Col1]:[Col2]]… (réécrites en A1).
   Principe : l'interpréteur d'HyperFormula est intercepté. Une variable de LET
   ou un paramètre de LAMBDA est remplacé dans l'arbre de la formule par sa
   valeur (nœud X_VAL), puis l'arbre est évalué normalement.
   Licence : GPL v3, comme HyperFormula et le reste de Grimoire.
   ========================================================================= */
(function (root) {
  'use strict';

  const OMIS = { omis: true };                    // paramètre facultatif non fourni
  const LAMBDA_TAG = '__x365lambda';
  const DYN = new Set(['LET', 'LAMBDA', 'MAP', 'REDUCE', 'SCAN', 'BYROW', 'BYCOL', 'MAKEARRAY', 'VSTACK', 'HSTACK', 'TAKE', 'DROP',
    'TEXTBEFORE', 'TEXTAFTER', 'WRAPROWS', 'WRAPCOLS', 'EXPAND',
    'CHOOSECOLS', 'CHOOSEROWS', 'SORTBY', 'TEXTSPLIT', 'TOCOL', 'TOROW', 'FILTER', 'UNIQUE', 'SORT', 'SEQUENCE', 'ANCHORARRAY',
    'INDEX', 'XLOOKUP', 'XMATCH', 'FORECAST.ETS', 'TRANSPOSE', 'MMULT']);

  // ---------------------------------------------------------------- valeurs
  function outils(M) {
    const { SimpleRangeValue, CellError, ErrorType, EmptyValue } = M;
    const err = (t, msg) => new CellError(ErrorType[t] || ErrorType.VALUE, msg);
    const isErr = v => v instanceof CellError;
    const isArr = v => v instanceof SimpleRangeValue;
    const isLam = v => !!(v && v[LAMBDA_TAG]);
    const raw = v => (v && typeof v === 'object' && 'val' in v && !isErr(v)) ? v.val : v;
    const vide = v => v === EmptyValue || v === null || v === undefined || v === OMIS;
    const grille = v => isArr(v) ? v.data : [[v === OMIS ? EmptyValue : v]];
    const tableau = rows => {
      if (!rows.length || !rows[0].length) return err('VALUE', 'Tableau vide (#CALC!)');
      if (rows.length === 1 && rows[0].length === 1) return rows[0][0];
      return SimpleRangeValue.onlyValues(rows.map(r => r.map(x => (x === undefined || x === null || x === OMIS) ? EmptyValue : x)));
    };
    const vrai = v => { v = raw(v); return typeof v === 'boolean' ? v : typeof v === 'number' ? v !== 0 : typeof v === 'string' ? v.toUpperCase() === 'TRUE' || v.toUpperCase() === 'VRAI' : false; };
    const num = v => { v = raw(v); if (typeof v === 'number') return v; if (typeof v === 'boolean') return +v; if (vide(v)) return 0; if (typeof v === 'string' && v.trim() !== '' && !isNaN(+v.replace(',', '.'))) return +v.replace(',', '.'); return NaN; };
    const cmp = (a, b) => {
      a = raw(a); b = raw(b);
      const r = x => vide(x) ? 4 : typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : typeof x === 'boolean' ? 2 : 3;
      const ra = r(a), rb = r(b);
      if (ra !== rb) return ra - rb;
      if (ra === 0) return a - b;
      if (ra === 1) return a.localeCompare(b, 'fr', { sensitivity: 'base', numeric: true });
      if (ra === 2) return (a === true) - (b === true);
      return 0;
    };
    return { err, isErr, isArr, isLam, raw, vide, grille, tableau, vrai, num, cmp, EmptyValue, SimpleRangeValue };
  }

  // ------------------------------------------------- substitution dans l'arbre
  const nomParam = n => n.replace(/^_opt_/i, '').toUpperCase();
  function subst(ast, scope) {
    if (!scope.size || !ast || typeof ast !== 'object') return ast;
    switch (ast.type) {
      case 'NAMED_EXPRESSION': {
        const k = ast.expressionName.toUpperCase();
        return scope.has(k) ? { type: 'X_VAL', value: scope.get(k) } : ast;
      }
      case 'FUNCTION_CALL': {
        const k = ast.procedureName, a = ast.args;
        if (k === 'LET') {
          const s2 = new Map(scope), args = a.slice();
          for (let i = 0; i < args.length - 1; i += 2) {
            args[i + 1] = subst(args[i + 1], s2);
            if (args[i] && args[i].type === 'NAMED_EXPRESSION') s2.delete(args[i].expressionName.toUpperCase());
          }
          args[args.length - 1] = subst(args[args.length - 1], s2);
          return Object.assign({}, ast, { args });
        }
        if (k === 'LAMBDA') {
          const s2 = new Map(scope), args = a.slice();
          args.slice(0, -1).forEach(p => { if (p && p.type === 'NAMED_EXPRESSION') s2.delete(nomParam(p.expressionName)); });
          args[args.length - 1] = subst(args[args.length - 1], s2);
          return Object.assign({}, ast, { args });
        }
        const args = a.map(x => subst(x, scope));
        if (scope.has(k)) return { type: 'X_CALLVAL', fn: scope.get(k), args };
        return Object.assign({}, ast, { args });
      }
      case 'X_CALLVAL': return Object.assign({}, ast, { args: ast.args.map(x => subst(x, scope)) });
      case 'ARRAY': return Object.assign({}, ast, { args: ast.args.map(r => r.map(x => subst(x, scope))) });
      default: {
        let o = null;
        for (const key of ['left', 'right', 'value', 'expression']) {
          const c = ast[key];
          if (c && typeof c === 'object' && c.type) { const n = subst(c, scope); if (n !== c) { o = o || Object.assign({}, ast); o[key] = n; } }
        }
        return o || ast;
      }
    }
  }

  // ------------------------------------------------------ fonctions ajoutées
  function fonctions(M, R) {
    const T = outils(M);
    const { err, isErr, isArr, isLam, raw, vide, grille, tableau, vrai, num, cmp, EmptyValue } = T;
    const ev = (I, a, st) => (a === undefined || a.type === 'EMPTY') ? OMIS : I.evaluateAst(a, st);
    const evNum = (I, a, st, d) => { const v = ev(I, a, st); if (v === OMIS) return d; if (isErr(v)) return v; const n = num(v); return isNaN(n) ? err('VALUE') : n; };
    const xval = v => ({ type: 'X_VAL', value: v });

    function appliquer(I, fn, args, st) {
      if (!isLam(fn)) return err('VALUE', 'Ce n\'est pas une fonction LAMBDA');
      if (args.length > fn.params.length) return err('VALUE', 'Trop d\'arguments');
      const scope = new Map();
      for (let i = 0; i < fn.params.length; i++) {
        const p = fn.params[i], v = i < args.length ? args[i] : OMIS;
        if (v === OMIS && !p.opt) return err('VALUE', 'Argument manquant : ' + p.nom);
        scope.set(p.nom, v);
      }
      R.profondeur++;
      try {
        if (R.profondeur > 2000) return err('NUM', 'Récursivité trop profonde');
        return I.evaluateAst(subst(fn.body, scope), st);
      } finally { R.profondeur--; }
    }
    R.appliquer = appliquer;

    const H = {};
    H.LET = (I, ast, st) => {
      const a = ast.args;
      if (a.length < 3 || a.length % 2 === 0) return err('VALUE', 'LET : nombre d\'arguments');
      const scope = new Map();
      for (let i = 0; i < a.length - 1; i += 2) {
        if (a[i].type !== 'NAMED_EXPRESSION') return err('VALUE', 'LET : nom attendu');
        scope.set(a[i].expressionName.toUpperCase(), I.evaluateAst(subst(a[i + 1], scope), st));
      }
      return I.evaluateAst(subst(a[a.length - 1], scope), st);
    };
    H.LAMBDA = (I, ast) => {
      const a = ast.args;
      if (!a.length) return err('VALUE');
      const params = [];
      for (const p of a.slice(0, -1)) {
        if (!p || p.type !== 'NAMED_EXPRESSION') return err('VALUE', 'LAMBDA : paramètre invalide');
        params.push({ nom: nomParam(p.expressionName), opt: /^_opt_/i.test(p.expressionName) });
      }
      return { [LAMBDA_TAG]: true, params, body: a[a.length - 1] };
    };
    // SI, SIERREUR, SI.NON.DISP, SI.CONDITIONS, SI.MULTIPLE : seule la branche retenue est calculée
    // (indispensable aux LAMBDA récursives : SI(n=0;0;F(n-1)) ne doit pas appeler F(-1))
    const pick = (v, r, c) => { if (!isArr(v)) return v; const g = v.data, row = g.length === 1 ? g[0] : g[r]; return row === undefined ? err('NA') : (row.length === 1 ? row[0] : row[c] === undefined ? err('NA') : row[c]); };
    const branche = (I, a, st, d) => a === undefined ? d : a.type === 'EMPTY' ? 0 : I.evaluateAst(a, st);
    H.IF = (I, ast, st) => {
      const c = ev(I, ast.args[0], st);
      if (isErr(c)) return c;
      if (isArr(c)) {
        const a = branche(I, ast.args[1], st, true), b = branche(I, ast.args[2], st, false);
        return tableau(c.data.map((row, r) => row.map((x, k) => isErr(x) ? x : (typeof raw(x) === 'string' ? err('VALUE') : vrai(x) ? pick(a, r, k) : pick(b, r, k)))));
      }
      if (typeof raw(c) === 'string' && !/^(TRUE|FALSE|VRAI|FAUX)$/i.test(raw(c))) return err('VALUE');
      return vrai(c) ? branche(I, ast.args[1], st, true) : branche(I, ast.args[2], st, false);
    };
    const siErreur = test => (I, ast, st) => {
      const v = ev(I, ast.args[0], st);
      if (isArr(v)) {
        if (!v.data.some(row => row.some(test))) return v;
        const alt = branche(I, ast.args[1], st, '');
        return tableau(v.data.map((row, r) => row.map((x, k) => test(x) ? pick(alt, r, k) : x)));
      }
      return test(v) ? branche(I, ast.args[1], st, '') : v;
    };
    H.IFERROR = siErreur(x => isErr(x));
    H.IFNA = siErreur(x => isErr(x) && x.type === M.ErrorType.NA);
    H.IFS = (I, ast, st) => {
      for (let i = 0; i + 1 < ast.args.length; i += 2) {
        const c = ev(I, ast.args[i], st);
        if (isArr(c)) return R.orig.call(I, ast, st);
        if (isErr(c)) return c;
        if (vrai(c)) return I.evaluateAst(ast.args[i + 1], st);
      }
      return err('NA', 'SI.CONDITIONS : aucune condition vraie');
    };
    H.SWITCH = (I, ast, st) => {
      const x = ev(I, ast.args[0], st);
      if (isArr(x)) return R.orig.call(I, ast, st);
      if (isErr(x)) return x;
      const n = ast.args.length;
      for (let i = 1; i + 1 < n; i += 2) {
        const v = ev(I, ast.args[i], st);
        if (isErr(v)) return v;
        if (cmp(x, v) === 0 && typeof raw(x) === typeof raw(v)) return I.evaluateAst(ast.args[i + 1], st);
      }
      return n % 2 === 0 ? I.evaluateAst(ast.args[n - 1], st) : err('NA', 'SI.MULTIPLE : aucune valeur correspondante');
    };
    // SUBSTITUE(texte; "" ; …) : Excel rend le texte intact, le moteur insérerait le remplacement entre chaque caractère
    H.SUBSTITUTE = (I, ast, st) => {
      const vals = ast.args.map(a => ev(I, a, st));
      const ancien = vals[1];
      if (ancien !== undefined && !isArr(ancien) && !isErr(ancien) && (vide(ancien) || raw(ancien) === '')) {
        const t = vals[0];
        return isArr(t) || isErr(t) ? t : vide(t) ? '' : typeof raw(t) === 'string' ? t : String(raw(t));
      }
      return R.orig.call(I, Object.assign({}, ast, { args: vals.map(v => xval(v)) }), st);
    };
    H.ISOMITTED = (I, ast) => {
      const a = ast.args[0];
      return !!(a && ((a.type === 'X_VAL' && a.value === OMIS) || a.type === 'EMPTY'));
    };
    const lambdaFin = (I, ast, st) => ev(I, ast.args[ast.args.length - 1], st);
    H.MAP = (I, ast, st) => {
      const n = ast.args.length; if (n < 2) return err('VALUE');
      const fn = lambdaFin(I, ast, st); if (!isLam(fn)) return err('VALUE', 'MAP : LAMBDA attendue');
      const gs = ast.args.slice(0, -1).map(a => ev(I, a, st)).map(v => grille(v));
      const h = Math.max(...gs.map(g => g.length)), w = Math.max(...gs.map(g => g[0].length));
      const pick = (g, r, c) => (g.length === 1 ? g[0] : g[r] || [])[g[0].length === 1 ? 0 : c];
      const out = [];
      for (let r = 0; r < h; r++) {
        const row = [];
        for (let c = 0; c < w; c++) {
          const args = gs.map(g => { const v = pick(g, r, c); return v === undefined ? err('NA') : v; });
          const v = appliquer(I, fn, args, st);
          row.push(isArr(v) ? err('VALUE', 'MAP : résultat non scalaire (#CALC!)') : isLam(v) ? err('VALUE') : v);
        }
        out.push(row);
      }
      return tableau(out);
    };
    const elements = v => grille(v).flat();
    H.REDUCE = (I, ast, st) => {
      const fn = lambdaFin(I, ast, st); if (!isLam(fn)) return err('VALUE', 'REDUCE : LAMBDA attendue');
      let acc = ev(I, ast.args[0], st); if (acc === OMIS) acc = EmptyValue;
      for (const x of elements(ev(I, ast.args[1], st))) acc = appliquer(I, fn, [acc, x], st);
      return acc;
    };
    H.SCAN = (I, ast, st) => {
      const fn = lambdaFin(I, ast, st); if (!isLam(fn)) return err('VALUE', 'SCAN : LAMBDA attendue');
      let acc = ev(I, ast.args[0], st); if (acc === OMIS) acc = EmptyValue;
      const g = grille(ev(I, ast.args[1], st));
      return tableau(g.map(row => row.map(x => { acc = appliquer(I, fn, [acc, x], st); return isArr(acc) ? err('VALUE') : acc; })));
    };
    H.BYROW = (I, ast, st) => {
      const fn = lambdaFin(I, ast, st); if (!isLam(fn)) return err('VALUE');
      const g = grille(ev(I, ast.args[0], st));
      return tableau(g.map(row => { const v = appliquer(I, fn, [tableau([row])], st); return [isArr(v) ? err('VALUE') : v]; }));
    };
    H.BYCOL = (I, ast, st) => {
      const fn = lambdaFin(I, ast, st); if (!isLam(fn)) return err('VALUE');
      const g = grille(ev(I, ast.args[0], st));
      return tableau([g[0].map((_, c) => { const v = appliquer(I, fn, [tableau(g.map(r => [r[c]]))], st); return isArr(v) ? err('VALUE') : v; })]);
    };
    H.MAKEARRAY = (I, ast, st) => {
      const h = evNum(I, ast.args[0], st), w = evNum(I, ast.args[1], st), fn = lambdaFin(I, ast, st);
      if (isErr(h)) return h; if (isErr(w)) return w; if (!isLam(fn) || h < 1 || w < 1) return err('VALUE');
      const out = [];
      for (let r = 1; r <= h; r++) { const row = []; for (let c = 1; c <= w; c++) { const v = appliquer(I, fn, [r, c], st); row.push(isArr(v) ? err('VALUE') : v); } out.push(row); }
      return tableau(out);
    };
    // appel d'une LAMBDA rangée dans une variable : fx(…)
    R.appelValeur = (I, ast, st) => appliquer(I, ast.fn, ast.args.map(a => ev(I, a, st)), st);
    R.appelNomme = (I, lam, ast, st) => appliquer(I, lam, ast.args.map(a => ev(I, a, st)), st);

    // ---- assemblage et découpe de tableaux
    const NA = () => err('NA');
    H.VSTACK = (I, ast, st) => {
      const gs = ast.args.map(a => grille(ev(I, a, st)));
      const w = Math.max(...gs.map(g => g[0].length));
      return tableau(gs.flatMap(g => g.map(r => r.concat(Array.from({ length: w - r.length }, NA)))));
    };
    H.HSTACK = (I, ast, st) => {
      const gs = ast.args.map(a => grille(ev(I, a, st)));
      const h = Math.max(...gs.map(g => g.length));
      const out = [];
      for (let r = 0; r < h; r++) out.push(gs.flatMap(g => g[r] ? g[r] : Array.from({ length: g[0].length }, NA)));
      return tableau(out);
    };
    const couper = (g, n, debut) => n === OMIS ? g : n >= 0 ? (debut ? g.slice(0, n) : g.slice(n)) : (debut ? g.slice(g.length + n) : g.slice(0, g.length + n));
    const transp = g => g[0].map((_, c) => g.map(r => r[c]));
    function prendreOuExclure(prendre) {
      return (I, ast, st) => {
        let g = grille(ev(I, ast.args[0], st));
        const r = ev(I, ast.args[1], st), c = ev(I, ast.args[2], st);
        if (isErr(r)) return r; if (isErr(c)) return c;
        const nr = r === OMIS ? OMIS : Math.trunc(num(r)), nc = c === OMIS ? OMIS : Math.trunc(num(c));
        if (prendre && (nr === 0 || nc === 0)) return err('VALUE', 'Tableau vide (#CALC!)');
        g = couper(g, nr, prendre);
        if (!g.length) return err('VALUE', 'Tableau vide (#CALC!)');
        if (nc !== OMIS) { g = transp(couper(transp(g), nc, prendre)); if (!g.length) return err('VALUE', 'Tableau vide (#CALC!)'); }
        return tableau(g);
      };
    }
    H.TAKE = prendreOuExclure(true);
    H.DROP = prendreOuExclure(false);
    function choisir(colonnes) {
      return (I, ast, st) => {
        let g = grille(ev(I, ast.args[0], st));
        if (colonnes) g = transp(g);
        const idx = ast.args.slice(1).flatMap(a => elements(ev(I, a, st)));
        const out = [];
        for (const k of idx) {
          if (isErr(k)) return k;
          let n = Math.trunc(num(k)); if (n < 0) n = g.length + n + 1;
          if (!(n >= 1 && n <= g.length)) return err('VALUE', 'Indice hors limites');
          out.push(g[n - 1]);
        }
        return tableau(colonnes ? transp(out) : out);
      };
    }
    H.CHOOSECOLS = choisir(true);
    H.CHOOSEROWS = choisir(false);
    H.TOCOL = (I, ast, st) => {
      const g = grille(ev(I, ast.args[0], st)), ign = Math.trunc(num(ev(I, ast.args[1], st)) || 0), parCol = vrai(ev(I, ast.args[2], st));
      const lst = (parCol ? transp(g) : g).flat().filter(x => !((ign === 1 || ign === 3) && vide(x)) && !((ign === 2 || ign === 3) && isErr(x)));
      return tableau(lst.map(x => [x]));
    };
    // TEXTE.AVANT / TEXTE.APRES(texte; délimiteur; [occurrence]; [respect_casse]; [fin_comme_délimiteur]; [si_absent])
    const texteAutour = avant => (I, ast, st) => {
      const tv = ev(I, ast.args[0], st), dv = ev(I, ast.args[1], st);
      const occ = evNum(I, ast.args[2], st, 1), mode = evNum(I, ast.args[3], st, 0), fin = ast.args[4] ? vrai(ev(I, ast.args[4], st)) : false;
      const absent = ast.args[5] && ast.args[5].type !== 'EMPTY' ? ev(I, ast.args[5], st) : err('NA');
      if (isErr(occ)) return occ; if (isErr(mode)) return mode;
      const delims = elements(dv).map(x => String(raw(x)));
      const une = x => {
        if (isErr(x)) return x;
        const t = vide(x) ? '' : String(raw(x)), T = mode === 1 ? t.toLowerCase() : t;
        if (occ === 0 || Math.abs(occ) > t.length + 1) return err('VALUE');
        const pos = [];
        for (const d0 of delims) {
          const d = mode === 1 ? d0.toLowerCase() : d0;
          if (d === '') { pos.push([occ > 0 ? 0 : t.length, 0]); continue; }
          let i = T.indexOf(d); while (i >= 0) { pos.push([i, d.length]); i = T.indexOf(d, i + 1); }
        }
        pos.sort((a, b) => a[0] - b[0]);
        if (fin) { pos.unshift([0, 0]); pos.push([t.length, 0]); }
        const p = occ > 0 ? pos[occ - 1] : pos[pos.length + occ];
        if (!p) return absent;
        return avant ? t.slice(0, p[0]) : t.slice(p[0] + p[1]);
      };
      return isArr(tv) ? tableau(tv.data.map(r => r.map(une))) : une(tv);
    };
    H.TEXTBEFORE = texteAutour(true);
    H.TEXTAFTER = texteAutour(false);
    // ORGA.LIGNES / ORGA.COLS(vecteur; nombre; [remplir_avec])
    const organiser = parLigne => (I, ast, st) => {
      const lst = elements(ev(I, ast.args[0], st)), n = evNum(I, ast.args[1], st, NaN);
      if (isErr(n)) return n; if (!(n >= 1)) return err('NUM');
      const pad = ast.args[2] && ast.args[2].type !== 'EMPTY' ? ev(I, ast.args[2], st) : err('NA');
      const k = Math.trunc(n), out = [];
      for (let i = 0; i < lst.length; i += k) { const row = lst.slice(i, i + k); while (row.length < k) row.push(pad); out.push(row); }
      return tableau(parLigne ? out : transp(out));
    };
    H.WRAPROWS = organiser(true);
    H.WRAPCOLS = organiser(false);
    // ETENDRE(tableau; lignes; [colonnes]; [remplir_avec])
    H.EXPAND = (I, ast, st) => {
      const g = grille(ev(I, ast.args[0], st));
      const h = evNum(I, ast.args[1], st, g.length), w = evNum(I, ast.args[2], st, g[0].length);
      if (isErr(h)) return h; if (isErr(w)) return w;
      if (h < g.length || w < g[0].length) return err('VALUE', 'ETENDRE : taille plus petite que le tableau');
      const pad = ast.args[3] && ast.args[3].type !== 'EMPTY' ? ev(I, ast.args[3], st) : err('NA');
      const out = [];
      for (let r = 0; r < Math.trunc(h); r++) { const row = []; for (let c = 0; c < Math.trunc(w); c++) row.push(g[r] && c < g[r].length ? g[r][c] : pad); out.push(row); }
      return tableau(out);
    };
    H.TOROW = (I, ast, st) => { const c = H.TOCOL(I, ast, st); return isArr(c) ? tableau([c.data.map(r => r[0])]) : c; };
    H.SORTBY = (I, ast, st) => {
      const g = grille(ev(I, ast.args[0], st));
      const cles = [];
      for (let i = 1; i < ast.args.length; i += 2) {
        let k = grille(ev(I, ast.args[i], st));
        const o = ev(I, ast.args[i + 1], st), ord = o === OMIS ? 1 : num(o);
        cles.push({ k, ord: ord < 0 ? -1 : 1 });
      }
      const parLigne = cles.length && cles[0].k[0].length > 1 && cles[0].k.length === 1 && g[0].length === cles[0].k[0].length && g.length !== cles[0].k[0].length;
      const base = parLigne ? transp(g) : g;
      const valeurCle = (c, i) => parLigne ? c.k[0][i] : (c.k[i] || [])[0];
      for (const c of cles) if ((parLigne ? c.k[0].length : c.k.length) !== base.length) return err('VALUE', 'TRIERPAR : tailles différentes');
      const ordre = base.map((_, i) => i).sort((a, b) => {
        for (const c of cles) { const d = cmp(valeurCle(c, a), valeurCle(c, b)); if (d) return d * c.ord; }
        return a - b;
      });
      const res = ordre.map(i => base[i]);
      return tableau(parLigne ? transp(res) : res);
    };
    H.TEXTSPLIT = (I, ast, st) => {
      const t = raw(ev(I, ast.args[0], st));
      if (isErr(t)) return t;
      const delims = a => { const v = ev(I, a, st); return v === OMIS ? [] : elements(v).map(x => String(raw(x))).filter(x => x !== ''); };
      const dc = delims(ast.args[1]), dr = delims(ast.args[2]);
      const ign = ast.args[3] ? vrai(ev(I, ast.args[3], st)) : false;
      const casse = ast.args[4] ? num(ev(I, ast.args[4], st)) === 1 : false;
      const pad = ast.args[5] ? ev(I, ast.args[5], st) : err('NA');
      const decoupe = (s, ds) => {
        if (!ds.length) return [s];
        const re = new RegExp(ds.map(d => d.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), casse ? 'gi' : 'g');
        const p = s.split(re); return ign ? p.filter(x => x !== '') : p;
      };
      const lignes = decoupe(String(vide(t) ? '' : t), dr).map(l => decoupe(l, dc));
      const w = Math.max(...lignes.map(l => l.length));
      if (!w) return err('VALUE', 'Tableau vide (#CALC!)');
      return tableau(lignes.map(l => l.concat(Array.from({ length: w - l.length }, () => (pad === OMIS ? err('NA') : pad)))));
    };
    // FILTRE(tableau; inclure; [si_vide])
    H.FILTER = (I, ast, st) => {
      const g = grille(ev(I, ast.args[0], st));
      const inc = grille(ev(I, ast.args[1], st));
      const siVide = ev(I, ast.args[2], st);
      let garde;
      if (inc.length === g.length && inc[0].length === 1) {
        for (const r of inc) if (isErr(r[0])) return r[0];
        garde = g.filter((_, i) => vrai(inc[i][0]));
      } else if (inc.length === 1 && inc[0].length === g[0].length) {
        for (const x of inc[0]) if (isErr(x)) return x;
        const cols = transp(g).filter((_, i) => vrai(inc[0][i]));
        garde = cols.length ? transp(cols) : [];
      } else return err('VALUE', 'FILTRE : tailles différentes');
      if (!garde.length) return siVide === OMIS ? err('VALUE', 'Aucun résultat (#CALC!)') : siVide;
      return tableau(garde);
    };
    // INDEX(tableau; ligne; [colonne]) : 0 ou vide = ligne / colonne entière ; indices en tableau acceptés
    H.INDEX = (I, ast, st) => {
      const g = grille(ev(I, ast.args[0], st));
      if (g.length === 1 && g[0].length === 1 && isErr(g[0][0])) return g[0][0];
      const rv = ev(I, ast.args[1], st), cv = ev(I, ast.args[2], st);
      if (isErr(rv)) return rv; if (isErr(cv)) return cv;
      const une = (r, c) => {
        r = r === OMIS || vide(r) ? 0 : Math.trunc(num(r)); c = c === OMIS || vide(c) ? (ast.args.length < 3 && g.length === 1 ? null : 0) : Math.trunc(num(c));
        if (c === null) { c = r; r = 1; }                       // INDEX(ligne; n)
        if (isNaN(r) || isNaN(c) || r < 0 || c < 0 || r > g.length || c > g[0].length) return err('REF', 'Indice hors limites');
        if (r === 0 && c === 0) return tableau(g);
        if (r === 0) return g.length === 1 ? g[0][c - 1] : tableau(g.map(x => [x[c - 1]]));
        if (c === 0) return g[0].length === 1 ? g[r - 1][0] : tableau([g[r - 1]]);
        return g[r - 1][c - 1];
      };
      if (isArr(rv) || isArr(cv)) {
        const gr = grille(rv === OMIS ? 0 : rv), gc = grille(cv === OMIS ? OMIS : cv);
        const h = Math.max(gr.length, gc.length), w = Math.max(gr[0].length, gc[0].length);
        const out = [];
        for (let r = 0; r < h; r++) {
          const row = [];
          for (let c = 0; c < w; c++) {
            const a = (gr[r] || gr[0])[gr[0].length === 1 ? 0 : c], b = (gc[r] || gc[0])[gc[0].length === 1 ? 0 : c];
            const v = une(a, b === EmptyValue && cv === OMIS ? OMIS : b);
            row.push(isArr(v) ? err('VALUE') : v);
          }
          out.push(row);
        }
        return tableau(out);
      }
      return une(rv, cv);
    };
    // RECHERCHEX et EQUIVX : la valeur cherchée peut être un tableau (résultat de même forme)
    function leverPremier(nom) {
      return (I, ast, st) => {
        const k = ev(I, ast.args[0], st);
        const reste = ast.args.slice(1).map(a => (a.type === 'EMPTY') ? a : xval(I.evaluateAst(a, st)));
        const un = v => R.orig.call(I, Object.assign({}, ast, { args: [xval(v)].concat(reste) }), st);
        if (!isArr(k)) return un(k);
        return tableau(k.data.map(row => row.map(v => { const x = un(v); return isArr(x) ? (x.data[0] || [err('VALUE')])[0] : x; })));
      };
    }
    H.XLOOKUP = leverPremier('XLOOKUP');
    H.XMATCH = leverPremier('XMATCH');
    // CTXT(nombre; [décimales]; [sans_séparateur]) à la française
    H.FIXED = (I, ast, st) => {
      const n = evNum(I, ast.args[0], st, 0), d = evNum(I, ast.args[1], st, 2), sans = ast.args[2] ? vrai(ev(I, ast.args[2], st)) : false;
      if (isErr(n)) return n; if (isErr(d)) return d;
      const f = Math.pow(10, d), v = Math.round(Math.abs(n) * f) / f;
      let [e, dec] = (d > 0 ? v.toFixed(d) : String(Math.round(v / Math.pow(10, -d)) * Math.pow(10, -d))).split('.');
      if (!sans) e = e.replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
      return (n < 0 ? '-' : '') + e + (dec ? ',' + dec : '');
    };
    // A2# : tout le tableau débordé depuis A2 (taille réelle du dernier calcul)
    H.ANCHORARRAY = (I, ast, st) => {
      const a = ast.args[0];
      if (!a || a.type !== 'CELL_REFERENCE') return err('REF', 'Référence de débordement invalide');
      const adr = a.reference.toSimpleCellAddress(st.formulaAddress);
      let v;
      try { v = I.dependencyGraph.getCell(adr); } catch (e) { return err('REF', 'Feuille introuvable'); }
      if (v && v.array && typeof v.getCellValue === 'function') {
        let val;
        try { val = v.getCellValue(); } catch (e) { return err('REF', 'Débordement pas encore calculé'); }
        const t = R.tailles.get(cle(adr));
        if (t && isArr(val) && (t[0] < val.height() || t[1] < val.width())) return tableau(val.data.slice(0, t[0]).map(r => r.slice(0, t[1])));
        return val;
      }
      try { return I.dependencyGraph.getCellValue(adr); } catch (e) { return err('REF'); }
    };
    H.SINGLE = (I, ast, st) => { const v = ev(I, ast.args[0], st); return isArr(v) ? v.data[0][0] : v; };
    // PREVISION.ETS(date_cible; valeurs; chronologie; [saisonnalité]; [complétion]; [agrégation])
    H['FORECAST.ETS'] = (I, ast, st) => {
      const cible = ev(I, ast.args[0], st), ys = elements(ev(I, ast.args[1], st)), xs = elements(ev(I, ast.args[2], st));
      const sv = ev(I, ast.args[3], st), saison = sv === OMIS ? 1 : Math.trunc(num(sv));
      for (const v of ys.concat(xs)) if (isErr(v)) return v;
      if (ys.length !== xs.length) return err('NA', 'PREVISION.ETS : tailles différentes');
      const m = ets(xs.map(num), ys.map(num), saison);
      if (isErr(m)) return m;
      const une = t => { t = num(t); return isNaN(t) ? err('VALUE') : m(t); };
      return isArr(cible) ? tableau(cible.data.map(r => r.map(une))) : une(cible);
    };
    function ets(xs, ys, saison) {
      const pts = xs.map((x, i) => [x, ys[i]]).filter(p => !isNaN(p[0]) && !isNaN(p[1])).sort((a, b) => a[0] - b[0]);
      if (pts.length < 3) return err('NUM', 'PREVISION.ETS : historique trop court');
      const x0 = pts[0][0], pas = Math.min(...pts.slice(1).map((p, i) => p[0] - pts[i][0]).filter(d => d > 0));
      if (!isFinite(pas)) return err('NUM');
      const n = Math.round((pts[pts.length - 1][0] - x0) / pas) + 1, y = new Array(n).fill(NaN);
      pts.forEach(p => { y[Math.round((p[0] - x0) / pas)] = p[1]; });
      for (let i = 0; i < n; i++) if (isNaN(y[i])) { let a = i - 1, b = i + 1; while (b < n && isNaN(y[b])) b++; y[i] = b < n ? y[a] + (y[b] - y[a]) * (i - a) / (b - a) : y[a]; }
      let p = saison === 1 ? detecterSaison(y) : saison > 1 ? saison : 0;
      if (p >= n / 2 || p < 2) p = 0;
      let best = null;
      const grilleP = [0.05, 0.2, 0.4, 0.6, 0.8];
      for (const a of grilleP) for (const b of [0.01, 0.1, 0.3]) for (const g of (p ? [0.05, 0.2, 0.5] : [0])) {
        const r = holtWinters(y, p, a, b, g);
        if (!best || r.sse < best.sse) best = r;
      }
      return t => { const h = (t - x0) / pas - (n - 1); return best.niveau + best.tendance * h + (p ? best.saisons[((Math.round(n - 1 + h) % p) + p) % p] : 0); };
    }
    function detecterSaison(y) {
      const n = y.length; if (n < 8) return 0;
      const d = y.map((v, i) => i ? v - y[i - 1] : 0).slice(1), moy = d.reduce((s, v) => s + v, 0) / d.length;
      const v0 = d.reduce((s, v) => s + (v - moy) ** 2, 0); if (!v0) return 0;
      let best = 0, bestR = 0.3;
      for (let p = 2; p <= Math.floor(n / 2); p++) {
        let s = 0; for (let i = p; i < d.length; i++) s += (d[i] - moy) * (d[i - p] - moy);
        const r = s / v0; if (r > bestR) { bestR = r; best = p; }
      }
      return best;
    }
    function holtWinters(y, p, a, b, g) {
      const n = y.length;
      let niveau = y[0], tendance = n > 1 ? y[1] - y[0] : 0;
      const saisons = new Array(p || 1).fill(0);
      if (p) {
        const cycles = Math.floor(n / p), moyennes = [];
        for (let c = 0; c < cycles; c++) moyennes.push(y.slice(c * p, c * p + p).reduce((s, v) => s + v, 0) / p);
        for (let i = 0; i < p; i++) { let s = 0; for (let c = 0; c < cycles; c++) s += y[c * p + i] - moyennes[c]; saisons[i] = s / Math.max(1, cycles); }
        niveau = moyennes[0]; tendance = cycles > 1 ? (moyennes[1] - moyennes[0]) / p : 0;
      }
      let sse = 0;
      for (let i = 0; i < n; i++) {
        const s = p ? saisons[i % p] : 0, prev = niveau + tendance + s;
        if (i) sse += (y[i] - prev) ** 2;
        const nv = a * (y[i] - s) + (1 - a) * (niveau + tendance);
        tendance = b * (nv - niveau) + (1 - b) * tendance;
        if (p) saisons[i % p] = g * (y[i] - nv) + (1 - g) * s;
        niveau = nv;
      }
      return { sse, niveau: niveau - tendance, tendance, saisons };     // niveau ramené au dernier point
    }
    return H;
  }

  const cle = a => a.sheet + '!' + a.row + '!' + a.col;

  // ------------------------------------------------------------- installation
  const X = {};
  X.version = '1.0';
  X.DYN = DYN;

  // À appeler une fois, avant de construire le moteur : la fonction d'enveloppe des débordements
  X.enregistrer = function (M) {
    if (!M || !M.FunctionPlugin || M._x365) return;
    M._x365 = true;
    const { FunctionPlugin, FunctionArgumentType: T, ArraySize } = M;
    class X365 extends FunctionPlugin {
      spill(ast, state) {
        const R = this.interpreter.__x365;
        const h = ast.args[0].value, w = ast.args[1].value;
        let v = this.evaluateAst(ast.args[2], state);
        const T2 = outils(M);
        if (T2.isLam(v)) v = T2.err('VALUE', 'Une LAMBDA doit être appelée (#CALC!)');
        if (R) {
          const k = cle(state.formulaAddress), t = T2.isArr(v) ? [v.height(), v.width()] : [1, 1];
          R.tailles.set(k, t);
          if (t[0] !== h || t[1] !== w) R.aCorriger.add(k);   // l'appli relance la cellule avec la bonne taille
        }
        if (T2.isArr(v) && h * w === 1) return v.data[0][0];
        // résultat plus grand que la taille annoncée : le moteur refuse ; on tronque, la case sera relancée à la bonne taille
        if (T2.isArr(v) && (v.height() > h || v.width() > w)) return T2.tableau(v.data.slice(0, h).map(r => r.slice(0, w)));
        return v;
      }
      spillSize(ast) {
        const a = ast.args;
        const ok = x => x && x.type === 'NUMBER';
        return ok(a[0]) && ok(a[1]) ? new ArraySize(Math.max(1, a[1].value), Math.max(1, a[0].value)) : ArraySize.scalar();
      }
    }
    X365.implementedFunctions = {
      X365SPILL: { method: 'spill', arraySizeMethod: 'spillSize', parameters: [{ argumentType: T.ANY }], repeatLastArgs: 1, vectorizationForbidden: true }
    };
    const n = { X365SPILL: 'X365SPILL' };
    try { M.HyperFormula.registerFunctionPlugin(X365, { enGB: n, enUS: n }); }
    catch (e) { try { M.HyperFormula.registerFunctionPlugin(X365, { enGB: n }); } catch (e2) { console.warn('Excel 365 : enveloppe indisponible', e2); } }
  };

  // Valeurs par défaut des arguments laissés vides, par position (fonctions où Excel lit « vide » comme « omis »)
  const DEFAUTS = {
    SEQUENCE: { 1: 1, 2: 1, 3: 1 }, SORT: { 1: 1, 2: 1, 3: 0 }, XMATCH: { 2: 0, 3: 1 }, XLOOKUP: { 4: 0, 5: 1 },
    UNIQUE: { 1: 0, 2: 0 }, 'WORKDAY.INTL': { 2: 1 }, 'NETWORKDAYS.INTL': { 2: 1 },
  };

  // Branche l'interception sur un moteur construit ; renvoie le registre
  X.installer = function (M, hf) {
    const I = hf._evaluator.interpreter;
    const R = { M, hf, lambdas: new Map(), noms: new Map(), tailles: new Map(), aCorriger: new Set(), profondeur: 0 };
    const proto = Object.getPrototypeOf(I);
    if (!proto.__x365orig) {
      proto.__x365orig = proto.evaluateAstWithoutPostprocessing;
      proto.evaluateAstWithoutPostprocessing = function (ast, state) {
        const reg = this.__x365;
        if (reg) {
          switch (ast.type) {
            case 'X_VAL': {
              // copie : l'arithmétique matricielle du moteur modifie les tableaux sur place
              const v = ast.value;
              if (v === OMIS) return reg.M.EmptyValue;
              return v instanceof reg.M.SimpleRangeValue ? reg.M.SimpleRangeValue.onlyValues(v.data.map(r => r.slice())) : v;
            }
            case 'X_CALLVAL': return reg.appelValeur(this, ast, state);
            case 'FUNCTION_CALL': {
              const def = DEFAUTS[ast.procedureName];
              if (def && ast.args.some(a => a && a.type === 'EMPTY')) {
                // argument laissé vide au milieu (SEQUENCE(3;;2025)) : Excel prend la valeur par défaut, le moteur prendrait 0
                ast = Object.assign({}, ast, { args: ast.args.map((a, i) => a && a.type === 'EMPTY' && def[i] !== undefined ? { type: 'NUMBER', value: def[i] } : a) });
              }
              const lam = reg.lambdas.get(ast.procedureName);
              if (lam) return reg.appelNomme(this, lam, ast, state);
              const h = reg.H[ast.procedureName];
              if (h) return h(this, ast, state);
              break;
            }
          }
        }
        return proto.__x365orig.call(this, ast, state);
      };
    }
    R.orig = proto.__x365orig;
    R.H = fonctions(M, R);
    I.__x365 = R;
    return R;
  };

  // Noms définis : les LAMBDA deviennent des fonctions (appelées sans passer par le moteur) ; les autres
  // restent des noms du moteur (il les décale lui-même quand on insère des lignes). R.noms garde la liste
  // des noms-plages et des noms dynamiques (Feuille!A2#) pour ajouter leurs dépendances aux formules.
  X.definirNoms = function (R, liste) {
    R.lambdas.clear(); R.noms.clear(); R.depsCache = new Map();
    const parse = f => R.hf._parser.parse(f, { sheet: 0, col: 0, row: 0 });
    const lambdasTexte = new Map();
    for (const { nom, formule } of liste) {
      const p = parse(formule);
      if (p.errors && p.errors.length) continue;
      const ast = p.ast, N = nom.toUpperCase();
      if (ast.type === 'FUNCTION_CALL' && ast.procedureName === 'LAMBDA') {
        const params = ast.args.slice(0, -1).map(a => ({ nom: nomParam(a.expressionName || ''), opt: /^_opt_/i.test(a.expressionName || '') }));
        R.lambdas.set(N, { [LAMBDA_TAG]: true, params, body: ast.args[ast.args.length - 1] });
        lambdasTexte.set(N, formule);
      } else if (['CELL_RANGE', 'COLUMN_RANGE', 'ROW_RANGE'].includes(ast.type) || (ast.type === 'FUNCTION_CALL' && DYN.has(ast.procedureName))) {
        R.noms.set(N, ast);
      }
    }
    R.lambdasTexte = lambdasTexte;
    return R;
  };

  // Dépendances d'une LAMBDA nommée (plages et noms lus par son corps, et par les LAMBDA qu'elle appelle)
  X.dependancesLambda = function (R, nom, nomsClasseur) {
    R.depsCache = R.depsCache || new Map();
    const vu = new Set(), deps = new Set();
    const visiter = N => {
      if (vu.has(N)) return; vu.add(N);
      const f = R.lambdasTexte && R.lambdasTexte.get(N); if (!f) return;
      for (const m of horsChaines(f).matchAll(RX_REF)) deps.add(m[0]);
      for (const m of horsChaines(f).matchAll(/[A-Za-z_À-ÿ][\w.À-ÿ]*/g)) {
        const id = m[0].toUpperCase();
        if (R.lambdas.has(id)) visiter(id);
        else if (nomsClasseur && nomsClasseur.has(id)) deps.add(m[0]);
      }
    };
    visiter(nom.toUpperCase());
    return [...deps];
  };

  // ------------------------------------------------------------- réécriture
  const RX_REF = /(?:(?:'(?:[^']|'')+'|[A-Za-z_À-ÿ][\w.À-ÿ]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/g;
  function horsChaines(f) { return f.replace(/"(?:[^"]|"")*"/g, '""'); }
  const colLettre = c => { let s = '', n = c + 1; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const feuilleRef = s => "'" + String(s).replace(/'/g, "''") + "'!";
  const a1 = (s, r, c) => feuilleRef(s) + '$' + colLettre(c) + '$' + (r + 1);
  const plage = (s, r0, c0, r1, c1) => (r0 === r1 && c0 === c1) ? a1(s, r0, c0) : feuilleRef(s) + '$' + colLettre(c0) + '$' + (r0 + 1) + ':$' + colLettre(c1) + '$' + (r1 + 1);

  const SPECIAUX = {
    '#ALL': 'tout', '#TOUT': 'tout', '#DATA': 'donnees', '#DONNÉES': 'donnees', '#DONNEES': 'donnees',
    '#HEADERS': 'entetes', '#EN-TÊTES': 'entetes', '#EN-TETES': 'entetes', '#TOTALS': 'totaux', '#TOTAUX': 'totaux',
    '#THIS ROW': 'ligne', '#CETTE LIGNE': 'ligne'
  };
  const desc = n => n.replace(/'([[\]#'])/g, '$1').trim();

  // Une référence structurée -> texte A1 (ou #REF!)
  function resoudre(t, contenu, ctx) {
    const cols = t.cols.map(c => c.toUpperCase());
    let zone = 'donnees', c0 = null, c1 = null;
    const morceaux = [];
    let s = contenu.trim();
    if (s.startsWith('@')) { zone = 'ligne'; s = s.slice(1).trim(); }
    if (!s.startsWith('[') && s !== '') morceaux.push(s);
    else {
      let i = 0, prof = 0, deb = -1;
      for (; i < s.length; i++) {
        const ch = s[i];
        if (ch === "'" ) { i++; continue; }
        if (ch === '[') { if (prof === 0) deb = i + 1; prof++; }
        else if (ch === ']') { prof--; if (prof === 0) morceaux.push(s.slice(deb, i)); }
        else if (prof === 0 && ch === ':') morceaux.push(':');
      }
    }
    const noms = [];
    let plageCol = false;
    for (const m of morceaux) {
      if (m === ':') { plageCol = true; continue; }
      const u = desc(m).toUpperCase();
      if (SPECIAUX[u]) { zone = SPECIAUX[u]; continue; }
      if (u.startsWith('@')) { zone = 'ligne'; noms.push(desc(m).slice(1).replace(/^\[|\]$/g, '').toUpperCase()); continue; }
      noms.push(u);
    }
    if (noms.length) {
      const i0 = cols.indexOf(noms[0]), i1 = cols.indexOf(noms[noms.length - 1]);
      if (i0 < 0 || i1 < 0) return '#REF!';
      c0 = t.c0 + Math.min(i0, i1); c1 = t.c0 + Math.max(i0, i1);
      if (noms.length > 1 && !plageCol) { c0 = t.c0 + i0; c1 = t.c0 + i0; }
    } else { c0 = t.c0; c1 = t.c1; }
    const hd = t.entete ? t.r0 : null, d0 = t.entete ? t.r0 + 1 : t.r0, d1 = t.r1 - (t.totaux ? 1 : 0);
    switch (zone) {
      case 'ligne': if (!ctx || ctx.ligne == null || ctx.feuille !== t.feuille || ctx.ligne < d0 || ctx.ligne > d1) return '#REF!';
        return plage(t.feuille, ctx.ligne, c0, ctx.ligne, c1);
      case 'entetes': return hd == null ? '#REF!' : plage(t.feuille, hd, c0, hd, c1);
      case 'totaux': return t.totaux ? plage(t.feuille, t.r1, c0, t.r1, c1) : '#REF!';
      case 'tout': return plage(t.feuille, t.r0, c0, t.r1, c1);
      default: return d1 < d0 ? '#REF!' : plage(t.feuille, d0, c0, d1, c1);
    }
  }

  // Réécrit une formule (syntaxe du moteur, noms anglais) pour HyperFormula.
  // ctx : { tables: Map(NOM -> table), feuille, ligne, col, sep: ';', taille: [h, l], nomDef: bool,
  //         lambdas: Set(NOMS), deps: fonction(NOM) -> [références] }
  X.reecrire = function (formule, ctx) {
    ctx = ctx || {};
    let f = String(formule);
    if (f[0] === '=') f = f.slice(1);
    f = f.replace(/_xlfn\._xlws\.|_xlfn\.|_xlws\.|_xlpm\./g, '');
    const tables = ctx.tables || new Map();
    const tableDe = () => { for (const t of tables.values()) if (t.feuille === ctx.feuille && ctx.ligne >= t.r0 && ctx.ligne <= t.r1 && ctx.col >= t.c0 && ctx.col <= t.c1) return t; return null; };
    // 1. références structurées et paramètres facultatifs [x] des LAMBDA
    let out = '', i = 0;
    while (i < f.length) {
      const ch = f[i];
      if (ch === '"') { const j = finChaine(f, i); out += f.slice(i, j); i = j; continue; }
      if (ch === "'") { const j = f.indexOf("'", i + 1); const k = j < 0 ? f.length : j + 1; out += f.slice(i, k); i = k; continue; }
      if (ch === '[') {
        const j = finCrochet(f, i), contenu = f.slice(i + 1, j - 1);
        const m = /([A-Za-z_À-ÿ\\][\w.À-ÿ]*)$/.exec(out);
        const t = m && tables.get(m[1].toUpperCase());
        if (t) { out = out.slice(0, out.length - m[1].length) + resoudre(t, contenu, ctx); i = j; continue; }
        if (!m) {
          // [x] juste dans les paramètres d'une LAMBDA : paramètre facultatif (même dans un tableau, sauf colonne de ce nom)
          const param = /^[A-Za-z_À-ÿ][\w.À-ÿ]*$/.test(contenu) && dansParamsLambda(out);
          const t2 = tableDe();
          if (t2 && !(param && !t2.cols.some(c => c.toUpperCase() === contenu.toUpperCase()))) { out += resoudre(t2, contenu, ctx); i = j; continue; }
          if (param) { out += '_opt_' + contenu; i = j; continue; }
        }
        out += f.slice(i, j); i = j; continue;
      }
      out += ch; i++;
    }
    f = out;
    // 2. nom de tableau seul (= ses données)
    f = remplacerHorsChaines(f, s => s.replace(/(^|[^\w.À-ÿ'!$])([A-Za-z_À-ÿ][\w.À-ÿ]*)(?![\w.À-ÿ(!\[])/g, (m, a, n) => {
      const t = tables.get(n.toUpperCase());
      return t ? a + resoudre(t, '#Data', ctx) : m;
    }));
    // 3. VRAI / FAUX sans parenthèses (le moteur attend TRUE() / FALSE())
    f = remplacerHorsChaines(f, s => s.replace(/(^|[^\w.À-ÿ'!$])(TRUE|FALSE)(?![\w.À-ÿ(])/gi, (m, a, b) => a + b.toUpperCase() + '()'));
    // 4. débordements A2# -> ANCHORARRAY(A2)
    f = remplacerHorsChaines(f, s => s.replace(/((?:(?:'(?:[^']|'')+'|[A-Za-z_À-ÿ][\w.À-ÿ]*)!)?\$?[A-Z]{1,3}\$?\d+)#/g, 'ANCHORARRAY($1)'));
    if (ctx.nomDef || ctx.sansEnveloppe) return '=' + f;
    // 5. enveloppe : taille du débordement + dépendances des LAMBDA nommées
    const sep = ctx.sep || ';';
    const ids = new Set((horsChaines(f).match(/[A-Za-z_À-ÿ][\w.À-ÿ]*(?=\s*\()/g) || []).map(x => x.toUpperCase()));
    const lams = [...ids].filter(x => ctx.lambdas && ctx.lambdas.has(x));
    // noms dynamiques (plage débordée, formule) : ajoutés aux dépendances, sinon LIGNES(nom) ou INDEX(nom;…) ne seraient pas recalculés
    const nomsLus = ctx.nomsDyn && ctx.nomsDyn.size ? [...new Set((horsChaines(f).match(/(?<![\w.À-ÿ'!$])[A-Za-z_À-ÿ][\w.À-ÿ]*(?![\w.À-ÿ(!\[])/g) || []))].filter(x => ctx.nomsDyn.has(x.toUpperCase())) : [];
    const dyn = lams.length || nomsLus.length || [...ids].some(x => DYN.has(x));
    if (!dyn) return '=' + f;
    const deps = new Set(nomsLus);
    if (ctx.deps) lams.forEach(l => ctx.deps(l).forEach(d => deps.add(d)));
    const [h, w] = ctx.taille || [1, 1];
    return '=X365SPILL(' + h + sep + w + sep + f + [...deps].map(d => sep + d).join('') + ')';
  };

  // La fin de out est-elle dans la liste de paramètres d'une LAMBDA ? (parenthèse ouvrante la plus proche précédée de LAMBDA)
  function dansParamsLambda(out) {
    let prof = 0, chaine = false;
    for (let k = out.length - 1; k >= 0; k--) {
      const ch = out[k];
      if (ch === '"') { chaine = !chaine; continue; }
      if (chaine) continue;
      if (ch === ')') prof++;
      else if (ch === '(') { if (prof === 0) return /LAMBDA\s*$/i.test(out.slice(0, k)); prof--; }
    }
    return false;
  }
  function finChaine(f, i) { let j = i + 1; while (j < f.length) { if (f[j] === '"') { if (f[j + 1] === '"') { j += 2; continue; } return j + 1; } j++; } return f.length; }
  function finCrochet(f, i) { let p = 0, j = i; for (; j < f.length; j++) { if (f[j] === "'" && j + 1 < f.length) { j++; continue; } if (f[j] === '[') p++; else if (f[j] === ']') { p--; if (p === 0) return j + 1; } } return f.length; }
  function remplacerHorsChaines(f, fn) {
    const parts = []; let i = 0, buf = '';
    while (i < f.length) {
      if (f[i] === '"') { parts.push(fn(buf)); buf = ''; const j = finChaine(f, i); parts.push(f.slice(i, j)); i = j; continue; }
      buf += f[i]; i++;
    }
    parts.push(fn(buf));
    return parts.join('');
  }

  // Forme lisible d'une formule lue dans un fichier Excel (préfixes retirés, A2#, [@Col])
  X.normaliserFichier = function (f) {
    if (!f) return f;
    let s = String(f).replace(/_xlfn\._xlws\.|_xlfn\.|_xlws\.|_xlpm\./g, '');
    s = remplacerHorsChaines(s, p => p
      .replace(/ANCHORARRAY\(((?:(?:'(?:[^']|'')+'|[A-Za-z_À-ÿ][\w.À-ÿ]*)!)?\$?[A-Z]{1,3}\$?\d+)\)/g, '$1#')
      .replace(/\[\[#This Row\],\s*\[([^\]]+)\]\]/gi, (m, c) => /^[\w À-ÿ°²]+$/.test(c) && !/\s/.test(c) ? '[@' + c + ']' : '[@[' + c + ']]')
      .replace(/\[#This Row\]/gi, '[@]'));
    return s;
  };

  // Inverse de reecrire, pour une formule relue dans le moteur (après insertion de lignes, suppression de feuille…) :
  // retire l'enveloppe, rend A2# et les paramètres [x], et retrouve les références de tableau quand la plage
  // correspond exactement à une colonne (ou à la ligne courante) d'un tableau.
  // ctx : { tables: Map, feuille, ligne, col, sep }
  X.deReecrire = function (formule, ctx) {
    ctx = ctx || {};
    let f = String(formule); const eq = f[0] === '='; if (eq) f = f.slice(1);
    const sep = ctx.sep || ';';
    const m0 = /^\s*X365SPILL\s*\(/i.exec(f);
    if (m0) { const a = argumentsDe(f, m0[0].length - 1, sep); if (a && a.length >= 3) f = a[2].trim(); }
    f = remplacerHorsChaines(f, p => p
      .replace(/ANCHORARRAY\(((?:(?:'(?:[^']|'')+'|[A-Za-z_À-ÿ][\w.À-ÿ]*)!)?\$?[A-Z]{1,3}\$?\d+)\)/g, '$1#')
      .replace(/(^|[^\w.À-ÿ])_opt_([A-Za-z_À-ÿ][\w.À-ÿ]*)/g, '$1[$2]'));
    const tables = ctx.tables;
    if (tables && tables.size) {
      const nomCol = (t, c) => t.cols[c - t.c0];
      const sur = c => /[\[\]#']/.test(c) ? null : c;
      const ligneDe = c => /^[\wÀ-ÿ]+$/.test(c) ? '[@' + c + ']' : '[@[' + c + ']]';
      f = remplacerHorsChaines(f, p => p.replace(/(^|[^\w.À-ÿ$'])(?:(?:'((?:[^']|'')+)'|([A-Za-z_À-ÿ][\w.À-ÿ]*))!)?\$([A-Z]{1,3})\$(\d+)(?::\$([A-Z]{1,3})\$(\d+))?(?![\w(#!])/g,
        (m, av, fq, fn, ca, ra, cb, rb) => {
          const feuille = fq != null ? fq.replace(/''/g, "'") : fn != null ? fn : ctx.feuille;
          const c0 = colNum(ca), r0 = +ra - 1, c1 = cb ? colNum(cb) : c0, r1 = rb ? +rb - 1 : r0;
          for (const t of tables.values()) {
            if (t.feuille !== feuille || c0 < t.c0 || c1 > t.c1) continue;
            const d0 = t.entete ? t.r0 + 1 : t.r0, d1 = t.r1 - (t.totaux ? 1 : 0);
            if (r0 === d0 && r1 === d1 && d1 > d0) {
              if (c0 === t.c0 && c1 === t.c1 && t.c1 > t.c0) return av + t.nom;
              const a = sur(nomCol(t, c0)), b = sur(nomCol(t, c1)); if (!a || !b) continue;
              return av + t.nom + (c0 === c1 ? '[' + a + ']' : '[[' + a + ']:[' + b + ']]');
            }
            if (!rb && r0 === ctx.ligne && feuille === ctx.feuille && r0 >= d0 && r0 <= d1) {
              const a = sur(nomCol(t, c0)); if (!a) continue;
              const dedans = ctx.col >= t.c0 && ctx.col <= t.c1;
              return av + (dedans ? '' : t.nom) + ligneDe(a);
            }
          }
          return m;
        }));
    }
    return (eq ? '=' : '') + f;
  };
  function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
  // Arguments d'un appel dont la parenthèse ouvrante est à l'indice i (chaînes, feuilles entre apostrophes et crochets respectés)
  function argumentsDe(f, i, sep) {
    const out = []; let prof = 0, deb = i + 1;
    for (let j = i; j < f.length; j++) {
      const ch = f[j];
      if (ch === '"') { j = finChaine(f, j) - 1; continue; }
      if (ch === "'") { const k = f.indexOf("'", j + 1); if (k < 0) return null; j = k; continue; }
      if (ch === '(' || ch === '[' || ch === '{') prof++;
      else if (ch === ')' || ch === ']' || ch === '}') { prof--; if (prof === 0) { out.push(f.slice(deb, j)); return out; } }
      else if (ch === sep && prof === 1) { out.push(f.slice(deb, j)); deb = j + 1; }
    }
    return null;
  }

  // Tailles de débordement à corriger après un calcul : [{ feuille, ligne, col, taille }]
  X.taillesAcorriger = function (R, hints) {
    const res = [];
    for (const [k, t] of R.tailles) {
      const h = hints.get(k);
      if (h && (h[0] !== t[0] || h[1] !== t[1])) { const [s, r, c] = k.split('!').map(Number); res.push({ sheet: s, row: r, col: c, taille: t }); }
    }
    return res;
  };
  X.cle = cle;

  root.Excel365 = X;
  if (typeof module !== 'undefined' && module.exports) module.exports = X;
})(typeof window !== 'undefined' ? window : globalThis);
