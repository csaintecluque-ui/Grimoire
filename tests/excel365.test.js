// Tests de la couche Excel 365 (lib/excel365.js) sur le moteur de calcul, sans navigateur :
//   node tests/excel365.test.js
// Le classeur est chargé comme dans app.js : tableaux, noms (dont LAMBDA), formules réécrites,
// puis les débordements sont relancés à leur taille réelle.
'use strict';
const fs = require('fs'), path = require('path');
const RACINE = path.join(__dirname, '..');
const HF = require(path.join(RACINE, 'lib/hyperformula.full.min.js'));
const X = require(path.join(RACINE, 'lib/excel365.js'));

// fonctions ajoutées par Grimoire (RECHERCHEX, TRIER, UNIQUE…) : reprises telles quelles dans app.js
const src = fs.readFileSync(path.join(RACINE, 'app.js'), 'utf8');
const i0 = src.indexOf('function registerExtraFunctions(');
let i = src.indexOf('{', i0), prof = 0;
for (; i < src.length; i++) { if (src[i] === '{') prof++; else if (src[i] === '}' && --prof === 0) break; }
new Function('M', src.slice(i0, i + 1) + '\nregisterExtraFunctions(M);')(HF);
X.enregistrer(HF);

const colNum = s => s.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
const pos = a => { const m = /^([A-Z]+)(\d+)$/.exec(a); return { col: colNum(m[1]), row: +m[2] - 1 }; };

function charger(model) {
  const hf = HF.HyperFormula.buildEmpty({ licenseKey: 'gpl-v3', decimalSeparator: ',', thousandSeparator: '', functionArgSeparator: ';',
    arrayColumnSeparator: ';', arrayRowSeparator: '|', useArrayArithmetic: true });
  const R = X.installer(HF, hf), ids = {}, tables = new Map(), sp = new Map(), formules = new Map();
  model.feuilles.forEach(f => { ids[f.nom] = hf.getSheetId(hf.addSheet(f.nom)); });
  (model.tables || []).forEach(t => {
    const [a, b] = t.ref.split(':').map(pos);
    tables.set(t.nom.toUpperCase(), { nom: t.nom, feuille: t.feuille, r0: a.row, c0: a.col, r1: b.row, c1: b.col, cols: t.cols, entete: true, totaux: false });
  });
  const defs = (model.noms || []).map(n => ({ nom: n.nom, formule: X.reecrire(n.formule, { tables, nomDef: true }) }));
  X.definirNoms(R, defs);
  defs.forEach(d => { if (!R.lambdas.has(d.nom.toUpperCase())) hf.addNamedExpression(d.nom, d.formule); });
  const nomsSet = new Set(defs.map(d => d.nom.toUpperCase()));
  const nomsDyn = new Set([...R.noms].filter(([, a]) => a.type === 'FUNCTION_CALL').map(([k]) => k));
  const ctx = (feuille, row, col) => ({ tables, feuille, ligne: row, col, sep: ';', taille: sp.get(X.cle({ sheet: ids[feuille], row, col })) || [1, 1],
    lambdas: new Set(R.lambdas.keys()), nomsDyn, deps: n => X.dependancesLambda(R, n, nomsSet) });
  hf.batch(() => model.feuilles.forEach(f => Object.entries(f.cases).forEach(([a, v]) => {
    const p = pos(a);
    if (typeof v === 'string' && v[0] === '=') { formules.set(X.cle({ sheet: ids[f.nom], row: p.row, col: p.col }), { f: v, feuille: f.nom, ...p }); v = X.reecrire(v, ctx(f.nom, p.row, p.col)); }
    hf.setCellContents({ sheet: ids[f.nom], row: p.row, col: p.col }, [[v]]);
  })));
  for (let tour = 0; tour < 10 && R.aCorriger.size; tour++) {
    const ks = [...R.aCorriger]; R.aCorriger.clear();
    hf.batch(() => ks.forEach(k => { const F = formules.get(k); if (!F) return; sp.set(k, R.tailles.get(k)); hf.setCellContents({ sheet: ids[F.feuille], row: F.row, col: F.col }, [[X.reecrire(F.f, ctx(F.feuille, F.row, F.col))]]); }));
  }
  const val = (feuille, a) => { const p = pos(a), v = hf.getCellValue({ sheet: ids[feuille], row: p.row, col: p.col }); return v && typeof v === 'object' && 'value' in v ? v.value : v; };
  return { val, col: (feuille, a, n) => Array.from({ length: n }, (_, k) => { const p = pos(a); return val(feuille, String.fromCharCode(65 + p.col) + (p.row + 1 + k)); }) };
}

const c = charger({
  feuilles: [
    { nom: 'Ventes', cases: { A1: 'Client', B1: 'Montant', C1: 'Double', A2: 'Durand', B2: 120, A3: 'Martin', B3: 80, A4: 'Durand', B4: 50,
      C2: '=[@Montant]*2', C3: '=[@Montant]*2', C4: '=[@Montant]*2' } },
    { nom: 'Calc', cases: {
      A1: '=LET(x;1;x+2)', A2: '=REDUCE(0;SEQUENCE(4);LAMBDA(a;b;a+b))', A3: '=SUM(B1#)', A4: '=ROWS(B1#)', A5: '=FACT2(5)',
      A6: '=LET(f;LAMBDA(x;[y];IF(ISOMITTED(y);x;x+y));f(1)+f(1;10))', A7: '=SUM(tblVentes[Montant])', A8: '=SUMIFS(tblVentes[Montant];tblVentes[Client];"Durand")',
      A9: '=TEXTJOIN(",";TRUE();UNIQUE(tblVentes[Client]))', A10: '=ROWS(nListe)', A11: '=TEXTJOIN(",";TRUE();TAKE(SORTBY(tblVentes[Client];tblVentes[Montant]);2))',
      A12: '=SUBSTITUTE("abc";"";"x")', A13: '=TEXTBEFORE("Jean Dupont";" ")', A14: '=TEXTJOIN(",";TRUE();SEQUENCE(3;;10))', A15: '=TEXTJOIN(",";TRUE();SORT(VSTACK(3;1;2);;-1))',
      A16: '=LET(d;SEQUENCE(4);TEXTJOIN(",";TRUE();IF(ISODD(SEQUENCE(4));2*d;d)))', A17: '=SUM(tblVentes[Double])', A18: '=MAP(5;LAMBDA(v;v*2))',
      B1: '=SEQUENCE(4)', D1: '=FILTER(tblVentes[Client];tblVentes[Montant]>60)' } },
  ],
  tables: [{ nom: 'tblVentes', feuille: 'Ventes', ref: 'A1:C4', cols: ['Client', 'Montant', 'Double'] }],
  noms: [{ nom: 'FACT2', formule: '=LAMBDA(n;IF(n<=1;1;n*FACT2(n-1)))' }, { nom: 'nListe', formule: '=Calc!$B$1#' }],
});

const attendus = [
  ['A1', 3], ['A2', 10], ['A3', 10], ['A4', 4], ['A5', 120], ['A6', 12], ['A7', 250], ['A8', 170], ['A9', 'Durand,Martin'], ['A10', 4],
  ['A11', 'Durand,Martin'], ['A12', 'abc'], ['A13', 'Jean'], ['A14', '10,11,12'], ['A15', '3,2,1'], ['A16', '2,2,6,4'], ['A17', 500], ['A18', 10],
];
let ko = 0;
for (const [a, e] of attendus) { const g = c.val('Calc', a); if (g !== e) { ko++; console.log('ÉCHEC', a, '→', g, 'attendu', e); } }
const filtre = c.col('Calc', 'D1', 2).join(',');
if (filtre !== 'Durand,Martin') { ko++; console.log('ÉCHEC FILTRE débordé →', filtre); }

// réécriture et retour : la formule d'origine se retrouve après un passage dans le moteur
const tables = new Map([['TBLVENTES', { nom: 'tblVentes', feuille: 'Ventes', r0: 0, c0: 0, r1: 3, c1: 2, cols: ['Client', 'Montant', 'Double'], entete: true, totaux: false }]]);
const ctx = { tables, feuille: 'Ventes', ligne: 2, col: 2, sep: ';', taille: [1, 1], lambdas: new Set() };
for (const f of ['=SUM(tblVentes[Montant])+[@Montant]', '=SUM(B1#)', '=LAMBDA(a;[b];a)']) {
  const retour = X.deReecrire(X.reecrire(f, ctx), ctx);
  if (retour !== f) { ko++; console.log('ÉCHEC aller-retour', f, '→', retour); }
}
console.log(ko ? ko + ' échec(s)' : 'Tous les tests Excel 365 passent (' + (attendus.length + 4) + ').');
process.exit(ko ? 1 : 0);
