/* Export du rapport mensuel en Word (.docx) et PowerPoint (.pptx), généré dans le navigateur.
   Dépend des bibliothèques docx et pptxgenjs, et des fonctions de index.html (DATA, somme, fosas, meta…). */
(function () {
  const CL = {teal:'0F5C63', mid:'2A7A82', ink:'16262E', sand:'E9EFE9', pale:'F4F7F4', red:'B4380F', redBg:'FBEDE7', blue:'2F6FE0', pink:'EF4F7F', amber:'F2C14E', green:'DDEFE3', grey:'6B7B80', line:'D3D9D5', white:'FFFFFF'};
  let LOGO = null;

  const moisLib = m => { const t = new Date(m + '-01T12:00:00').toLocaleDateString('fr-FR', {month:'long', year:'numeric'}); return t.charAt(0).toUpperCase() + t.slice(1); };
  const p1 = (a, b) => b ? +(a / b * 100).toFixed(1) : null;
  const fp = v => v == null ? '–' : String(v).replace('.', ',') + ' %';
  const fn = v => String(v).replace('.', ',');
  const dateJour = () => new Date().toLocaleDateString('fr-FR', {day:'2-digit', month:'long', year:'numeric'});

  /* ---------- Données du rapport (communes aux deux formats) ---------- */
  function donnees(m) {
    const T = SEUILS, ms = [...new Set(DATA.saisies.map(r => r.mois))].sort(), pm = ms[ms.indexOf(m) - 1];
    const sel = DATA.saisies.filter(r => r.mois === m), s = somme(sel);
    const s0 = pm ? somme(DATA.saisies.filter(r => r.mois === pm)) : null;
    const pml = pm ? moisLib(pm).toLowerCase() : '';
    const ev = (a, b, inv, neu) => { if (!s0 || a == null || b == null) return null; const d = Math.round((a - b) * 10) / 10; if (d === 0) return {t:'= ' + pml, good:true, neu}; return {t:(d > 0 ? '▲ ' : '▼ ') + fn(Math.abs(d)) + ' vs ' + pml, good:(d > 0) !== !!inv, neu}; };

    // complétude
    const att = Z.flatMap(z => fosas(z).map(f => ({...f, zone:z}))), fait = new Set(sel.map(r => r.zone + '|' + r.fosa)), cm = {};
    att.forEach(f => { const k = f.zone + ' · ' + (f.commune || '—'); (cm[k] = cm[k] || []).push(f); });
    const compl = Object.entries(cm).sort().map(([k, v]) => { const mq = v.filter(f => !fait.has(f.zone + '|' + f.fosa)); return {commune:k, fait:v.length - mq.length, att:v.length, pct:Math.round((v.length - mq.length) / v.length * 100), manq:mq.map(f => f.fosa + ' (' + f.type + ')')}; });
    const nfait = att.filter(f => fait.has(f.zone + '|' + f.fosa)).length;
    const comp = {pct:att.length ? Math.round(nfait / att.length * 100) : null, fait:nfait, att:att.length};

    // indicateurs
    const ind = (lib, col) => { const v = p1(s[col], s.tot), v0 = s0 ? p1(s0[col], s0.tot) : null; return {lib, val:fp(v), n:v, bad:v != null && v < T[col], cible:'cible ≥ ' + T[col] + ' %', evo:ev(v, v0)}; };
    const tx = p1(s.decedes, s.tot), tx0 = s0 ? p1(s0.decedes, s0.tot) : null;
    const kpis = [
      {lib:'Références reçues', val:String(s.tot), evo:ev(s.tot, s0 && s0.tot, false, true)},
      {lib:'Complétude de la saisie', val:fp(comp.pct), bad:comp.pct != null && comp.pct < 100, cible:comp.fait + ' / ' + comp.att + ' centres'},
      ind('Avec fiche de référence', 'avec_fiche'),
      {lib:'Par ambulance', val:fp(p1(s.ambulance, s.tot))},
      ind('Diagnostic correct', 'diag_correct'),
      ind('Justifiées', 'justifiee'),
      ind('Adéquates', 'adequate'),
      ind('Opportunes', 'opportune'),
      {lib:'Décès', val:String(s.decedes), bad:s.decedes > 0},
      {lib:'Taux de décès', val:fp(tx), bad:tx != null && tx > T.deces_max, cible:'cible ≤ ' + T.deces_max + ' %', evo:ev(tx, tx0, true)}
    ];
    const alertes = kpis.filter(k => k.bad && k.cible && k.lib !== 'Complétude de la saisie').map(k => k.lib + ' : ' + k.val + ' (' + k.cible + ')');
    if (s.decedes > 0) alertes.push(s.decedes + ' décès enregistré(s) ce mois');
    if (comp.pct != null && comp.pct < 100) alertes.push((comp.att - comp.fait) + ' centre(s) sans saisie sur ' + comp.att);

    // regroupements
    const grp = f => { const g = {}; sel.forEach(r => { const k = f(r); (g[k] = g[k] || []).push(r); }); return Object.entries(g).sort().map(([k, v]) => { const x = somme(v); return {k, tot:x.tot, dec:x.decedes, taux:p1(x.decedes, x.tot)}; }); };
    const parZone = grp(r => r.zone), parCommune = grp(r => r.zone + ' · ' + (meta(r.zone, r.fosa).commune || '—')), parType = grp(r => meta(r.zone, r.fosa).type || 'Non précisé');
    const serie = ms.map(x => { const a = somme(DATA.saisies.filter(r => r.mois === x)); return {m:x, tot:a.tot, taux:p1(a.decedes, a.tot)}; });

    // tableau détaillé (canevas)
    const zones = Z.map(z => {
      const du = sel.filter(r => r.zone === z), fl = fosas(z);
      du.forEach(r => { if (!fl.some(f => f.fosa === r.fosa)) fl.push({commune:'Autres', fosa:r.fosa, type:''}); });
      const communes = [...new Set(fl.map(f => f.commune))].map(c => {
        const lignes = fl.filter(f => f.commune === c).map(f => ({nom:f.fosa + (f.type ? ' (' + f.type + ')' : ''), r:du.find(x => x.fosa === f.fosa) || null}));
        return {nom:c || '—', lignes, sub:somme(lignes.map(l => l.r).filter(Boolean))};
      });
      return {zone:z, communes, sub:somme(du)};
    });

    // texte de synthèse
    let texte;
    if (!s.tot) texte = 'Aucune référence n’a été saisie pour ' + moisLib(m).toLowerCase() + '.';
    else texte = 'Au cours du mois de ' + moisLib(m).toLowerCase() + ', l’Hôpital de Zone a reçu ' + s.tot + ' référence(s)' + (parZone.length ? ' (' + parZone.map(z => z.k + ' : ' + z.tot).join(' ; ') + ')' : '') + '. '
      + fp(p1(s.avec_fiche, s.tot)) + ' étaient accompagnées d’une fiche de référence et ' + fp(p1(s.ambulance, s.tot)) + ' sont arrivées par ambulance. '
      + 'On dénombre ' + s.decedes + ' décès, soit un taux de décès de ' + fp(tx) + '. '
      + (comp.pct != null ? 'La saisie est complète à ' + comp.pct + ' % (' + comp.fait + ' centre(s) sur ' + comp.att + ').' : '');
    return {m, s, s0, kpis, alertes, parZone, parCommune, parType, serie, compl, comp, zones, texte, T, tx};
  }

  /* ---------- Word ---------- */
  function construireDocx(m, logo) {
    const D = docx, d = donnees(m);
    const {Document, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, ShadingType, BorderStyle, ImageRun, Footer, PageNumber, PageOrientation, VerticalAlign, TabStopType, TableLayoutType} = D;
    const FONT = 'Calibri', CTR = AlignmentType.CENTER;
    const bd = (c, sz) => ({style:BorderStyle.SINGLE, size:sz || 4, color:c});
    const borders = (c, sz) => ({top:bd(c, sz), bottom:bd(c, sz), left:bd(c, sz), right:bd(c, sz)});
    const none = {style:BorderStyle.NONE, size:0, color:'FFFFFF'};
    const run = (t, o = {}) => new TextRun({text:String(t), font:FONT, size:o.size || 21, bold:o.bold, italics:o.italics, color:o.color || CL.ink});
    const par = (t, o = {}) => new Paragraph({children:Array.isArray(t) ? t : [run(t, o)], alignment:o.align, spacing:{before:o.before || 0, after:o.after == null ? 80 : o.after, line:o.line}, keepNext:o.keepNext, bullet:o.bullet, border:o.border});
    const h1 = (t, nb) => new Paragraph({children:[run(t, {size:28, bold:true, color:CL.teal})], spacing:{before:nb ? 0 : 300, after:140}, keepNext:true, pageBreakBefore:!!nb, border:{bottom:{style:BorderStyle.SINGLE, size:10, color:CL.teal, space:3}}});
    const cell = (t, o = {}) => new TableCell({
      children:(o.paras || [par(t, {size:o.size, bold:o.bold, color:o.color, italics:o.italics, align:o.align || CTR, after:0})]),
      width:{size:o.w, type:WidthType.DXA}, columnSpan:o.span, rowSpan:o.rowSpan, verticalAlign:VerticalAlign.CENTER,
      shading:o.fill ? {type:ShadingType.CLEAR, fill:o.fill, color:'auto'} : undefined,
      borders:o.borders || borders(o.bc || CL.line), margins:{top:o.mt == null ? 50 : o.mt, bottom:o.mt == null ? 50 : o.mt, left:80, right:80}});
    const table = (W, rows) => new Table({width:{size:W.reduce((a, b) => a + b, 0), type:WidthType.DXA}, columnWidths:W, rows, layout:TableLayoutType.FIXED});
    const row = (cells, o = {}) => new TableRow({children:cells, tableHeader:o.header, cantSplit:true});
    const foot = (w) => new Footer({children:[new Paragraph({tabStops:[{type:TabStopType.RIGHT, position:w}], border:{top:{style:BorderStyle.SINGLE, size:4, color:CL.line, space:4}},
      children:[run('HZ DAA · Références reçues · ' + moisLib(m), {size:16, color:CL.grey}), run('\tPage ', {size:16, color:CL.grey}), new TextRun({children:[PageNumber.CURRENT], font:FONT, size:16, color:CL.grey}), run(' / ', {size:16, color:CL.grey}), new TextRun({children:[PageNumber.TOTAL_PAGES], font:FONT, size:16, color:CL.grey})]})]});

    /* Page 1 : portrait */
    const WP = 9906, kids = [];
    // bandeau titre
    kids.push(table([7500, 2406], [row([
      cell('', {w:7500, fill:CL.teal, borders:borders(CL.teal), mt:200, paras:[
        par('Point des références reçues', {size:44, bold:true, color:CL.white, after:40}),
        par('Pédiatrie / Néonatologie', {size:28, color:'BFE3E6', after:80}),
        par('Hôpital de Zone Djidja-Abomey-Agbangnizoun', {size:20, color:CL.white, after:0})]}),
      cell('', {w:2406, fill:CL.white, borders:borders(CL.line), paras:[new Paragraph({alignment:CTR, spacing:{before:60, after:60}, children:[new ImageRun({data:logo.bytes, type:'png', transformation:{width:105, height:105}})]})]})
    ])]));
    kids.push(par([run(moisLib(m), {size:34, bold:true, color:CL.teal}), run('   Édité le ' + dateJour(), {size:18, color:CL.grey})], {before:200, after:60}));

    kids.push(h1('Faits marquants'));
    kids.push(par(d.texte, {size:22, line:312, after:100, align:AlignmentType.JUSTIFIED}));

    kids.push(h1('Indicateurs clés'));
    const KW = 1981, krow = (arr) => row(arr.map(k => {
      const col = k.bad ? CL.red : CL.teal;
      const paras = [par(k.lib, {size:16, color:CL.grey, align:CTR, after:20}), par(k.val, {size:38, bold:true, color:col, align:CTR, after:20})];
      if (k.cible) paras.push(par(k.cible, {size:14, color:CL.grey, align:CTR, after:0}));
      if (k.evo) paras.push(par(k.evo.t, {size:14, bold:true, color:k.evo.neu ? CL.grey : (k.evo.good ? CL.teal : CL.red), align:CTR, after:0}));
      return cell('', {w:KW, paras, fill:k.bad ? CL.redBg : CL.pale, mt:90,
        borders:{top:bd(col, 24), left:bd('FFFFFF', 18), right:bd('FFFFFF', 18), bottom:bd('FFFFFF', 18)}});
    }));
    kids.push(table([KW, KW, KW, KW, KW], [krow(d.kpis.slice(0, 5)), krow(d.kpis.slice(5, 10))]));

    kids.push(h1('Points d’attention'));
    if (d.alertes.length) d.alertes.forEach(a => kids.push(par(a, {bullet:{level:0}, size:21, after:40})));
    else kids.push(par('Aucun indicateur hors cible ce mois-ci.', {size:21}));

    kids.push(h1('Répartition par commune et par type de centre', true));
    const hdr = (lab, W) => row([lab, 'Références', 'Décès', 'Taux de décès'].map((t, i) => cell(t, {w:W[i], fill:CL.teal, color:CL.white, bold:true, size:19, align:i ? CTR : AlignmentType.LEFT})), {header:true});
    const grow = (x, W, fill) => row([cell(x.k, {w:W[0], size:19, align:AlignmentType.LEFT, fill}), cell(String(x.tot), {w:W[1], size:19, fill}), cell(String(x.dec), {w:W[2], size:19, fill}),
      cell(fp(x.taux), {w:W[3], size:19, fill, bold:x.taux != null && x.taux > d.T.deces_max, color:x.taux != null && x.taux > d.T.deces_max ? CL.red : CL.ink})]);
    const GW = [4900, 1700, 1600, 1706];
    if (d.parCommune.length) {
      kids.push(table(GW, [hdr('Zone · commune', GW)].concat(d.parZone.map(x => grow(x, GW, CL.sand)), d.parCommune.map(x => grow(x, GW)))));
      kids.push(par('', {after:120}));
      kids.push(table(GW, [hdr('Type de centre', GW)].concat(d.parType.map(x => grow(x, GW)))));
    } else kids.push(par('Aucune donnée pour ce mois.', {size:21}));

    kids.push(h1('Complétude de la saisie'));
    const CW = [2700, 1300, 1400, 4506];
    kids.push(table(CW, [row(['Zone · commune', 'Saisies', 'Complétude', 'Centres sans saisie'].map((t, i) => cell(t, {w:CW[i], fill:CL.teal, color:CL.white, bold:true, size:19, align:i === 3 || i === 0 ? AlignmentType.LEFT : CTR})), {header:true})]
      .concat(d.compl.map(c => row([cell(c.commune, {w:CW[0], size:19, align:AlignmentType.LEFT}), cell(c.fait + ' / ' + c.att, {w:CW[1], size:19}), cell(c.pct + ' %', {w:CW[2], size:19, bold:true, fill:c.pct === 100 ? CL.green : 'FFF1C9'}),
        cell(c.manq.length ? c.manq.join(', ') : 'Complet', {w:CW[3], size:18, align:AlignmentType.LEFT, color:c.manq.length ? CL.ink : CL.grey})])))));

    /* Page 2 : tableau détaillé, paysage */
    const W = [2500, ...Array(5).fill(620), 700, ...Array(10).fill(620), 800, 1300, 900], WT = W.reduce((a, b) => a + b, 0);
    const cols = ['avec_fiche', 'sans_fiche', 'ambulance', 'moto', 'autre', 'alerte', 'diag_correct', 'justifiee', 'adequate', 'opportune', 'gueris', 'evacue', 'scam', 'evade', 'decedes'];
    const hc = (t, o) => cell(t, Object.assign({fill:CL.teal, color:CL.white, bold:true, size:14, bc:CL.teal}, o));
    const head1 = row([hc('FOSA', {w:W[0], rowSpan:2, align:AlignmentType.LEFT}), hc('Références', {w:3100, span:5}), hc('Total', {w:700, rowSpan:2}), hc('Qualité des références', {w:3100, span:5}), hc('Évolution du cas', {w:3100, span:5}), hc('Taux de décès', {w:800, rowSpan:2}), hc('Cause(s) de décès', {w:1300, rowSpan:2}), hc('Délai / admission', {w:900, rowSpan:2})], {header:true});
    const COURT = {avec_fiche:'Avec fiche', sans_fiche:'Sans fiche', ambulance:'Ambul.', moto:'Moto', autre:'Autre', alerte:'Alerte', diag_correct:'Diag. correct', justifiee:'Justif.', adequate:'Adéq.', opportune:'Opport.', gueris:'Guéris', evacue:'Évac.', scam:'SCAM', evade:'Évadés', decedes:'Décès'};
    const head2 = row(cols.map(c => hc(COURT[c], {w:620, fill:CL.mid, size:13})), {header:true});
    const ligne = (label, r, st) => {
      const sum = r && r.tot != null, fill = {fosa:undefined, com:'F1F4F1', zone:CL.sand, gen:CL.teal}[st], col = st === 'gen' ? CL.white : CL.ink, b = st !== 'fosa';
      const v = c => r && r[c] !== '' && r[c] != null ? String(r[c]) : '';
      const t = r ? (sum ? r.tot : tot(r)) : 0, tauxv = r && t ? p1(num(r.decedes), t) : null, hi = tauxv != null && tauxv > d.T.deces_max;
      const c = (x, i, o) => cell(x, Object.assign({w:W[i], size:14, fill, color:col, bold:b, italics:st === 'com', mt:22}, o));
      return row([c(label, 0, {align:AlignmentType.LEFT, bold:b, italics:st === 'com', size:st === 'fosa' ? 14 : 15}),
        ...cols.slice(0, 5).map((k, i) => c(v(k), 1 + i, {bold:false})), c(r ? String(t) : '', 6, {bold:true}),
        ...cols.slice(5).map((k, i) => c(v(k), 7 + i, {bold:false})), c(tauxv != null ? fp(tauxv) : '', 17, {bold:hi || b, color:hi && st !== 'gen' ? CL.red : col}),
        c(r && r.cause_deces ? r.cause_deces : '', 18, {align:AlignmentType.LEFT, size:12, bold:false}), c(r && r.delai_deces ? r.delai_deces : '', 19, {size:12, bold:false})]);
    };
    const rows = [head1, head2], all = [];
    d.zones.forEach(z => {
      rows.push(row([cell('ZONE SANITAIRE ' + z.zone, {w:WT, span:W.length, fill:CL.mid, color:CL.white, bold:true, size:15, align:AlignmentType.LEFT, bc:CL.mid})]));
      z.communes.forEach(c => { c.lignes.forEach(l => rows.push(ligne(l.nom, l.r, 'fosa'))); rows.push(ligne('Total commune ' + c.nom, c.sub, 'com')); });
      rows.push(ligne('Sous-total ' + z.zone, z.sub, 'zone'));
    });
    rows.push(ligne('TOTAL DES RÉFÉRENCES', d.s, 'gen'));

    const LS = {page:{size:{width:11906, height:16838, orientation:PageOrientation.LANDSCAPE}, margin:{top:700, bottom:700, left:600, right:600}}};
    return new Document({
      creator:'HZ DAA', title:'Point des références reçues — ' + moisLib(m),
      styles:{default:{document:{run:{font:FONT, size:21}}}},
      sections:[
        {properties:{page:{size:{width:11906, height:16838}, margin:{top:900, bottom:900, left:1000, right:1000}}}, footers:{default:foot(WP)}, children:kids},
        {properties:LS, footers:{default:foot(15638)}, children:[
          new Paragraph({children:[run('Tableau détaillé des références reçues', {size:30, bold:true, color:CL.teal}), run('   ' + moisLib(m), {size:22, color:CL.grey})], spacing:{after:140}, keepNext:true}),
          table(W, rows),
          par('Total = avec fiche + sans fiche. Taux de décès = décédés ÷ total des références. Cellules vides : aucune saisie pour ce centre.', {size:15, color:CL.grey, before:100, after:0})]}
      ]});
  }

  /* ---------- PowerPoint ---------- */
  function construirePptx(m, logo) {
    const d = donnees(m), pptx = new PptxGenJS(), F = 'Calibri';
    pptx.layout = 'LAYOUT_WIDE'; pptx.title = 'Point des références reçues — ' + moisLib(m); pptx.company = 'HZ DAA';
    pptx.defineSlideMaster({title:'MAIN', background:{color:'FFFFFF'}, margin:[0.5, 0.6, 0.6, 0.6], slideNumber:{x:12.3, y:7.05, w:0.5, h:0.3, fontSize:10, color:CL.grey, fontFace:F},
      objects:[{rect:{x:0, y:0, w:13.33, h:0.14, fill:{color:CL.teal}}}, {text:{text:'HZ DAA · Références reçues', options:{x:0.6, y:7.02, w:6, h:0.32, fontSize:10, color:CL.grey, fontFace:F, margin:0}}}]});
    const slide = (titre) => {
      const s = pptx.addSlide({masterName:'MAIN'});
      s.addText(titre, {x:0.6, y:0.4, w:9.5, h:0.7, fontSize:30, bold:true, color:CL.teal, fontFace:F, margin:0, valign:'middle', isTextBox:true});
      s.addShape(pptx.ShapeType.rect, {x:0.6, y:1.12, w:0.9, h:0.07, fill:{color:CL.pink}, line:{color:CL.pink, width:0}});
      s.addText(moisLib(m), {x:9.6, y:0.45, w:3.1, h:0.5, fontSize:16, color:CL.grey, fontFace:F, align:'right', margin:0, valign:'middle', isTextBox:true});
      return s;
    };
    const card = (s, x, y, w, h, fill) => s.addShape(pptx.ShapeType.rect, {x, y, w, h, fill:{color:fill || CL.pale}, line:{color:fill || CL.pale, width:0}});
    const hcell = (t, al) => ({text:t, options:{bold:true, color:CL.white, fill:{color:CL.teal}, align:al || 'center', fontFace:F, fontSize:13, valign:'middle'}});
    const tcell = (t, o = {}) => ({text:String(t), options:Object.assign({fontFace:F, fontSize:13, color:CL.ink, align:'center', valign:'middle'}, o)});
    const tbOpt = (x, y, w, colW) => ({x, y, w, colW, border:{type:'solid', color:CL.line, pt:0.75}, autoPage:true, autoPageRepeatHeader:true, autoPageHeaderRows:1, autoPageSlideStartY:1.5, newSlideStartY:1.5, margin:[0.04, 0.08, 0.04, 0.08]});

    /* 1. Couverture */
    let s = pptx.addSlide(); s.background = {color:CL.teal};
    s.addShape(pptx.ShapeType.rect, {x:0, y:0, w:0.35, h:7.5, fill:{color:CL.pink}, line:{color:CL.pink, width:0}});
    s.addText('HÔPITAL DE ZONE DJIDJA-ABOMEY-AGBANGNIZOUN', {x:1.0, y:1.5, w:7.4, h:0.4, fontSize:14, bold:true, color:'BFE3E6', fontFace:F, charSpacing:2, margin:0, isTextBox:true});
    s.addText('Point des références reçues', {x:1.0, y:2.05, w:7.6, h:1.1, fontSize:44, bold:true, color:CL.white, fontFace:F, margin:0, valign:'top', isTextBox:true});
    s.addText('Pédiatrie / Néonatologie', {x:1.0, y:3.3, w:7.4, h:0.6, fontSize:26, color:CL.white, fontFace:F, margin:0, isTextBox:true});
    s.addShape(pptx.ShapeType.roundRect, {x:1.0, y:4.6, w:3.6, h:0.7, rectRadius:0.35, fill:{color:CL.pink}, line:{color:CL.pink, width:0}});
    s.addText(moisLib(m), {x:1.0, y:4.6, w:3.6, h:0.7, fontSize:22, bold:true, color:CL.white, fontFace:F, align:'center', valign:'middle', margin:0, isTextBox:true});
    s.addText('Édité le ' + dateJour(), {x:1.0, y:6.5, w:6, h:0.35, fontSize:12, color:'BFE3E6', fontFace:F, margin:0, isTextBox:true});
    s.addShape(pptx.ShapeType.roundRect, {x:9.0, y:1.9, w:3.5, h:3.5, rectRadius:0.25, fill:{color:CL.white}, line:{color:CL.white, width:0}});
    s.addImage({data:'image/png;base64,' + logo.b64, x:9.15, y:2.05, w:3.2, h:3.2});

    /* 2. Faits marquants */
    s = slide('Faits marquants');
    s.addText(d.texte, {x:0.6, y:1.5, w:7.3, h:5.2, fontSize:21, color:CL.ink, fontFace:F, valign:'top', margin:0, lineSpacingMultiple:1.25, isTextBox:true});
    card(s, 8.3, 1.5, 4.43, 5.2, CL.sand);
    s.addText('Points d’attention', {x:8.55, y:1.65, w:4, h:0.5, fontSize:18, bold:true, color:CL.teal, fontFace:F, margin:0, isTextBox:true});
    if (d.alertes.length) s.addText(d.alertes.map((a, i) => ({text:a, options:{bullet:true, breakLine:i < d.alertes.length - 1, paraSpaceAfter:8}})), {x:8.55, y:2.25, w:3.95, h:4.3, fontSize:15, color:CL.ink, fontFace:F, valign:'top', margin:0, isTextBox:true});
    else s.addText('Aucun indicateur hors cible ce mois-ci.', {x:8.55, y:2.25, w:3.95, h:1, fontSize:14, color:CL.ink, fontFace:F, valign:'top', margin:0, isTextBox:true});

    /* 3. Indicateurs clés */
    s = slide('Indicateurs clés');
    d.kpis.forEach((k, i) => {
      const x = 0.6 + (i % 5) * 2.47, y = 1.5 + Math.floor(i / 5) * 2.7, col = k.bad ? CL.red : CL.teal;
      card(s, x, y, 2.25, 2.45, k.bad ? CL.redBg : CL.pale);
      s.addShape(pptx.ShapeType.rect, {x, y, w:2.25, h:0.09, fill:{color:col}, line:{color:col, width:0}});
      s.addText(k.lib, {x:x + 0.1, y:y + 0.2, w:2.05, h:0.55, fontSize:13, color:CL.grey, fontFace:F, align:'center', valign:'middle', margin:0, isTextBox:true});
      s.addText(k.val, {x:x + 0.05, y:y + 0.8, w:2.15, h:0.75, fontSize:32, bold:true, color:col, fontFace:F, align:'center', valign:'middle', margin:0, isTextBox:true});
      if (k.cible) s.addText(k.cible, {x:x + 0.1, y:y + 1.6, w:2.05, h:0.3, fontSize:11, color:CL.grey, fontFace:F, align:'center', margin:0, isTextBox:true});
      if (k.evo) s.addText(k.evo.t, {x:x + 0.1, y:y + 1.95, w:2.05, h:0.3, fontSize:11, bold:true, color:k.evo.neu ? CL.grey : (k.evo.good ? CL.teal : CL.red), fontFace:F, align:'center', margin:0, isTextBox:true});
    });

    /* 4. Évolution mensuelle */
    s = slide('Évolution mensuelle');
    const lab = d.serie.map(x => moisLib(x.m).replace(/^(\S{3})\S*/, '$1.'));
    s.addText('Références reçues', {x:0.6, y:1.45, w:6, h:0.4, fontSize:16, bold:true, color:CL.ink, fontFace:F, margin:0, isTextBox:true});
    s.addChart(pptx.charts.BAR, [{name:'Références', labels:lab, values:d.serie.map(x => x.tot)}], {x:0.6, y:1.9, w:6.0, h:4.8, barDir:'col', chartColors:[CL.teal], barGapWidthPct:60, showValue:true, dataLabelPosition:'outEnd', dataLabelFontSize:12, dataLabelColor:CL.ink,
      catAxisLabelFontSize:12, valAxisLabelFontSize:11, catAxisLabelColor:CL.grey, valAxisLabelColor:CL.grey, valGridLine:{color:'E3E8E4', size:0.5}, catGridLine:{style:'none'}, showLegend:false, valAxisMinVal:0});
    s.addText('Taux de décès (%)', {x:7.0, y:1.45, w:5.7, h:0.4, fontSize:16, bold:true, color:CL.ink, fontFace:F, margin:0, isTextBox:true});
    s.addChart(pptx.charts.LINE, [{name:'Taux de décès (%)', labels:lab, values:d.serie.map(x => x.taux == null ? 0 : x.taux)}], {x:7.0, y:1.9, w:5.7, h:4.8, chartColors:[CL.red], lineSize:3, lineDataSymbolSize:9, showValue:true, dataLabelPosition:'t', dataLabelFontSize:12, dataLabelColor:CL.ink, dataLabelFormatCode:'0.0',
      catAxisLabelFontSize:12, valAxisLabelFontSize:11, catAxisLabelColor:CL.grey, valAxisLabelColor:CL.grey, valGridLine:{color:'E3E8E4', size:0.5}, catGridLine:{style:'none'}, showLegend:false, valAxisMinVal:0});

    /* 5. Qualité des références */
    s = slide('Qualité des références');
    const q = d.kpis.filter(k => ['Avec fiche de référence', 'Diagnostic correct', 'Justifiées', 'Adéquates', 'Opportunes'].includes(k.lib));
    s.addChart(pptx.charts.BAR, [{name:'% des références', labels:q.map(k => k.lib), values:q.map(k => k.n == null ? 0 : k.n)}], {x:0.6, y:1.5, w:7.6, h:5.2, barDir:'bar', chartColors:[CL.teal], barGapWidthPct:45, showValue:true, dataLabelPosition:'outEnd', dataLabelFontSize:13, dataLabelColor:CL.ink, dataLabelFormatCode:'0.#"%"',
      catAxisLabelFontSize:13, valAxisLabelFontSize:11, catAxisLabelColor:CL.ink, valAxisLabelColor:CL.grey, valAxisMinVal:0, valAxisMaxVal:100, catAxisOrientation:'maxMin', valGridLine:{color:'E3E8E4', size:0.5}, catGridLine:{style:'none'}, showLegend:false});
    card(s, 8.6, 1.5, 4.13, 5.2, CL.sand);
    s.addText('Lecture par rapport aux cibles', {x:8.85, y:1.65, w:3.7, h:0.5, fontSize:16, bold:true, color:CL.teal, fontFace:F, margin:0, isTextBox:true});
    q.forEach((k, i) => {
      const y = 2.3 + i * 0.85;
      s.addShape(pptx.ShapeType.ellipse, {x:8.85, y:y + 0.12, w:0.22, h:0.22, fill:{color:k.bad ? CL.red : CL.teal}, line:{color:k.bad ? CL.red : CL.teal, width:0}});
      s.addText([{text:k.lib, options:{bold:true, breakLine:true}}, {text:k.val + '  ·  ' + k.cible, options:{color:k.bad ? CL.red : CL.grey}}], {x:9.2, y, w:3.4, h:0.7, fontSize:13, color:CL.ink, fontFace:F, margin:0, valign:'top', isTextBox:true});
    });

    /* 6. Évolution des cas */
    s = slide('Évolution des cas');
    const ec = [['Guéris', d.s.gueris, CL.teal], ['Évacués', d.s.evacue, CL.blue], ['SCAM', d.s.scam, CL.amber], ['Évadés', d.s.evade, CL.grey], ['Décédés', d.s.decedes, CL.red]];
    if (ec.some(x => x[1] > 0)) s.addChart(pptx.charts.DOUGHNUT, [{name:'Évolution', labels:ec.map(x => x[0]), values:ec.map(x => x[1])}], {x:0.6, y:1.5, w:7.4, h:5.2, holeSize:58, chartColors:ec.map(x => x[2]), showPercent:true, showValue:false, showLegend:true, legendPos:'r', legendFontSize:14, legendColor:CL.ink, dataLabelColor:CL.white, dataLabelFontSize:13, dataLabelFontBold:true});
    else s.addText('Aucune évolution saisie pour ce mois.', {x:0.6, y:3.2, w:7.4, h:0.6, fontSize:18, color:CL.grey, fontFace:F, align:'center', margin:0, isTextBox:true});
    ec.forEach((x, i) => {
      const y = 1.5 + i * 1.05;
      card(s, 8.6, y, 4.13, 0.9, CL.pale);
      s.addShape(pptx.ShapeType.rect, {x:8.6, y, w:0.12, h:0.9, fill:{color:x[2]}, line:{color:x[2], width:0}});
      s.addText(x[0], {x:8.95, y, w:2.3, h:0.9, fontSize:16, color:CL.ink, fontFace:F, valign:'middle', margin:0, isTextBox:true});
      s.addText(String(x[1]), {x:11.2, y, w:1.35, h:0.9, fontSize:28, bold:true, color:x[2] === CL.amber || x[2] === CL.grey ? CL.ink : x[2], fontFace:F, align:'right', valign:'middle', margin:0, isTextBox:true});
    });

    /* 7. Par commune et par type */
    s = slide('Par commune et par type de centre');
    const rowsC = [[hcell('Zone · commune', 'left'), hcell('Références'), hcell('Décès'), hcell('Taux de décès')]];
    d.parZone.forEach(x => rowsC.push([tcell(x.k, {bold:true, align:'left', fill:{color:CL.sand}}), tcell(x.tot, {bold:true, fill:{color:CL.sand}}), tcell(x.dec, {bold:true, fill:{color:CL.sand}}), tcell(fp(x.taux), {bold:true, fill:{color:CL.sand}})]));
    d.parCommune.forEach(x => { const hi = x.taux != null && x.taux > d.T.deces_max; rowsC.push([tcell(x.k, {align:'left'}), tcell(x.tot), tcell(x.dec), tcell(fp(x.taux), {bold:hi, color:hi ? CL.red : CL.ink})]); });
    if (d.parCommune.length) s.addTable(rowsC, tbOpt(0.6, 1.5, 7.4, [3.6, 1.3, 1.1, 1.4]));
    else s.addText('Aucune donnée pour ce mois.', {x:0.6, y:1.6, w:7, h:0.5, fontSize:16, color:CL.grey, fontFace:F, margin:0, isTextBox:true});
    s.addText('Public / Privé', {x:8.6, y:1.45, w:4.1, h:0.4, fontSize:16, bold:true, color:CL.ink, fontFace:F, margin:0, isTextBox:true});
    if (d.parType.some(x => x.tot > 0)) s.addChart(pptx.charts.DOUGHNUT, [{name:'Références', labels:d.parType.map(x => x.k), values:d.parType.map(x => x.tot)}], {x:8.6, y:1.9, w:4.1, h:3.6, holeSize:55, chartColors:[CL.teal, CL.pink, CL.blue, CL.grey], showValue:true, showPercent:false, showLegend:true, legendPos:'b', legendFontSize:13, legendColor:CL.ink, dataLabelColor:CL.white, dataLabelFontSize:13, dataLabelFontBold:true});

    /* 8. Complétude */
    s = slide('Complétude de la saisie');
    const rowsK = [[hcell('Zone · commune', 'left'), hcell('Saisies'), hcell('Complétude'), hcell('Centres sans saisie', 'left')]];
    d.compl.forEach(c => { const mq = c.manq.length > 5 ? c.manq.slice(0, 5).join(', ') + ' … et ' + (c.manq.length - 5) + ' autre(s)' : c.manq.join(', '); rowsK.push([tcell(c.commune, {align:'left'}), tcell(c.fait + ' / ' + c.att), tcell(c.pct + ' %', {bold:true, fill:{color:c.pct === 100 ? CL.green : 'FFF1C9'}}), tcell(mq || 'Complet', {align:'left', fontSize:12, color:mq ? CL.ink : CL.grey})]); });
    if (d.compl.length) s.addTable(rowsK, tbOpt(0.6, 1.5, 12.1, [3.4, 1.4, 1.6, 5.7]));
    else s.addText('Aucune formation sanitaire enregistrée.', {x:0.6, y:1.6, w:7, h:0.5, fontSize:16, color:CL.grey, fontFace:F, margin:0, isTextBox:true});
    return pptx;
  }

  /* ---------- Téléchargement ---------- */
  async function chargerLogo() {
    if (LOGO) return LOGO;
    const buf = new Uint8Array(await (await fetch('logo.png')).arrayBuffer());
    let bin = ''; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
    return LOGO = {bytes:buf, b64:btoa(bin)};
  }
  function telecharger(blob, nom) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nom; document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }
  async function exportWord() {
    const m = $('rmois').value; if (!m) return msg('Aucune donnée à exporter');
    if (typeof docx === 'undefined') return msg('Bibliothèque Word non chargée : vérifiez la connexion');
    msg('Préparation du document Word…');
    try { telecharger(await docx.Packer.toBlob(construireDocx(m, await chargerLogo())), 'Rapport_references_HZ_DAA_' + m + '.docx'); }
    catch (e) { console.error(e); msg('Erreur lors de la génération du fichier Word'); }
  }
  async function exportPpt() {
    const m = $('rmois').value; if (!m) return msg('Aucune donnée à exporter');
    if (typeof PptxGenJS === 'undefined') return msg('Bibliothèque PowerPoint non chargée : vérifiez la connexion');
    msg('Préparation de la présentation…');
    try { await construirePptx(m, await chargerLogo()).writeFile({fileName:'Presentation_references_HZ_DAA_' + m + '.pptx'}); }
    catch (e) { console.error(e); msg('Erreur lors de la génération du fichier PowerPoint'); }
  }
  Object.assign(window, {exportWord, exportPpt, construireDocx, construirePptx});
})();
