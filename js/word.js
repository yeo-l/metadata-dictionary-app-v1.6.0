/* ============================================================================
 * Export Word (.docx) – gabarit rapport HISPCI
 * ----------------------------------------------------------------------------
 * Réplique la structure du modèle « dictionnaire indicateurs HISPCI » :
 *   1. Page de garde bordeaux (logo, HISPCI, titre, bandeau métadonnées)
 *   2. En-tête (logo + HISPCI + ligne bordeaux) / pied de page (n° de page)
 *   3. Table des matières (champ Word — Ctrl+A puis F9 pour générer)
 *   4. Introduction et portée
 *   5. Table de synthèse
 *   6. Fiches détaillées (une par métadonnée)
 *
 * API :  WordExport.download({
 *          menuLabel, fileName, instanceLabel, version, user, scopeLabel,
 *          synthesisHeader: [..], synthesisRows: [[..]],
 *          fiches: [{ title, fields: [{label, value, bold?}] }],
 *          legend: [..]  // optionnel (indicateurs)
 *        })
 * ========================================================================== */

'use strict';

window.WordExport = (() => {
  const D = window.docx;

  // Charte HISPCI (hex sans #)
  const BORDEAUX = '8B1A4A';
  const ROSE = 'C0395A';
  const NOIR = '2D2D2D';
  const FOND = 'F9F3F5';
  const BORDEAUX_FONCE = '3D0A1A';
  const ROSE_PALE = 'E8C0CE';
  const BLANC = 'FFFFFF';
  const FONT = 'Arial';

  const A4 = { width: 11906, height: 16838 };

  let logoBuf = null;
  async function getLogo() {
    if (logoBuf) return logoBuf;
    try {
      const r = await fetch('logo-hispci.png');
      logoBuf = await r.arrayBuffer();
    } catch (e) { logoBuf = null; }
    return logoBuf;
  }

  const run = (text, opts = {}) => new D.TextRun(Object.assign({
    text: String(text == null ? '' : text), font: FONT, size: 22, color: NOIR,
  }, opts));

  const para = (children, opts = {}) => new D.Paragraph(Object.assign({ children }, opts));

  /* ---------------- Styles (titres bordeaux/rose) ---------------- */
  const styles = {
    default: { document: { run: { font: FONT, size: 22, color: NOIR } } },
    paragraphStyles: [
      {
        id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 32, bold: true, font: FONT, color: BORDEAUX },
        paragraph: {
          spacing: { before: 360, after: 180 }, outlineLevel: 0,
          border: { bottom: { style: D.BorderStyle.SINGLE, size: 6, color: BORDEAUX, space: 4 } },
        },
      },
      {
        id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 26, bold: true, font: FONT, color: ROSE },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 },
      },
    ],
  };

  /* ---------------- Page de garde ---------------- */
  function coverChildren(o, logo) {
    const shade = fill => ({ fill, type: D.ShadingType.CLEAR });
    const line = (text, size, color, extra = {}, fill = BORDEAUX) => para(
      [run(text, Object.assign({ size, color }, extra))],
      { alignment: D.AlignmentType.CENTER, shading: shade(fill),
        spacing: { before: extra._before || 0, after: extra._after || 0 } });

    const out = [];
    out.push(para([run(' ', { size: 60 })], { alignment: D.AlignmentType.CENTER, shading: shade(BORDEAUX) }));
    if (logo) {
      out.push(para(
        [new D.ImageRun({ data: logo, transformation: { width: 95, height: 95 }, type: 'png' })],
        { alignment: D.AlignmentType.CENTER, shading: shade(BORDEAUX), spacing: { before: 160, after: 160 } }));
    }
    out.push(line('HISPCI', 52, BLANC, { bold: true, _after: 60 }));
    out.push(line("Health Information System Programs – Côte d'Ivoire", 22, ROSE_PALE, { _after: 500 }));
    out.push(line(o.title.toUpperCase(), 56, BLANC, { bold: true, _before: 300, _after: 120 }));
    out.push(line(o.subtitle, 28, 'F0D0DA', { italics: true, _after: 80 }));
    out.push(line(o.instanceLabel, 24, ROSE_PALE, { _after: 500 }));
    // bandeau métadonnées foncé
    out.push(para([run(' ', { size: 30 })], { alignment: D.AlignmentType.CENTER, shading: shade(BORDEAUX_FONCE) }));
    out.push(line('Portée : ' + o.scopeLabel, 22, ROSE_PALE, { _before: 120, _after: 60 }, BORDEAUX_FONCE));
    out.push(line('Généré par : ' + o.user, 22, ROSE_PALE, { _after: 60 }, BORDEAUX_FONCE));
    out.push(line('Date : ' + new Date().toLocaleDateString('fr-FR'), 22, ROSE_PALE, { _after: 120 }, BORDEAUX_FONCE));
    out.push(para([run(' ', { size: 30 })], { alignment: D.AlignmentType.CENTER, shading: shade(BORDEAUX_FONCE) }));
    return out;
  }

  /* ---------------- En-tête / pied de page ---------------- */
  const NO_BORDERS = {
    top: { style: D.BorderStyle.NONE }, bottom: { style: D.BorderStyle.NONE },
    left: { style: D.BorderStyle.NONE }, right: { style: D.BorderStyle.NONE },
    insideHorizontal: { style: D.BorderStyle.NONE }, insideVertical: { style: D.BorderStyle.NONE },
  };

  function makeHeader(titre, logo) {
    const cells = [];
    cells.push(new D.TableCell({
      width: { size: 1100, type: D.WidthType.DXA },
      verticalAlign: D.VerticalAlign.CENTER,
      borders: NO_BORDERS,
      children: [logo
        ? para([new D.ImageRun({ data: logo, transformation: { width: 44, height: 44 }, type: 'png' })])
        : para([run('')])],
    }));
    cells.push(new D.TableCell({
      width: { size: 8406, type: D.WidthType.DXA },
      verticalAlign: D.VerticalAlign.CENTER,
      borders: NO_BORDERS,
      children: [
        para([run('HISPCI', { bold: true, size: 24, color: BORDEAUX })]),
        para([run(titre, { size: 16, color: '888888', italics: true })]),
      ],
    }));
    return new D.Header({
      children: [
        new D.Table({ width: { size: 9506, type: D.WidthType.DXA }, borders: NO_BORDERS, rows: [new D.TableRow({ children: cells })] }),
        para([], { border: { bottom: { style: D.BorderStyle.SINGLE, size: 10, color: BORDEAUX, space: 2 } }, spacing: { before: 40, after: 80 } }),
      ],
    });
  }

  function makeFooter() {
    return new D.Footer({
      children: [para([
        run('HISPCI – Health Information System Programs, Côte d\'Ivoire   |   ', { size: 16, color: BORDEAUX }),
        run('Page ', { size: 16 }),
        new D.TextRun({ children: [D.PageNumber.CURRENT], font: FONT, size: 16, color: NOIR }),
        run(' / ', { size: 16 }),
        new D.TextRun({ children: [D.PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: NOIR }),
      ], {
        border: { top: { style: D.BorderStyle.SINGLE, size: 6, color: BORDEAUX, space: 1 } },
        spacing: { before: 60 },
      })],
    });
  }

  /* ---------------- Tables ---------------- */
  function cell(text, { fill, bold, color, size = 17, widthDxa } = {}) {
    return new D.TableCell({
      shading: fill ? { fill, type: D.ShadingType.CLEAR } : undefined,
      width: widthDxa ? { size: widthDxa, type: D.WidthType.DXA } : undefined,
      margins: { top: 60, bottom: 60, left: 80, right: 80 },
      children: [para([run(text, { size, bold, color })])],
    });
  }

  function synthesisTable(header, rows) {
    const trs = [new D.TableRow({
      tableHeader: true,
      children: header.map(h => cell(h, { fill: BORDEAUX, bold: true, color: BLANC })),
    })];
    rows.forEach((r, i) => {
      trs.push(new D.TableRow({
        children: r.map(v => cell(v, { fill: i % 2 ? FOND : undefined })),
      }));
    });
    return new D.Table({ width: { size: 100, type: D.WidthType.PERCENTAGE }, rows: trs });
  }

  function ficheTable(fields) {
    const trs = fields.map(f => new D.TableRow({
      children: [
        cell(f.label, { fill: FOND, bold: true, color: BORDEAUX, size: 19, widthDxa: 2600 }),
        cell(f.value || '—', { bold: !!f.bold, size: 19, widthDxa: 6900 }),
      ],
    }));
    return new D.Table({ width: { size: 100, type: D.WidthType.PERCENTAGE }, rows: trs });
  }

  /* ---------------- Construction + téléchargement ---------------- */
  async function download(o) {
    const logo = await getLogo();

    const bodyChildren = [
      new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [run('TABLE DES MATIÈRES', { bold: true, size: 32, color: BORDEAUX })] }),
      new D.TableOfContents('Table des matières', { hyperlink: true, headingStyleRange: '1-2' }),
      para([run('(Dans Word : Ctrl+A puis F9 pour générer / actualiser la table des matières.)', { italics: true, size: 18, color: '888888' })]),
      new D.Paragraph({ children: [new D.PageBreak()] }),

      new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [run('1. INTRODUCTION ET PORTÉE')] }),
      para([run(
        `Ce document constitue le dictionnaire des métadonnées « ${o.menuLabel} » de l'instance DHIS2 ` +
        `« ${o.instanceLabel} » (version ${o.version}). Portée de l'export : ${o.scopeLabel}. ` +
        `Il présente une table de synthèse suivie d'une fiche détaillée par métadonnée. ` +
        `Document généré automatiquement le ${new Date().toLocaleDateString('fr-FR')} par ${o.user} ` +
        `depuis le module « Dictionnaire des Métadonnées » (HISPCI).`)],
        { spacing: { after: 160 } }),
    ];

    if (o.legend && o.legend.length) {
      bodyChildren.push(para([run('Conventions de lecture des formules :', { bold: true })], { spacing: { after: 80 } }));
      o.legend.forEach(l => bodyChildren.push(para([run(l, { size: 20 })], { bullet: { level: 0 } })));
    }

    bodyChildren.push(new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [run('2. TABLE DE SYNTHÈSE')] }));
    bodyChildren.push(para([run(`Nombre de métadonnées documentées : ${o.fiches.length}.`, { italics: true })], { spacing: { after: 120 } }));
    bodyChildren.push(synthesisTable(o.synthesisHeader, o.synthesisRows));
    bodyChildren.push(new D.Paragraph({ children: [new D.PageBreak()] }));

    bodyChildren.push(new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [run('3. FICHES DÉTAILLÉES')] }));
    o.fiches.forEach((f, i) => {
      bodyChildren.push(new D.Paragraph({ heading: D.HeadingLevel.HEADING_2, children: [run(`${i + 1}. ${f.title}`)] }));
      bodyChildren.push(ficheTable(f.fields));
      bodyChildren.push(para([run('')], { spacing: { after: 120 } }));
    });

    const doc = new D.Document({
      styles,
      features: { updateFields: true },
      sections: [
        {
          properties: { page: { size: A4, margin: { top: 0, right: 0, bottom: 0, left: 0 } } },
          children: coverChildren(o, logo),
        },
        {
          properties: { page: { size: A4, margin: { top: 1200, right: 1100, bottom: 1000, left: 1100 } } },
          headers: { default: makeHeader(o.title, logo) },
          footers: { default: makeFooter() },
          children: bodyChildren,
        },
      ],
    });

    const blob = await D.Packer.toBlob(doc);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = o.fileName;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }

  return { download };
})();
