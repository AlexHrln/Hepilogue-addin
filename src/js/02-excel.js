/* Lecture et écriture dans le classeur (Office.js).
 * - la table est relue juste avant d'écrire, et la ligne retrouvée par ses valeurs (co-édition) ;
 * - seules les cellules modifiées sont écrites ;
 * - les colonnes calculées (formule commune à toute la colonne) ne sont jamais écrites. */
(function () {
  const U = Hepi.U;
  const X = {};

  const indexOf = headers => { const o = {}; headers.forEach((h, j) => { o[h] = j; }); return o; };

  /* Colonne calculée : au moins 80 % des lignes partagent la même formule R1C1. */
  function detectCalc(fR1C1, values) {
    const calc = {};
    if (!fR1C1 || !fR1C1.length) return calc;
    for (let j = 0; j < fR1C1[0].length; j++) {
      const counts = {}; let n = 0;
      for (let i = 0; i < fR1C1.length; i++) {
        const f = fR1C1[i][j];
        if (typeof f === 'string' && f.startsWith('=')) { counts[f] = (counts[f] || 0) + 1; n++; }
        else if (!U.isBlank(values[i][j])) n++;
      }
      let best = null, bc = 0;
      for (const f in counts) if (counts[f] > bc) { bc = counts[f]; best = f; }
      if (best && bc / n >= 0.8) calc[j] = best;
    }
    return calc;
  }

  /* Lecture des tables demandées. */
  X.readTables = function (names) {
    return Excel.run(async ctx => {
      const refs = names.map(n => ctx.workbook.tables.getItemOrNullObject(n));
      await ctx.sync();
      const loads = refs.map(t => t.isNullObject ? null : {
        hdr: t.getHeaderRowRange().load('values'),
        body: t.getDataBodyRange().load(['values', 'formulasR1C1', 'rowCount'])
      });
      await ctx.sync();
      const tables = {};
      names.forEach((n, k) => {
        const l = loads[k];
        if (!l) { tables[n] = null; return; }
        const headers = l.hdr.values[0].map(h => String(h).trim());
        const calc = detectCalc(l.body.formulasR1C1, l.body.values);
        const rows = [];
        l.body.values.forEach((v, i) => {
          if (v.some((x, j) => calc[j] === undefined && !U.isBlank(x))) rows.push({ i, v });
        });
        tables[n] = { name: n, headers, idx: indexOf(headers), calc, rows };
      });
      return tables;
    });
  };

  /* Ce qu'il faut pour savoir de quelle opération relève l'onglet actif :
   * son nom, ses noms locaux Nom_operation / Mois_en_cours, les noms du classeur et la feuille qu'ils visent, la cellule du mois. */
  X.readContext = function () {
    const d = Hepi.config.dashboard;
    return Excel.run(async ctx => {
      const wb = ctx.workbook;
      const ws = wb.worksheets.getActiveWorksheet();
      ws.load('name');
      const moisCell = ws.getRange(d.moisCell).load('values');
      const names = {
        localOp: ws.names.getItemOrNullObject(d.nameOperation),
        localMois: ws.names.getItemOrNullObject(d.nameMois),
        globalOp: wb.names.getItemOrNullObject(d.nameOperation),
        globalMois: wb.names.getItemOrNullObject(d.nameMois)
      };
      for (const k in names) names[k].load('type');
      await ctx.sync();
      const ranges = {};
      for (const k in names) {
        const n = names[k];
        if (n.isNullObject || n.type !== 'Range') continue;
        const r = n.getRange();
        r.load('values'); r.worksheet.load('name');
        ranges[k] = r;
      }
      await ctx.sync();
      const out = { sheet: ws.name, moisCell: moisCell.values[0][0] };
      for (const k in names) {
        out[k] = ranges[k] ? ranges[k].values[0][0] : '';
        out[k + 'Sheet'] = ranges[k] ? ranges[k].worksheet.name : '';
      }
      return out;
    });
  };

  function locate(values, idx, base, hint, used) {
    const fields = Object.keys(base).filter(h => idx[h] !== undefined);
    const same = r => fields.every(h => U.same(r[idx[h]], base[h]));
    const free = i => !used || !used.has(i);
    if (hint !== undefined && hint < values.length && free(hint) && same(values[hint])) return hint;
    const found = [];
    values.forEach((r, i) => { if (free(i) && same(r)) found.push(i); });
    if (!found.length) return -1;
    return found.reduce((a, b) => Math.abs(b - hint) < Math.abs(a - hint) ? b : a);
  }

  function writeCell(cell, v, isText) {
    if (v === undefined || v === null) v = '';
    // Un texte comme « 25-02-34 » ou « 2605E035 » serait converti par Excel en date ou en nombre
    if (isText && typeof v === 'string' && v !== '' && U.looksConvertible(v)) cell.numberFormat = [['@']];
    cell.values = [[v]];
  }

  /* Modifie une ou plusieurs lignes d'une table, en une seule fois.
   * reqs = [{ base, hint, changes }] : base = valeurs de la ligne à l'ouverture de la fiche.
   * Si l'une des lignes a été modifiée entre-temps par quelqu'un d'autre, rien n'est écrit. */
  X.updateRows = function (table, reqs, textCols) {
    return Excel.run(async ctx => {
      const t = ctx.workbook.tables.getItem(table);
      const hdr = t.getHeaderRowRange().load('values');
      const body = t.getDataBodyRange().load(['values', 'formulasR1C1']);
      await ctx.sync();
      const headers = hdr.values[0].map(h => String(h).trim());
      const idx = indexOf(headers);
      const calc = detectCalc(body.formulasR1C1, body.values);
      const used = new Set();
      const rows = [];
      for (const req of reqs) {
        const i = locate(body.values, idx, req.base, req.hint, used);
        if (i < 0) return { status: 'changed' };
        used.add(i); rows.push(i);
      }
      reqs.forEach((req, k) => {
        for (const h in req.changes) {
          const j = idx[h];
          if (j === undefined) throw new Error(`Colonne « ${h} » introuvable dans ${table}.`);
          if (calc[j] !== undefined) throw new Error(`La colonne « ${h} » est calculée : elle n’est pas modifiable.`);
          writeCell(body.getCell(rows[k], j), req.changes[h], (textCols || []).includes(h));
        }
      });
      await ctx.sync();
      return { status: 'ok', rows };
    });
  };

  /* Ajoute une ligne en fin de table. Les colonnes calculées se remplissent seules ; on le vérifie. */
  X.addRow = function (table, obj, textCols) {
    return Excel.run(async ctx => {
      const t = ctx.workbook.tables.getItem(table);
      const hdr = t.getHeaderRowRange().load('values');
      const body = t.getDataBodyRange().load(['values', 'formulasR1C1', 'rowCount']);
      await ctx.sync();
      const headers = hdr.values[0].map(h => String(h).trim());
      const idx = indexOf(headers);
      const calc = detectCalc(body.formulasR1C1, body.values);
      const firstEmpty = body.rowCount === 1 && body.values[0].every((x, j) => calc[j] !== undefined || U.isBlank(x));
      const at = firstEmpty ? 0 : body.rowCount;
      const range = firstEmpty ? body.getRow(0) : t.rows.add(null).getRange();
      const unknown = [];
      for (const h in obj) {
        const j = idx[h];
        if (j === undefined) { unknown.push(h); continue; }
        if (calc[j] !== undefined) continue;
        writeCell(range.getCell(0, j), obj[h], (textCols || []).includes(h));
      }
      await ctx.sync();
      if (Object.keys(calc).length) {
        const b2 = t.getDataBodyRange().load('formulasR1C1');
        await ctx.sync();
        let fix = 0;
        for (const j in calc) {
          const f = b2.formulasR1C1[at] && b2.formulasR1C1[at][j];
          if (!(typeof f === 'string' && f.startsWith('='))) { b2.getCell(at, +j).formulasR1C1 = [[calc[j]]]; fix++; }
        }
        if (fix) await ctx.sync();
      }
      return { status: 'ok', rowIndex: at, unknown };
    });
  };

  /* Supprime une ligne, retrouvée par ses valeurs. */
  X.deleteRow = function (table, req) {
    return Excel.run(async ctx => {
      const t = ctx.workbook.tables.getItem(table);
      const hdr = t.getHeaderRowRange().load('values');
      const body = t.getDataBodyRange().load(['values', 'formulasR1C1', 'rowCount']);
      await ctx.sync();
      const headers = hdr.values[0].map(h => String(h).trim());
      const idx = indexOf(headers);
      const calc = detectCalc(body.formulasR1C1, body.values);
      const i = locate(body.values, idx, req.base, req.hint);
      if (i < 0) return { status: 'changed' };
      if (body.rowCount === 1) {
        // Une table garde au moins une ligne : on la vide (hors colonnes calculées)
        headers.forEach((h, j) => { if (calc[j] === undefined) body.getCell(0, j).values = [['']]; });
      } else {
        t.rows.getItemAt(i).delete();
      }
      await ctx.sync();
      return { status: 'ok' };
    });
  };

  /* Remplace un libellé dans des colonnes de plusieurs tables, pour une opération (renommage d'un lot ou d'une entreprise).
   * items = [{ table, filterCol, filterVal, cols, from, to }] ; renvoie le nombre de cellules modifiées. */
  X.replaceValues = function (items) {
    return Excel.run(async ctx => {
      const refs = items.map(it => ctx.workbook.tables.getItemOrNullObject(it.table));
      await ctx.sync();
      const loads = refs.map(t => t.isNullObject ? null : { hdr: t.getHeaderRowRange().load('values'), body: t.getDataBodyRange().load('values') });
      await ctx.sync();
      let n = 0;
      items.forEach((it, k) => {
        const l = loads[k];
        if (!l) return;
        const idx = indexOf(l.hdr.values[0].map(h => String(h).trim()));
        const fj = idx[it.filterCol];
        l.body.values.forEach((row, i) => {
          if (fj !== undefined && !U.same(row[fj], it.filterVal)) return;
          it.cols.forEach(c => {
            const j = idx[c];
            if (j !== undefined && U.same(row[j], it.from)) { writeCell(l.body.getCell(i, j), it.to, true); n++; }
          });
        });
      });
      await ctx.sync();
      return n;
    });
  };

  /* Prévenir le panneau quand l'onglet actif change ou qu'une cellule change (mois de l'onglet),
   * et quand une table est modifiée (par un collègue ou par l'extraction). */
  X.watch = function (tableNames, onContext, onTables) {
    return Excel.run(async ctx => {
      const wss = ctx.workbook.worksheets;
      wss.onActivated.add(onContext);
      if (Office.context.requirements.isSetSupported('ExcelApi', '1.9')) {
        wss.onChanged.add(onContext);
      } else {
        wss.load('items/name');
        await ctx.sync();
        wss.items.forEach(w => w.onChanged.add(onContext));
      }
      const refs = tableNames.map(n => ctx.workbook.tables.getItemOrNullObject(n));
      await ctx.sync();
      refs.forEach(t => { if (!t.isNullObject) t.onChanged.add(onTables); });
      await ctx.sync();
    });
  };

  X.friendlyError = function (e) {
    const code = e && e.code;
    const msg = (e && e.message) || String(e);
    if (code === 'InvalidOperationInCellEditMode' || /cell edit mode/i.test(msg))
      return 'Une cellule Excel est en cours de saisie : validez-la (Entrée) puis réessayez.';
    if (code === 'ItemNotFound') return 'Table ou nom introuvable dans le classeur (renommé ?).';
    if (code === 'AccessDenied') return 'Écriture refusée : feuille protégée ou classeur en lecture seule.';
    if (code === 'InvalidOperation') return 'Excel a refusé l’écriture (table filtrée ou feuille protégée ?).';
    return msg;
  };

  Hepi.X = X;
})();
