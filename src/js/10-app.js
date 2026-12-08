/* Hépilogue – Saisie : paiements du mois pour l'opération de l'onglet actif, et référentiel (lots, entreprises). */
(function () {
  const U = Hepi.U, X = Hepi.X, C = Hepi.config, T = C.tables;
  const $ = id => document.getElementById(id);

  /* ---------- Petits outils d'affichage ---------- */
  function h(tag, props) {
    const el = document.createElement(tag);
    for (const k in (props || {})) {
      const v = props[k];
      if (v === undefined || v === null || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'text') el.textContent = v;
      else if (k === 'on') for (const ev in v) el.addEventListener(ev, v[ev]);
      else if (k in el && typeof v !== 'string') el[k] = v;
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (let i = 2; i < arguments.length; i++) add(el, arguments[i]);
    return el;
  }
  function add(el, c) {
    if (c === null || c === undefined || c === false) return;
    if (Array.isArray(c)) c.forEach(x => add(el, x));
    else el.appendChild(c instanceof Node ? c : document.createTextNode(String(c)));
  }
  const clear = el => { while (el.firstChild) el.removeChild(el.firstChild); return el; };
  const btn = (label, onClick, cls) => h('button', { type: 'button', class: 'btn ' + (cls || ''), on: { click: onClick } }, label);
  const plural = (n, one, many) => `${n} ${n > 1 ? (many || one + 's') : one}`;

  function toast(msg, kind) {
    const root = clear($('toast'));
    const el = h('div', { class: 'toast ' + (kind || ''), role: 'status' }, msg);
    root.appendChild(el);
    setTimeout(() => { if (el.parentNode) el.parentNode.removeChild(el); }, kind === 'err' ? 10000 : 4000);
  }
  /* Les fenêtres natives (alert, confirm) ne fonctionnent pas dans un complément Office. */
  function ask(title, body, actions) {
    return new Promise(resolve => {
      const root = $('modal');
      const close = v => { clear(root); resolve(v); };
      root.appendChild(h('div', { class: 'modal-back' },
        h('div', { class: 'modal', role: 'dialog', 'aria-label': title },
          h('h2', { text: title }), typeof body === 'string' ? h('p', { text: body }) : body,
          h('div', { class: 'modal-actions' }, actions.map(a => btn(a.label, () => close(a.value), a.cls))))));
      const b = root.querySelector('.btn.primary, .btn.danger'); if (b) b.focus();
    });
  }
  async function busy(fn, label) {
    $('busy').hidden = false; $('busy').title = label || '';
    try { return await fn(); }
    catch (e) { console.error(e); toast(X.friendlyError(e), 'err'); return null; }
    finally { $('busy').hidden = true; }
  }

  /* ---------- Données ---------- */
  const S = { op: '', mois: '', sheet: '', t: {}, view: 'list', tab: 'paiements', form: null, lastWrite: 0, ctxStale: false };

  async function load() {
    S.t = await X.readTables(Object.values(T));
    applyContext(await X.readContext());
  }
  function records(name) {
    const t = S.t[name];
    if (!t) return [];
    return t.rows.map(row => {
      const r = { _i: row.i, _base: {} };
      t.headers.forEach((col, j) => { r[col] = row.v[j]; if (t.calc[j] === undefined) r._base[col] = row.v[j]; });
      return r;
    });
  }
  const has = (name, col) => !!S.t[name] && S.t[name].idx[col] !== undefined;

  function options(name, values) {
    const op = values.Operation || S.op;
    switch (name) {
      case 'entreprises': return U.sortFr(U.uniq(records(T.entreprises).filter(r => U.same(r.Operation, op)).map(r => String(r.Entreprise))));
      case 'mandataires': return U.sortFr(U.uniq(records(T.entreprises).filter(r => U.same(r.Operation, op) && r.Type === 'Mandataire').map(r => String(r.Entreprise))));
      case 'lots': return U.sortFr(U.uniq(records(T.marches).filter(r => U.same(r.Operation, op)).map(r => String(r.Denomination_Lot)).concat([C.lotEntrepriseGenerale])));
      case 'lotsEG': return [''].concat(options('lots', values));
      case 'months': return [''].concat(records(T.indices).map(r => String(r.Mois)).filter(Boolean));
      case 'indexNames': return [''].concat(S.t[T.indices] ? S.t[T.indices].headers.filter(x => x !== 'Mois') : []);
      case 'revisionTypes': return C.revisionTypes;
      default: return [];
    }
  }
  function operations() {
    const ops = [].concat(
      records(T.marches).map(r => r.Operation), records(T.entreprises).map(r => r.Operation),
      records(T.operations).map(r => r['Nom des opérations autorisées']), [S.op]);
    return U.sortFr(U.uniq(ops.map(String)));
  }

  /* ---------- Opération et mois de l'onglet actif ---------- */
  const opKey = s => U.norm(s).replace(/[^A-Z0-9]/g, '');
  function monthFrom(v) {
    if (typeof v === 'number' && v > 0) return U.monthFromSerial(v);
    if (typeof v === 'string' && /^\d{4}_\d{2}/.test(v.trim())) return v.trim();
    return '';
  }
  /* Renvoie { op, mois } si l'onglet actif est celui d'une opération, sinon null. */
  function detect(c) {
    if (!U.isBlank(c.localOp)) return { op: String(c.localOp).trim(), mois: monthFrom(c.localMois) || monthFrom(c.moisCell) };
    if (!U.isBlank(c.globalOp) && c.globalOpSheet === c.sheet)
      return { op: String(c.globalOp).trim(), mois: c.globalMoisSheet === c.sheet ? monthFrom(c.globalMois) : monthFrom(c.moisCell) };
    const byTab = operations().find(o => opKey(o) === opKey(c.sheet));
    if (byTab) return { op: byTab, mois: monthFrom(c.moisCell) };
    return null;
  }
  function applyContext(c) {
    const d = detect(c);
    let op = S.op, mois = S.mois;
    if (d) { S.sheet = c.sheet; if (d.op !== op) { op = d.op; mois = ''; } if (d.mois) mois = d.mois; }
    else if (!S.op && !U.isBlank(c.globalOp)) { op = String(c.globalOp).trim(); mois = monthFrom(c.globalMois); S.sheet = c.globalOpSheet; }
    S.op = op;
    S.mois = mois || latestMonth(op);
  }
  const isDate = v => typeof v === 'number' && v > 0;
  function monthsOf(op) {
    return U.uniq(records(T.paiements).filter(r => U.same(r['Opération'], op) && isDate(r['Date_Réception'])).map(r => String(r.Mois)))
      .filter(m => /^\d{4}_\d{2}/.test(m));
  }
  function latestMonth(op) {
    const ms = monthsOf(op).sort((a, b) => U.monthKey(b).localeCompare(U.monthKey(a)));
    return ms[0] || U.currentMonth();
  }
  const sameMonth = (a, b) => U.monthKey(a) === U.monthKey(b);

  /* ---------- Champs de formulaire ---------- */
  let uid = 0;
  function makeForm(values, base, onChange) {
    const F = { values, base: base || null, ctl: {}, errors: {} };
    F.field = function (def, compact) {
      const id = 'f' + (++uid), col = def.col;
      let input;
      const read = final => {
        let v = input.value, err = '';
        if (def.type === 'bool') v = input.checked;
        else if (def.type === 'date') v = input.value ? U.isoToSerial(input.value) : '';
        else if (def.type === 'money' || def.type === 'coef' || def.type === 'int') {
          const p = U.parseNumber(input.value);
          if (!p.ok) err = p.error;
          else {
            v = p.value;
            if (v !== '' && def.type === 'money') v = U.round2(v);
            if (v !== '' && def.type === 'int' && !Number.isInteger(v)) err = 'Nombre entier attendu';
            if (final && !err && v !== '') input.value = def.type === 'money' ? U.fmtMoney(v) : U.fmtCoef(v);
          }
        } else if (final) v = v.trim();
        F.errors[col] = err;
        if (!err) F.values[col] = v;
        mark();
        if (onChange) onChange(col, final);
      };
      if (def.type === 'bool') input = h('input', { type: 'checkbox', id, class: 'chk', on: { change: () => read(true) } });
      else if (def.type === 'select') input = h('select', { id, class: 'inp', on: { change: () => read(true) } });
      else if (def.type === 'date') input = h('input', { type: 'date', id, class: 'inp', on: { change: () => read(true) } });
      else input = h('input', {
        type: 'text', id, autocomplete: 'off', placeholder: def.placeholder || '',
        class: 'inp' + (['money', 'coef', 'int'].includes(def.type) ? ' num' : ''),
        inputmode: def.type === 'int' ? 'numeric' : (def.type === 'money' || def.type === 'coef' ? 'decimal' : 'text'),
        on: { input: () => read(false), blur: () => read(true), keydown: e => { if (e.key === 'Enter' && input.tagName === 'INPUT') { e.preventDefault(); read(true); } } }
      });
      let list = null;
      if (def.type === 'text' && def.options) { list = h('datalist', { id: id + 'l' }); input.setAttribute('list', id + 'l'); }
      const fill = () => {
        const v = F.values[col];
        if (def.type === 'select' || list) {
          const opts = Array.isArray(def.options) ? def.options : options(def.options, F.values);
          const target = list || clear(input);
          if (list) clear(list);
          const all = opts.slice();
          if (def.type === 'select') {
            if ((!def.required || U.isBlank(v)) && !all.includes('')) all.unshift('');
            if (!U.isBlank(v) && !all.some(o => U.same(o, v))) all.push(String(v));
          }
          all.forEach(o => target.appendChild(h('option', { value: o, text: o === '' && !list ? '—' : o })));
        }
        if (def.type === 'bool') input.checked = v === true;
        else if (def.type === 'date') input.value = U.serialToISO(v);
        else if (def.type === 'money') input.value = typeof v === 'number' ? U.fmtMoney(v) : (U.isBlank(v) ? '' : String(v));
        else if (def.type === 'coef') input.value = typeof v === 'number' ? U.fmtCoef(v) : (U.isBlank(v) ? '' : String(v));
        else input.value = U.isBlank(v) ? '' : String(v);
      };
      const box = compact ? h('div', { class: 'cell' }, input)
        : def.type === 'bool' ? h('label', { class: 'fld fld-bool', for: id }, input, h('span', { text: def.label }))
          : h('div', { class: 'fld' + (def.strong ? ' fld-strong' : '') }, h('label', { for: id, class: 'lbl' }, def.label, def.required ? ' *' : ''), input, list);
      if (compact) input.setAttribute('aria-label', def.label);
      const msg = h('div', { class: 'msg' }), was = h('div', { class: 'was' });
      if (!compact && def.type !== 'bool') { box.appendChild(was); box.appendChild(msg); }
      F.ctl[col] = { def, box, input, fill, msg, was };
      fill();
      return box;
    };
    F.changes = function () {
      const out = {};
      for (const col in F.ctl) {
        const v = F.values[col];
        if (F.ctl[col].box.hidden) continue;
        if (!F.base) { if (!U.isBlank(v) && v !== false) out[col] = v; }
        else if (!U.same(v, F.base[col]) && !(v === false && U.isBlank(F.base[col]))) out[col] = v;
      }
      return out;
    };
    F.refresh = function () {
      for (const col in F.ctl) {
        const c = F.ctl[col];
        if (c.def.when) c.box.hidden = !c.def.when(F.values);
        if (c.def.type === 'select' || c.input.list) c.fill();
      }
      mark();
    };
    F.problems = function () {
      const out = [];
      for (const col in F.ctl) {
        const c = F.ctl[col];
        if (c.box.hidden) continue;
        if (F.errors[col]) out.push(`${c.def.label} : ${F.errors[col]}`);
        else if (c.def.required && U.isBlank(F.values[col])) out.push(`${c.def.label} : à renseigner`);
      }
      return out;
    };
    function mark() {
      for (const col in F.ctl) {
        const c = F.ctl[col];
        const changed = F.base && !U.same(F.values[col], F.base[col]) && !(F.values[col] === false && U.isBlank(F.base[col]));
        c.box.classList.toggle('changed', !!changed);
        c.box.classList.toggle('bad', !!F.errors[col]);
        const before = changed ? 'Avant : ' + (U.display(F.base[col], c.def.type) || 'vide') : '';
        c.input.title = before;
        c.was.textContent = F.errors[col] ? '' : before;
        c.msg.textContent = F.errors[col] || '';
      }
    }
    return F;
  }

  function matrix(F, rows) {
    return h('div', { class: 'mx' },
      h('div', { class: 'mx-head' }, Hepi.TVA.map(t => h('span', { text: t }))),
      rows.filter(r => r.cols.some(c => has(T.paiements, c))).map(r => h('div', { class: 'mx-row' },
        h('div', { class: 'mx-label', text: r.label }),
        r.cols.map((col, k) => has(T.paiements, col) ? F.field({ col, label: `${r.label} ${Hepi.TVA[k]}`, type: 'money' }, true) : h('div', { class: 'cell' })))));
  }
  function head(title, sub) {
    return h('div', { class: 'head' },
      h('button', { type: 'button', class: 'back', 'aria-label': 'Retour', on: { click: async () => { if (await leave()) render(); } } }, '‹'),
      h('div', {}, h('div', { class: 'head-title', text: title }),
        [].concat(sub || []).filter(Boolean).map(t => h('div', { class: 'head-sub', text: t }))));
  }

  /* ---------- Rendu ---------- */
  function render() {
    document.body.classList.toggle('compact', S.view !== 'list');
    renderHeader();
    renderAlert();
    document.querySelectorAll('.tab').forEach(t => {
      const on = t.dataset.tab === S.tab;
      t.classList.toggle('on', on); t.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    const v = clear($('view'));
    if (S.view === 'list') (S.tab === 'paiements' ? viewPaiements : viewReferentiel)(v);
    else S.viewFn(v);
  }

  function renderHeader() {
    const opEl = $('ctx-op');
    opEl.textContent = S.op || 'Aucune opération';
    opEl.title = S.sheet ? `Opération de l’onglet « ${S.sheet} »` : '';
    const sel = clear($('ctx-mois'));
    const ms = monthsOf(S.op);
    if (S.mois && !ms.some(m => sameMonth(m, S.mois))) ms.push(S.mois);
    ms.sort((a, b) => U.monthKey(b).localeCompare(U.monthKey(a)))
      .forEach(m => sel.appendChild(h('option', { value: m, text: U.monthShort(m) })));
    sel.value = ms.find(m => sameMonth(m, S.mois)) || '';
    sel.disabled = !S.op || S.view !== 'list' || S.tab !== 'paiements';
    const total = S.op ? groupsOfMonth().reduce((a, g) => a + U.num(g.agg.montant_ttc_declare), 0) : 0;
    $('ctx-total').textContent = S.op ? U.fmtMoney(U.round2(total)) + ' €' : '';
    $('ctx-mois-txt').textContent = S.op && S.tab === 'paiements' && S.view === 'form' ? U.monthShort(S.mois) : '';
  }

  /* Bandeau : situations de l'opération chargées sans date de réception */
  function missingDates(op) {
    return records(T.paiements).filter(r => U.same(r['Opération'], op) && (U.isBlank(r['Date_Réception']) || U.isErr(r['Date_Réception'])));
  }
  function bySituation(rows) {
    const map = {};
    rows.forEach(r => {
      const k = U.isBlank(r.Source_PDF) ? `Situation n° ${U.display(r['N°_Situation'], 'int') || '?'}` : String(r.Source_PDF);
      (map[k] = map[k] || { label: k, rows: [] }).rows.push(r);
    });
    return Object.values(map);
  }
  function renderAlert() {
    const el = clear($('alert'));
    const rows = S.op ? missingDates(S.op) : [];
    el.hidden = !rows.length || S.view === 'dates';
    if (!rows.length) return;
    const n = bySituation(rows).length;
    el.title = `${n > 1 ? 'Leurs' : 'Ses'} paiements ne sont rattachés à aucun mois du tableau de bord.`;
    el.appendChild(h('span', { class: 'alert-text', text: `${plural(n, 'situation')} sans date de réception` }));
    el.appendChild(btn('Compléter', async () => { if (await leave()) openDates(); }, 'small'));
  }

  async function leave() {
    if (S.form && Object.keys(S.form.changes()).length && S.form.base) {
      const ok = await ask('Abandonner la saisie ?', 'Les modifications non enregistrées seront perdues.',
        [{ label: 'Continuer la saisie', value: false, cls: 'ghost' }, { label: 'Abandonner', value: true, cls: 'danger' }]);
      if (!ok) return false;
    }
    S.form = null; S.view = 'list';
    if (S.ctxStale) { S.ctxStale = false; setTimeout(refreshContext, 0); }
    return true;
  }

  /* ---------- Paiements du mois ---------- */
  function editDefs() {
    const P = C.paiement;
    return P.matrix.flatMap(r => r.cols.map(col => ({ col, type: 'money' }))).concat(P.fields)
      .filter(d => has(T.paiements, d.col));
  }

  /* Lignes du mois regroupées par entreprise (et par lot, comme le tableau de bord) */
  function groupsOfMonth() {
    const map = {};
    records(T.paiements).filter(r => U.same(r['Opération'], S.op) && isDate(r['Date_Réception']) && sameMonth(r.Mois, S.mois)).forEach(r => {
      const k = [r.entreprise, r.lot, r.type_entreprise].map(U.norm).join('|');
      (map[k] = map[k] || { rows: [] }).rows.push(r);
    });
    return Object.values(map).map(g => {
      const r0 = g.rows[0];
      g.entreprise = r0.entreprise; g.lot = r0.lot; g.type = r0.type_entreprise; g.mandataire = r0.mandataire;
      g.situations = U.uniq(g.rows.map(r => U.display(r['N°_Situation'], 'int')));
      g.target = g.rows.reduce((a, b) => (b._i > a._i ? b : a));   // dernière ligne extraite
      g.agg = {}; g.coefs = [];
      editDefs().forEach(d => {
        const vals = g.rows.map(r => r[d.col]);
        if (d.type === 'coef') {
          g.coefs = U.uniq(vals.filter(v => typeof v === 'number' && v !== 0));
          g.agg[d.col] = g.coefs.length ? g.coefs[0] : (vals.some(v => typeof v === 'number') ? 0 : '');
        } else {
          g.agg[d.col] = vals.every(U.isBlank) ? '' : U.round2(vals.reduce((a, v) => a + U.num(v), 0));
        }
      });
      return g;
    });
  }

  function viewPaiements(v) {
    if (!S.t[T.paiements]) { v.appendChild(h('p', { class: 'empty', text: `Table ${T.paiements} introuvable dans ce classeur.` })); return; }
    if (!S.op) { v.appendChild(h('p', { class: 'empty', text: 'Ouvrez l’onglet d’une opération : le panneau affichera ses paiements.' })); return; }
    const groups = groupsOfMonth();
    v.appendChild(h('div', { class: 'bar' },
      h('span', { class: 'bar-text', text: groups.length ? `${plural(groups.length, 'entreprise payée', 'entreprises payées')}` : '' }),
      btn('Ajouter une ligne', () => openPaiement(null), 'primary small')));
    if (!groups.length) {
      v.appendChild(h('p', { class: 'empty', text: 'Aucun paiement pour ce mois. Choisissez un autre mois ou ajoutez une ligne.' }));
      return;
    }
    // Lot par lot : le mandataire puis ses sous-traitants
    const byLot = {};
    groups.forEach(g => {
      const mand = g.type === 'Sous-traitant' ? g.mandataire : g.entreprise;
      const k = g.lot + '§' + mand;
      (byLot[k] = byLot[k] || { lot: g.lot, items: [] }).items.push(g);
    });
    Object.keys(byLot).sort((a, b) => a.localeCompare(b, 'fr', { numeric: true })).forEach(k => {
      const b = byLot[k];
      b.items.sort((x, y) => (x.type === 'Sous-traitant') - (y.type === 'Sous-traitant') || String(x.entreprise).localeCompare(String(y.entreprise), 'fr'));
      v.appendChild(lotHead(b.lot));
      b.items.forEach(g => v.appendChild(h('button', {
        type: 'button', class: 'item' + (g.type === 'Sous-traitant' ? ' st' : ''), on: { click: () => openPaiement(g) }
      },
      h('span', { class: 'item-main' }, h('span', { class: 'item-name', text: g.entreprise || '?' }),
        h('span', { class: 'item-meta', text: meta(g) })),
      h('span', { class: 'item-amount num', text: U.fmtMoney(g.agg.montant_ttc_declare) }))));
    });
  }
  function meta(g) {
    const sit = g.situations.length > 1 ? `situations ${g.situations.join(' et ')}` : `situation ${g.situations[0] || '?'}`;
    return [g.type, sit, g.rows.length > 1 ? `${g.rows.length} lignes cumulées` : ''].filter(Boolean).join(', ');
  }
  /* « LOT 08 - PLÂTRERIE » : numéro dans une étiquette, puis le nom */
  function lotParts(lot) {
    const m = /^\s*LOT\s*0*(\d+\s*[A-Z]?)\s*[-–:]\s*(.+)$/i.exec(String(lot || ''));
    return m ? { n: m[1].replace(/\s+/g, '').padStart(2, '0'), name: m[2].trim() } : { n: '', name: String(lot || '') };
  }
  function lotHead(lot) {
    const p = lotParts(lot);
    return h('div', { class: 'grp', title: lot || '' }, p.n ? h('span', { class: 'lot-n', text: p.n }) : null,
      h('span', { class: 'lot-name', text: p.name || 'Lot non renseigné' }));
  }

  /* Fiche d'une entreprise pour le mois (montants cumulés), ou nouvelle ligne.
   * L'opération et le mois sont figés à l'ouverture : changer d'onglet pendant la saisie ne les modifie pas. */
  function openPaiement(g) {
    const isNew = !g;
    const P = C.paiement;
    const op = S.op, mois = S.mois;
    S.view = 'form';
    S.viewFn = function (v) {
      const values = isNew ? newPaiementDefaults(mois) : Object.assign({}, g.agg);
      const F = makeForm(values, isNew ? null : g.agg, (col, final) => {
        if (isNew && col === 'entreprise' && final) prefill(F, op);
        if (isNew && col === 'Date_Réception') dateHint();
        if (final) F.refresh();
        updateFoot();
      });
      S.form = F;
      v.appendChild(head(isNew ? 'Nouvelle ligne de paiement' : (g.entreprise || 'Paiement'),
        isNew ? `${op}, ${U.monthShort(mois)}` : [g.lot || '', meta(g)]));
      const hint = h('div', { class: 'hint' });
      function dateHint() {
        const m = U.monthFromSerial(F.values['Date_Réception']);
        hint.textContent = m && mois && !sameMonth(m, mois) ? `Avec cette date, la ligne sera rattachée à ${U.monthShort(m)} et non à ${U.monthShort(mois)}.` : '';
      }
      if (isNew) {
        const sec = h('div', { class: 'sec' }, h('h3', { text: 'Identification' }));
        P.identity.filter(d => has(T.paiements, d.col)).forEach(d => sec.appendChild(F.field(d)));
        sec.appendChild(hint);
        v.appendChild(sec);
      }
      const notes = [];
      if (!isNew && g.rows.length > 1) notes.push(`Montants cumulés de ${g.rows.length} lignes du mois. Une correction est reportée sur la dernière ligne extraite, les autres restent inchangées.`);
      if (!isNew && g.coefs.length > 1) notes.push(`Coefficients différents selon les lignes (${g.coefs.map(U.fmtCoef).join(' ; ')}) : une nouvelle valeur s’appliquera à toutes.`);
      v.appendChild(h('div', { class: 'sec' }, h('h3', { text: 'Montants HT du mois' }),
        notes.map(n => h('p', { class: 'hint', text: n })), matrix(F, P.matrix)));
      v.appendChild(h('div', { class: 'sec grid2' }, P.fields.filter(d => has(T.paiements, d.col)).map(d => F.field(d))));
      const status = h('span', { class: 'foot-text' });
      const saveBtn = btn(isNew ? 'Ajouter la ligne' : 'Enregistrer', () => (isNew ? createPaiement(F, op) : savePaiement(g, F)), 'primary');
      v.appendChild(h('div', { class: 'foot' }, status, saveBtn));
      function updateFoot() {
        if (isNew) return;
        const n = Object.keys(F.changes()).length;
        status.textContent = n ? plural(n, 'modification') : '';
        saveBtn.disabled = n === 0;
      }
      F.refresh(); updateFoot(); if (isNew) dateHint();
    };
    render();
    $('view').scrollTop = 0;
  }

  function newPaiementDefaults(mois) {
    const o = {};
    C.paiement.falseOnCreate.forEach(c => { o[c] = false; });
    // Date par défaut dans le mois affiché, pour que la ligne y soit rattachée
    const m = /^(\d{4})_(\d{2})/.exec(mois || '');
    const today = new Date();
    if (m && !(today.getFullYear() === +m[1] && today.getMonth() + 1 === +m[2])) o['Date_Réception'] = U.isoToSerial(`${m[1]}-${m[2]}-01`);
    else o['Date_Réception'] = U.todaySerial();
    return o;
  }

  /* Choisir une entreprise connue remplit son rôle, son mandataire, son lot et l'autoliquidation. */
  function prefill(F, op) {
    const refs = records(T.entreprises).filter(r => U.same(r.Operation, op) && U.same(r.Entreprise, F.values.entreprise));
    if (!refs.length) return;
    const ref = refs[0];
    const set = (col, val) => { if (F.ctl[col]) { F.values[col] = val; F.ctl[col].fill(); } };
    set('type_entreprise', ref.Type);
    if (ref.Type === 'Mandataire') { set('mandataire', ref.Entreprise); set('lot', ref.Denomination_Lot); }
    else {
      set('mandataire', ref.Mandataire);
      const m = records(T.entreprises).find(r => U.same(r.Operation, op) && r.Type === 'Mandataire' && U.same(r.Entreprise, ref.Mandataire));
      set('lot', m ? m.Denomination_Lot : ref.Denomination_Lot);
    }
    set('autoliquidation', String(ref['Autoliquidation (OUI/NON)']).toUpperCase() === 'OUI');
  }

  /* Reporte les corrections du cumul sur les lignes de la table :
   * montant : l'écart (nouveau cumul − ancien cumul) va sur la dernière ligne extraite ;
   * coefficient : la valeur est écrite sur toutes les lignes du mois. */
  async function savePaiement(g, F) {
    const pb = F.problems();
    if (pb.length) { toast(pb[0], 'err'); return; }
    const changes = F.changes();
    if (!Object.keys(changes).length) return;
    const types = {};
    editDefs().forEach(d => { types[d.col] = d.type; });
    const writes = new Map();
    const put = (rec, col, val) => {
      if (!writes.has(rec)) writes.set(rec, {});
      writes.get(rec)[col] = val;
    };
    for (const col in changes) {
      const nv = changes[col];
      if (types[col] === 'coef') { g.rows.forEach(r => put(r, col, nv)); continue; }
      if (g.rows.length === 1) { put(g.target, col, nv); continue; }
      const delta = U.num(nv) - U.num(g.agg[col]);
      put(g.target, col, U.round2(U.num(g.target[col]) + delta));
    }
    const reqs = Array.from(writes.entries()).map(([rec, ch]) => ({ base: rec._base, hint: rec._i, changes: ch }));
    S.lastWrite = Date.now();
    const res = await busy(() => X.updateRows(T.paiements, reqs), 'Enregistrement');
    if (!res) return;
    await done(res.status === 'changed'
      ? ['Ces lignes ont été modifiées entre-temps par quelqu’un d’autre : rien n’a été enregistré. Vérifiez puis recommencez.', 'err']
      : ['Modifications enregistrées.']);
  }

  async function createPaiement(F, op) {
    const pb = F.problems();
    if (pb.length) { toast(pb[0], 'err'); return; }
    const obj = Object.assign({ 'Opération': op }, F.changes());
    C.paiement.falseOnCreate.forEach(c => { if (!(c in obj)) obj[c] = false; });
    S.lastWrite = Date.now();
    const res = await busy(() => X.addRow(T.paiements, obj, ['Opération', 'entreprise', 'type_entreprise', 'mandataire', 'lot']), 'Ajout');
    if (!res) return;
    await done(['Ligne ajoutée.']);
  }

  /* Après une écriture : relire le classeur, revenir à la liste, afficher le message. */
  async function done(message) {
    await busy(load);
    S.form = null; S.view = 'list'; S.ctxStale = false;
    render();
    toast(message[0], message[1]);
  }

  /* ---------- Dates de réception manquantes ---------- */
  function dateFromFileName(name) {
    const m = /[_\-\s](\d{2})(\d{2})(\d{2})\.pdf$/i.exec(String(name || '').trim());
    if (!m) return '';
    const y = 2000 + +m[1], mo = +m[2], d = +m[3];
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
    return U.isoToSerial(`${y}-${m[2]}-${m[3]}`);
  }
  function openDates() {
    const op = S.op;
    S.view = 'dates';
    S.viewFn = function (v) {
      v.appendChild(head('Dates de réception manquantes'));
      const groups = bySituation(missingDates(op));
      if (!groups.length) { v.appendChild(h('p', { class: 'empty', text: 'Toutes les situations de cette opération ont une date de réception.' })); return; }
      v.appendChild(h('div', { class: 'sec' }, h('p', { class: 'intro', text: 'La date de réception rattache les paiements d’une situation à un mois du tableau de bord.' })));
      groups.forEach(g => {
        const proposed = dateFromFileName(g.rows[0].Source_PDF);
        const input = h('input', { type: 'date', class: 'inp', value: proposed ? U.serialToISO(proposed) : '', 'aria-label': 'Date de réception' });
        const ents = U.uniq(g.rows.map(r => String(r.entreprise || '?')));
        const sits = U.uniq(g.rows.map(r => U.display(r['N°_Situation'], 'int'))).filter(Boolean);
        v.appendChild(h('div', { class: 'sec' },
          h('h3', { class: 'wrap', text: g.label }),
          h('p', { class: 'hint', text: [ents.join(', '), sits.length ? 'situation ' + sits.join(' et ') : '', plural(g.rows.length, 'ligne')].filter(Boolean).join(', ') }),
          h('div', { class: 'date-row' }, input, btn('Enregistrer', () => saveDate(g, input.value), 'primary')),
          proposed ? h('p', { class: 'hint', text: 'Date proposée d’après le nom du fichier : à vérifier.' }) : null));
      });
    };
    render();
    $('view').scrollTop = 0;
  }
  async function saveDate(g, iso) {
    const serial = U.isoToSerial(iso);
    if (!serial) { toast('Indiquez une date.', 'err'); return; }
    S.lastWrite = Date.now();
    const res = await busy(() => X.updateRows(T.paiements, g.rows.map(r => ({ base: r._base, hint: r._i, changes: { 'Date_Réception': serial } }))), 'Enregistrement');
    if (!res) return;
    await busy(load);
    const left = missingDates(S.op).length;
    if (res.status === 'changed') toast('Ces lignes ont été modifiées entre-temps : rechargez et recommencez.', 'err');
    else toast(`Date enregistrée : paiements rattachés à ${U.monthShort(U.monthFromSerial(serial))}.`);
    if (!left) { S.view = 'list'; }
    render();
  }

  /* ---------- Référentiel : lots et entreprises de l'opération ---------- */
  const REF = {
    lot: {
      table: T.marches, name: 'Denomination_Lot', label: 'lot', defs: () => C.lot,
      text: ['Operation', 'Denomination_Lot', 'Type de révision', 'MOIS DE REFERENCE', 'Indice 1 de révision BT', 'Indice 2 de révision BT']
    },
    entreprise: {
      table: T.entreprises, name: 'Entreprise', label: 'entreprise', defs: () => C.entreprise,
      text: ['Operation', 'Entreprise', 'Denomination_Lot', 'Nature des prestations ST', 'Type', 'Mandataire', 'Autoliquidation (OUI/NON)', 'Avance', 'RG (OUI/NON)']
    }
  };
  const BASE_COLS = ['Montant base HT TVA 5,5%', 'Montant base HT TVA 10%', 'Montant base HT TVA 20%'];
  const baseHT = r => BASE_COLS.reduce((a, c) => a + U.num(r[c]), 0);

  function viewReferentiel(v) {
    if (S.op) {
      const lots = records(T.marches).filter(r => U.same(r.Operation, S.op))
        .sort((a, b) => String(a.Denomination_Lot).localeCompare(String(b.Denomination_Lot), 'fr', { numeric: true }));
      v.appendChild(h('div', { class: 'bar' }, h('span', { class: 'bar-title' }, 'Lots', h('span', { class: 'count', text: lots.length || '' })), btn('Ajouter un lot', () => openRef('lot'), 'small')));
      if (!lots.length) v.appendChild(h('p', { class: 'empty', text: 'Aucun lot pour cette opération.' }));
      lots.forEach(r => v.appendChild(h('button', { type: 'button', class: 'item', on: { click: () => openRef('lot', null, r) } },
        h('span', { class: 'lot-n', text: lotParts(r.Denomination_Lot).n || '–' }),
        h('span', { class: 'item-main' }, h('span', { class: 'item-name', text: lotParts(r.Denomination_Lot).name }), h('span', { class: 'item-meta', text: r['Type de révision'] || '' })),
        h('span', { class: 'item-amount num' }, U.fmtMoney(U.round2(baseHT(r))), h('span', { class: 'unit', text: 'HT' })))));

      const ents = records(T.entreprises).filter(r => U.same(r.Operation, S.op));
      v.appendChild(h('div', { class: 'bar bar-sep' }, h('span', { class: 'bar-title' }, 'Entreprises', h('span', { class: 'count', text: ents.length || '' })), btn('Ajouter une entreprise', () => openRef('entreprise'), 'small')));
      if (!ents.length) v.appendChild(h('p', { class: 'empty', text: 'Aucune entreprise pour cette opération.' }));
      const byLot = {};
      ents.forEach(r => { (byLot[r.Denomination_Lot || ''] = byLot[r.Denomination_Lot || ''] || []).push(r); });
      Object.keys(byLot).sort((a, b) => a.localeCompare(b, 'fr', { numeric: true })).forEach(lot => {
        v.appendChild(lotHead(lot));
        // Chaque mandataire suivi de ses sous-traitants
        const mandOf = r => String(r.Type === 'Sous-traitant' ? r.Mandataire : r.Entreprise);
        byLot[lot].sort((x, y) => mandOf(x).localeCompare(mandOf(y), 'fr') || (x.Type === 'Sous-traitant') - (y.Type === 'Sous-traitant') || String(x.Entreprise).localeCompare(String(y.Entreprise), 'fr'))
          .forEach(r => v.appendChild(h('button', { type: 'button', class: 'item' + (r.Type === 'Sous-traitant' ? ' st' : ''), on: { click: () => openRef('entreprise', null, r) } },
            h('span', { class: 'item-main' }, h('span', { class: 'item-name', text: r.Entreprise || '?' }),
              h('span', { class: 'item-meta', text: r.Type === 'Sous-traitant' ? [r['Nature des prestations ST'] || 'Sous-traitant', U.same(r['Autoliquidation (OUI/NON)'], 'OUI') ? 'autoliquidation' : ''].filter(Boolean).join(', ') : (r.Type || '') })),
            h('span', { class: 'item-amount num' }, U.fmtMoney(U.round2(baseHT(r))), h('span', { class: 'unit', text: 'HT' })))));
      });
    } else {
      v.appendChild(h('p', { class: 'empty', text: 'Ouvrez l’onglet d’une opération pour voir ses lots et ses entreprises.' }));
    }
    v.appendChild(h('div', { class: 'sec sec-end' }, btn('Ajouter une opération', () => openRef('operation'), 'choice')));
  }

  /* Formulaire d'ajout (rec absent) ou de modification (rec) d'un lot, d'une entreprise ; ajout d'une opération. */
  function openRef(kind, preset, rec) {
    const isEdit = !!rec;
    S.view = 'form';
    S.viewFn = function (v) {
      const titles = { operation: 'Nouvelle opération', lot: 'Nouveau lot', entreprise: 'Nouvelle entreprise' };
      v.appendChild(head(isEdit ? String(rec[REF[kind].name] || '') : titles[kind],
        isEdit ? (kind === 'entreprise' ? (rec.Denomination_Lot || '') : (rec['Type de révision'] || '')) : ''));
      let values;
      if (isEdit) { values = Object.assign({}, rec._base); }
      else {
        values = Object.assign({}, preset || {});
        if (kind === 'lot') Object.assign(values, { Operation: values.Operation || S.op, 'Type de révision': 'Révision simple', 'Indice 1 coefficient': 1 });
        if (kind === 'entreprise') Object.assign(values, { Operation: values.Operation || S.op });
      }
      const status = h('span', { class: 'foot-text' });
      let saveBtn = null;
      const F = makeForm(values, isEdit ? rec._base : null, (col, final) => {
        if (kind === 'entreprise' && col === 'Type' && values.Type === 'Sous-traitant' && U.isBlank(values['Autoliquidation (OUI/NON)'])) {
          values['Autoliquidation (OUI/NON)'] = 'OUI';
        }
        if (final) F.refresh();
        if (isEdit) { const n = Object.keys(F.changes()).length; status.textContent = n ? plural(n, 'modification') : ''; saveBtn.disabled = n === 0; }
      });
      S.form = F;
      const sec = h('div', { class: 'sec' });
      if (kind === 'operation') {
        sec.appendChild(F.field({ col: 'Nom', label: 'Nom de l’opération', type: 'text', required: true, placeholder: 'VILLE-PROJET' }));
        sec.appendChild(h('p', { class: 'hint', text: 'Écrit comme au début des noms de fichiers des situations. L’opération est ajoutée à la liste reconnue par l’extraction. Nommez son onglet de la même façon (ou copiez l’onglet d’une autre opération) pour que le panneau la reconnaisse.' }));
      } else {
        if (!isEdit) sec.appendChild(F.field({ col: 'Operation', label: 'Opération', type: 'select', options: operations(), required: true }));
        let grid = null, gname = null;
        REF[kind].defs().forEach(d => {
          if (isEdit && !has(REF[kind].table, d.col)) return;
          if (d.group) {
            if (gname !== d.group) { grid = h('div', { class: 'grid3' }); sec.appendChild(grid); gname = d.group; }
            grid.appendChild(F.field(d));
          } else { gname = null; sec.appendChild(F.field(d)); }
        });
      }
      v.appendChild(sec);
      if (isEdit) {
        saveBtn = btn('Enregistrer', () => saveRef(kind, rec, F), 'primary');
        saveBtn.disabled = true;
        v.appendChild(h('div', { class: 'foot' }, btn('Supprimer', () => deleteRef(kind, rec), 'danger-text'), status, saveBtn));
      } else {
        v.appendChild(h('div', { class: 'foot' }, status, btn('Ajouter', () => createRef(kind, F), 'primary')));
      }
      F.refresh();
    };
    render();
    $('view').scrollTop = 0;
  }

  async function createRef(kind, F) {
    const pb = F.problems();
    if (pb.length) { toast(pb[0], 'err'); return; }
    const v = F.changes();
    let table, obj, text;
    if (kind === 'operation') {
      const name = String(v.Nom || '').trim().toUpperCase().replace(/\s+/g, '-');
      if (operations().some(o => U.same(o, name))) { toast('Cette opération existe déjà.', 'err'); return; }
      table = T.operations; obj = { 'Nom des opérations autorisées': name }; text = Object.keys(obj);
    } else {
      if (duplicate(kind, v)) { toast(kind === 'lot' ? 'Ce lot existe déjà pour cette opération.' : 'Cette entreprise est déjà déclarée sur ce lot.', 'err'); return; }
      table = REF[kind].table; obj = v; text = REF[kind].text;
      if (kind === 'lot') BASE_COLS.forEach(c => { if (!(c in obj)) obj[c] = 0; });
    }
    if (!S.t[table]) { toast(`Table ${table} introuvable.`, 'err'); return; }
    S.lastWrite = Date.now();
    const res = await busy(() => X.addRow(table, obj, text), 'Ajout');
    if (!res) return;
    await busy(load);
    S.form = null;
    if (kind === 'operation') {
      toast(`Opération ${obj['Nom des opérations autorisées']} ajoutée.`);
      openRef('lot', { Operation: obj['Nom des opérations autorisées'] });
      return;
    }
    S.view = 'list'; render();
    toast(kind === 'lot' ? 'Lot ajouté.' : 'Entreprise ajoutée.');
  }

  function duplicate(kind, v, except) {
    if (kind === 'lot') return records(T.marches).some(r => r._i !== except && U.same(r.Operation, v.Operation) && U.same(r.Denomination_Lot, v.Denomination_Lot));
    return records(T.entreprises).some(r => r._i !== except && U.same(r.Operation, v.Operation) && U.same(r.Entreprise, v.Entreprise)
      && U.same(r.Denomination_Lot, v.Denomination_Lot) && U.same(r.Type, v.Type));
  }

  /* Où un nom de lot ou d'entreprise est-il utilisé dans l'opération ? */
  function usages(kind, op, name, exceptRow) {
    const count = (table, opCol, cols, skip) => records(table).filter(r => r._i !== skip && U.same(r[opCol], op))
      .reduce((n, r) => n + cols.filter(c => U.same(r[c], name)).length, 0);
    const list = kind === 'lot' ? [
      { table: T.entreprises, opCol: 'Operation', cols: ['Denomination_Lot'], label: n => plural(n, 'entreprise') + ' du référentiel' },
      { table: T.paiements, opCol: 'Opération', cols: ['lot'], label: n => plural(n, 'ligne') + ' de paiement' },
      { table: T.avancement, opCol: 'Opération', cols: ['Lot'], label: n => plural(n, 'ligne') + ' d’avancement' }
    ] : [
      { table: T.entreprises, opCol: 'Operation', cols: ['Entreprise', 'Mandataire'], skip: exceptRow, label: n => plural(n, 'autre ligne', 'autres lignes') + ' du référentiel des entreprises' },
      { table: T.paiements, opCol: 'Opération', cols: ['entreprise', 'mandataire'], label: n => plural(n, 'ligne') + ' de paiement' }
    ];
    return list.map(u => Object.assign(u, { n: S.t[u.table] ? count(u.table, u.opCol, u.cols, u.skip) : 0 })).filter(u => u.n > 0);
  }

  async function saveRef(kind, rec, F) {
    const pb = F.problems();
    if (pb.length) { toast(pb[0], 'err'); return; }
    const ch = F.changes();
    // Une entreprise qui devient mandataire n'a plus de mandataire ni d'autoliquidation
    if (kind === 'entreprise' && F.values.Type === 'Mandataire') {
      ['Mandataire', 'Autoliquidation (OUI/NON)'].forEach(c => { if (!U.isBlank(rec._base[c])) ch[c] = ''; });
    }
    if (!Object.keys(ch).length) return;
    const R = REF[kind];
    const after = Object.assign({}, rec._base, ch);
    if (duplicate(kind, after, rec._i)) { toast(kind === 'lot' ? 'Un lot porte déjà ce nom dans cette opération.' : 'Cette entreprise est déjà déclarée sur ce lot.', 'err'); return; }
    // Renommage : proposer de reporter le nouveau nom là où l'ancien est utilisé
    let rename = null;
    const from = rec._base[R.name], to = ch[R.name];
    if (to !== undefined && !U.isBlank(from)) {
      const uses = usages(kind, rec.Operation, from, rec._i);
      if (uses.length) {
        const choice = await ask(`Renommer « ${from} » partout ?`, h('div', {},
          h('p', { text: `Ce nom est aussi utilisé dans :` }),
          h('ul', {}, uses.map(u => h('li', { text: u.label(u.n) }))),
          h('p', { text: 'Sans report, ces lignes ne seront plus rattachées dans le tableau de bord.' })),
        [{ label: 'Annuler', value: null, cls: 'ghost' }, { label: 'Ici seulement', value: 'one' }, { label: 'Renommer partout', value: 'all', cls: 'primary' }]);
        if (!choice) return;
        if (choice === 'all') rename = uses.map(u => ({ table: u.table, filterCol: u.opCol, filterVal: rec.Operation, cols: u.cols, from, to }));
      }
    }
    S.lastWrite = Date.now();
    const res = await busy(async () => {
      const r = await X.updateRows(R.table, [{ base: rec._base, hint: rec._i, changes: ch }], R.text);
      if (r.status === 'ok' && rename) r.renamed = await X.replaceValues(rename);
      return r;
    }, 'Enregistrement');
    if (!res) return;
    await done(res.status === 'changed'
      ? ['Cette ligne a été modifiée entre-temps par quelqu’un d’autre : rien n’a été enregistré.', 'err']
      : [res.renamed ? `Enregistré, et nom remplacé dans ${plural(res.renamed, 'autre cellule', 'autres cellules')}.` : 'Modifications enregistrées.']);
  }

  async function deleteRef(kind, rec) {
    const R = REF[kind];
    const name = rec._base[R.name];
    const uses = usages(kind, rec.Operation, name, rec._i);
    const what = kind === 'lot' ? `le lot « ${name} »` : `l’entreprise « ${name} » (${rec.Denomination_Lot || 'sans lot'})`;
    const ok = await ask(kind === 'lot' ? 'Supprimer ce lot ?' : 'Supprimer cette entreprise ?', h('div', {},
      h('p', { text: `Supprimer ${what} de l’opération ${rec.Operation} ?` }),
      uses.length ? [h('p', { text: 'Ce nom est encore utilisé dans :' }), h('ul', {}, uses.map(u => h('li', { text: u.label(u.n) }))),
        h('p', { text: 'Ces lignes ne sont pas supprimées, mais elles risquent de ne plus apparaître dans le tableau de bord.' })] : null),
    [{ label: 'Annuler', value: false, cls: 'ghost' }, { label: 'Supprimer', value: true, cls: 'danger' }]);
    if (!ok) return;
    S.lastWrite = Date.now();
    const res = await busy(() => X.deleteRow(R.table, { base: rec._base, hint: rec._i }), 'Suppression');
    if (!res) return;
    await done(res.status === 'changed'
      ? ['Cette ligne a été modifiée entre-temps par quelqu’un d’autre : rien n’a été supprimé.', 'err']
      : [kind === 'lot' ? 'Lot supprimé.' : 'Entreprise supprimée.']);
  }

  /* ---------- Suivi d'Excel ---------- */
  /* Onglet activé ou cellule modifiée : relire l'opération et le mois de l'onglet actif.
   * Pendant une saisie, la fiche reste ouverte ; le changement est appliqué en la quittant. */
  async function refreshContext() {
    if (S.view === 'form') { S.ctxStale = true; return; }
    let c;
    try { c = await X.readContext(); } catch (e) { return; }
    const before = S.op + '|' + U.monthKey(S.mois);
    applyContext(c);
    if (before !== S.op + '|' + U.monthKey(S.mois)) { S.view = 'list'; render(); }
  }
  const onContextChange = U.debounce(refreshContext, 350);
  /* Une table a été modifiée par quelqu'un d'autre (co-édition, extraction) : relire. */
  const onTableChange = U.debounce(async () => {
    if (Date.now() - S.lastWrite < 3000) return;
    if (S.view === 'form') return;               // la fiche ouverte garde ses valeurs ; relecture à l'enregistrement
    try { await load(); } catch (e) { return; }
    render();
  }, 800);

  Hepi.start = async function () {
    document.querySelectorAll('.tab').forEach(t => t.addEventListener('click', async () => {
      if (!(await leave())) return;
      S.tab = t.dataset.tab; render();
    }));
    $('ctx-mois').addEventListener('change', e => { S.mois = e.target.value; render(); });
    $('refresh').addEventListener('click', async () => { if (!(await leave())) return; await busy(load, 'Lecture'); render(); });
    const ok = await busy(async () => { await load(); return true; }, 'Lecture');
    if (!ok) return;
    render();
    X.watch([T.paiements, T.marches, T.entreprises], onContextChange, onTableChange).catch(e => console.warn(e));
  };
})();
