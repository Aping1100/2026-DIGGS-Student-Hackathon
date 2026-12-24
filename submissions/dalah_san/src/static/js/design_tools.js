/*
 * Design tools: Retaining Wall, Pile Foundation, Supported Wall, Cantilever Excavation, Knowledge Base.
 * One result window shows checks, figures and tables on the page; Excel is an optional download.
 */
(function () {
    'use strict';

    const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const byId = (id) => document.getElementById(id);

    // kind: [metric label, imperial label, metric -> imperial]
    const UNITS = {
        length: ['m', 'ft', 3.280839895], settlement: ['mm', 'in', 1 / 25.4], gamma: ['kN/m³', 'pcf', 6.365880354],
        stress: ['kPa', 'ksf', 1 / 47.88025898], force: ['kN', 'kip', 1 / 4.4482216153], moment: ['kN·m', 'kip·ft', 0.7375621493],
        modulus: ['GPa', 'ksi', 145.0377377], steel: ['MPa', 'ksi', 0.1450377377], nh: ['kN/m³', 'pci', 0.0036839606],
        angle: ['°', '°', 1], none: ['', '', 1],
    };
    const tidy = (v) => String(Number(Number(v).toPrecision(4)));

    /* ------------------------------------------------------------------ results */
    function figureHtml(f) {
        return `<figure class="dt-figure"><figcaption>${esc(f.title)}</figcaption>
            <a href="${esc(f.image)}" download="${esc(f.title)}.png" title="Click to save this figure"><img src="${esc(f.image)}" alt="${esc(f.title)}"></a>
            ${f.note ? `<p>${esc(f.note)}</p>` : ''}</figure>`;
    }
    const figuresHtml = (figures) => (figures && figures.length ? `<section class="dt-block"><h4>Figures</h4>${figures.map(figureHtml).join('')}</section>` : '');
    const tableHtml = (head, rows) => `<div class="dt-scroll"><table class="dt-table"><thead><tr>${head.map((h) => `<th>${esc(h)}</th>`).join('')}</tr></thead>
        <tbody>${rows.map((r) => `<tr>${r.map((c) => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
    const listHtml = (items) => `<ul>${items.map((t) => `<li>${esc(t)}</li>`).join('')}</ul>`;

    const basisHtml = (r) => (r.basis && r.basis.length ? `<section class="dt-block"><h4>Code basis</h4>
        ${tableHtml(['Item', 'Requirement', 'Source', 'Type'], r.basis.map((b) => [b.item, b.requirement, b.source, b.kind]))}<p>${esc(r.basis_note)}</p></section>` : '');

    function reportHtml(r) {
        const cls = { OK: 'ok', NG: 'ng' };
        const checks = r.checks.map((c) => `<tr><td>${esc(c.label)}<small>${esc(c.detail)}</small></td><td>${esc(c.value)}</td><td>${esc(c.required)}</td>
            <td><span class="dt-status ${cls[c.status] || 'na'}">${esc(c.status)}</span></td></tr>`).join('');
        const values = r.values.map((v) => `<div class="dt-value"><span>${esc(v.label)}</span><strong>${esc(v.value)}</strong><small>${esc(v.detail)}</small></div>`).join('');
        return `
            <section class="dt-block"><h4>Checks</h4><div class="dt-scroll"><table class="dt-table dt-checks">
                <thead><tr><th>Check</th><th>Result</th><th>Required</th><th>Status</th></tr></thead><tbody>${checks}</tbody></table></div></section>
            ${basisHtml(r)}
            ${r.warnings.length ? `<section class="dt-block dt-warning"><h4>Please note</h4>${listHtml(r.warnings)}</section>` : ''}
            ${figuresHtml(r.figures)}
            <section class="dt-block"><h4>Key results</h4><div class="dt-values">${values}</div></section>
            <section class="dt-block"><h4>Details</h4>
                ${r.tables.map((t) => `<details><summary>${esc(t.title)}</summary>${t.note ? `<p>${esc(t.note)}</p>` : ''}${tableHtml(t.columns, t.rows)}</details>`).join('')}
                <details><summary>Assumptions</summary>${listHtml(r.notes)}</details>
                <details><summary>Methods and references</summary>${r.references.map(entryHtml).join('')}</details>
            </section>`;
    }

    function resultWindow() {
        let box = byId('design-result-modal');
        if (box) return box;
        box = document.createElement('div');
        box.id = 'design-result-modal';
        box.className = 'modal-overlay';
        box.style.display = 'none';
        box.innerHTML = `<div class="dt-window" role="dialog" aria-modal="true" aria-labelledby="dt-title">
            <div class="dt-head"><h3 id="dt-title"></h3><button type="button" class="dt-close" aria-label="Close">×</button></div>
            <div class="dt-body"></div>
            <div class="dt-foot"><button type="button" class="dt-download">Download Excel</button></div></div>`;
        document.body.appendChild(box);
        const close = () => { box.style.display = 'none'; };
        box.addEventListener('click', (e) => { if (e.target === box) close(); });
        box.querySelector('.dt-close').addEventListener('click', close);
        box.addEventListener('toggle', (e) => { if (e.target.open) typeset(e.target); }, true);
        document.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });
        return box;
    }

    async function post(url, payload) {
        return fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    }

    let runNumber = 0;
    async function run(tool, title, payload) {
        const box = resultWindow();
        const body = box.querySelector('.dt-body');
        const button = box.querySelector('.dt-download');
        const mine = ++runNumber;
        box.querySelector('h3').textContent = title;
        body.innerHTML = '<p class="dt-wait">Calculating and drawing figures…</p>';
        button.hidden = true;
        box.style.display = 'flex';
        try {
            const res = await post(`/api/design/${tool}/calculate`, payload);
            const data = await res.json();
            if (mine !== runNumber) return;
            if (data.status !== 'success') throw new Error(data.message || 'Calculation failed');
            body.innerHTML = reportHtml(data);
            body.scrollTop = 0;
            button.hidden = false;
            button.onclick = () => download(tool, payload, button);
        } catch (err) {
            if (mine === runNumber) body.innerHTML = `<div class="dt-block dt-error"><h4>Could not calculate</h4><p>${esc(err.message)}</p></div>`;
        }
    }

    async function download(tool, payload, button) {
        button.disabled = true;
        button.textContent = 'Preparing Excel…';
        try {
            const res = await post(`/api/design/${tool}/export-excel`, payload);
            if (!res.ok) throw new Error((await res.json().catch(() => ({}))).message || 'Export failed');
            const name = /filename="?([^";]+)/.exec(res.headers.get('Content-Disposition') || '');
            const a = document.createElement('a');
            a.href = URL.createObjectURL(await res.blob());
            a.download = name ? name[1] : 'Report.xlsx';
            a.click();
            setTimeout(() => URL.revokeObjectURL(a.href), 10000);
        } catch (err) {
            alert(err.message);
        } finally {
            button.disabled = false;
            button.textContent = 'Download Excel';
        }
    }

    /* ------------------------------------------------------------------ forms built from a description */
    const FORMS = {
        'retaining-wall': {
            page: 'retaining-wall-page', title: 'Retaining Wall', note: 'Concrete cantilever wall: overturning, sliding and bearing, with optional water and earthquake.',
            sections: [
                ['Earth pressure', [
                    ['pressure_method', 'Method for the checks (all methods are compared)', null, 'Rankine', [['Rankine', 'Rankine'], ['Coulomb', 'Coulomb'], ['Caquot-Kerisel', 'Caquot-Kerisel (log spiral)'], ['At-rest', 'At-rest K0 (wall cannot move)'], ['IBC active', 'IBC table, active'], ['IBC at-rest', 'IBC table, at-rest']]],
                    ['delta_ratio', "Wall friction δ/φ' (Coulomb, Caquot-Kerisel)", 'none', 0.667], ['ocr', 'Overconsolidation ratio OCR (at-rest)', 'none', 1],
                    ['soil_class', 'Backfill class for the IBC table', null, '', [['', 'Not given'], ...['GW', 'GP', 'GM', 'GC', 'SW', 'SP', 'SM', 'SM-SC', 'SC', 'ML', 'ML-CL', 'CL'].map((c) => [c, c])]]]],
                ['Wall size', [
                    ['stem_height', 'Stem height (above base)', 'length', 6], ['stem_top', 'Stem thickness, top', 'length', 0.5], ['stem_bottom', 'Stem thickness, bottom', 'length', 0.7],
                    ['base_thickness', 'Base thickness', 'length', 0.7], ['toe', 'Toe length', 'length', 0.7], ['heel', 'Heel length', 'length', 3.2],
                    ['embedment', 'Soil depth in front, D', 'length', 1.5], ['gamma_c', 'Concrete unit weight', 'gamma', 23.6]]],
                ['Soil behind the wall', [
                    ['backfill_slope', 'Backfill slope', 'angle', 0], ['gamma1', 'Unit weight γ', 'gamma', 18], ['gamma1_sat', 'Saturated unit weight', 'gamma', 20], ['phi1', "Friction angle φ'", 'angle', 30],
                    ['surcharge', 'Surcharge q', 'stress', 10], ['water_depth', 'Water depth below top (blank = none)', 'length', '']]],
                ['Soil under the base', [
                    ['foundation', 'Foundation', null, 'soil', [['soil', 'Soil'], ['rock', 'Rock']]], ['gamma2', 'Unit weight γ', 'gamma', 19], ['phi2', "Friction angle φ'", 'angle', 20], ['c2', "Cohesion c'", 'stress', 40],
                    ['k1', 'Base friction k1 (δ = k1·φ)', 'none', 0.667], ['k2', 'Base adhesion k2 (ca = k2·c)', 'none', 0.667], ['passive_fraction', 'Passive pressure counted (0 to 1)', 'none', 0]]],
                ['Earthquake and safety factors', [
                    ['kh', 'Horizontal coefficient kh (full value; the tool applies 0.7)', 'none', 0], ['kv', 'Vertical coefficient kv', 'none', 0],
                    ['fs_overturning', 'Required FS, overturning (IBC: 1.5 or more)', 'none', 1.5], ['fs_sliding', 'Required FS, sliding (IBC: 1.5 or more)', 'none', 1.5], ['fs_bearing', 'Required FS, bearing', 'none', 3]]],
            ],
        },
        'pile-foundation': {
            page: 'pile-foundation-page', title: 'Pile Foundation', note: 'Single pile and group: compression, uplift, settlement, downdrag and lateral load.',
            sections: [
                ['Pile', [
                    ['shape', 'Section', null, 'circular', [['circular', 'Circular, solid'], ['square', 'Square, solid'], ['pipe', 'Steel pipe'], ['h', 'Steel H']]],
                    ['install', 'Installation', null, 'bored', [['driven-high', 'Driven, large displacement'], ['driven-low', 'Driven, small displacement'], ['bored', 'Bored / drilled']]],
                    ['diameter', 'Diameter / width', 'length', 0.8], ['flange', 'H flange width', 'length', 0.3, null, { shape: ['h'] }], ['thickness', 'Steel thickness', 'settlement', 12, null, { shape: ['pipe', 'h'] }],
                    ['length', 'Pile length', 'length', 22], ['head_depth', 'Pile head depth', 'length', 0], ['modulus', 'Pile modulus E (blank = usual value)', 'modulus', '']]],
                ['Loads per pile', [
                    ['load', 'Compression', 'force', 750], ['uplift', 'Uplift', 'force', 0], ['fs', 'Required FS, compression (IBC: 2 or more)', 'none', 3.5],
                    ['load_test', 'Load tested on site', null, 'false', [['false', 'No, by analysis'], ['true', 'Yes']]], ['uplift_type', 'Uplift comes from', null, 'sustained', [['sustained', 'Sustained load'], ['transient', 'Wind or earthquake']]],
                    ['seasonal_depth', 'Ignore shaft above this depth in uplift', 'length', 0]]],
                ['Pile group', [['n1', 'Piles in a row', 'none', 3], ['n2', 'Number of rows', 'none', 3], ['spacing', 'Spacing, centre to centre', 'length', 2.4]]],
                ['Method', [
                    ['clay_method', 'Clay shaft method', null, 'alpha', [['alpha', 'α method (Su)'], ['beta', "β method (φ', OCR)"], ['lambda', 'λ method']]],
                    ['delta_ratio', "Sand δ/φ'", 'none', 0.7], ['k_sand', 'Sand K (blank = by installation)', 'none', ''], ['water_depth', 'Water table depth (blank = none)', 'length', 3],
                    ['critical_depth', 'Constant sand friction below 15 D', null, 'true', [['true', 'Yes'], ['false', 'No']]]]],
                ['Settlement (optional)', [['soil_modulus', 'Soil modulus Es (blank = skip)', 'steel', 30], ['poisson', "Soil Poisson's ratio", 'none', 0.35], ['xi', 'Shaft load shape factor ξ', 'none', 0.6]]],
                ['Lateral load (optional)', [
                    ['lateral', 'Lateral load (0 = skip)', 'force', 0], ['lateral_height', 'Load height above ground', 'length', 0], ['head_fixity', 'Pile head', null, 'free', [['free', 'Free'], ['fixed', 'Fixed in cap']]],
                    ['yield_moment', 'Pile yield moment My', 'moment', ''], ['lateral_modulus', 'Soil modulus: nh (sand) or K (clay)', 'nh', ''], ['fs_lateral', 'Required lateral FS (IBC: 2 or more)', 'none', 2.5]]],
                ['Downdrag (optional)', [
                    ['downdrag', 'Settling soil drags the pile down', null, 'false', [['false', 'No'], ['true', 'Yes']]], ['dd_top', 'Top of settling soil', 'length', 0, null, { downdrag: ['true'] }],
                    ['dd_bottom', 'Bottom of settling soil', 'length', 8, null, { downdrag: ['true'] }], ['dd_beta', "Drag factor β (drag = β·σ'v)", 'none', 0.25, null, { downdrag: ['true'] }],
                    ['dd_support', 'Pile support', null, 'end', [['end', 'End bearing'], ['friction', 'Friction (floating)']], { downdrag: ['true'] }]]],
            ],
            layers: {
                columns: [['code', 'Layer', null, 'text'], ['type', 'Drainage', null, 'type'], ['bottom', 'Bottom depth', 'length'], ['gamma', 'γ', 'gamma'], ['phi', "φ'", 'angle'], ['su', 'Su', 'stress'], ['ocr', 'OCR', 'none']],
                rows: [['CL', 'U', 8, 18, 28, 35, 1.5], ['SM', 'D', 15, 19, 32, '', ''], ['CL', 'U', 20, 18.5, 30, 80, 2], ['GP', 'D', 35, 20, 36, '', '']],
            },
        },
    };

    function fieldHtml(tool, [key, label, kind, def, options, showIf]) {
        const id = `dt-${tool}-${key}`;
        const input = options
            ? `<select id="${id}" data-key="${key}">${options.map(([v, t]) => `<option value="${v}"${v === def ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select>`
            : `<input type="number" step="any" id="${id}" data-key="${key}" data-kind="${kind}" value="${def}">`;
        const unit = options ? '' : `<span class="dt-unit" data-unit="${kind}">${UNITS[kind][0]}</span>`;
        return `<div class="dt-field"${showIf ? ` data-show='${JSON.stringify(showIf)}'` : ''}><label for="${id}">${esc(label)}</label><div>${input}${unit}</div></div>`;
    }

    function layerRow(columns, values) {
        const cells = columns.map(([key, label, kind, type], i) => {
            const v = values[i] ?? '';
            if (type === 'type') return `<td><select data-key="type" aria-label="${label}"><option value="D"${v === 'D' ? ' selected' : ''}>D (sand)</option><option value="U"${v === 'U' ? ' selected' : ''}>U (clay)</option></select></td>`;
            if (type === 'text') return `<td><input type="text" maxlength="20" data-key="${key}" aria-label="${label}" value="${esc(v)}"></td>`;
            return `<td><input type="number" step="any" data-key="${key}" data-kind="${kind}" aria-label="${esc(label)}" value="${v}"></td>`;
        });
        return `<tr>${cells.join('')}<td><button type="button" class="dt-small" data-act="remove" aria-label="Remove layer">×</button></td></tr>`;
    }

    function buildForm(tool) {
        const form = FORMS[tool];
        const page = byId(form.page);
        if (!page) return;
        const layerCard = form.layers ? `<div class="card dt-card"><div class="section-header"><i class="material-icons">layers</i> Soil layers</div>
            <div class="dt-scroll"><table class="data-table dt-layers"><thead><tr>${form.layers.columns.map(([, l, k]) => `<th>${esc(l)}${k && UNITS[k][0] ? ` (<span data-unit="${k}">${UNITS[k][0]}</span>)` : ''}</th>`).join('')}<th></th></tr></thead>
            <tbody>${form.layers.rows.map((r) => layerRow(form.layers.columns, r)).join('')}</tbody></table></div>
            <button type="button" class="dt-small" data-act="add">+ Add layer</button>
            <p class="dt-hint">D (sand) uses φ'. U (clay) uses Su; the β method also needs φ' and OCR.</p></div>` : '';
        page.innerHTML = `<div class="header"><h2>${esc(form.title)}</h2></div><p class="dt-note">${esc(form.note)}</p>
            <div class="card dt-card dt-units"><strong>Unit system</strong>
                <label><input type="radio" name="dt-${tool}-units" value="metric" checked> Metric (m, kN, kPa)</label>
                <label><input type="radio" name="dt-${tool}-units" value="imperial"> Imperial (ft, kip, ksf)</label></div>
            <div class="dt-grid">${form.sections.map(([t, fields]) => `<div class="card dt-card"><div class="section-header">${esc(t)}</div>${fields.map((f) => fieldHtml(tool, f)).join('')}</div>`).join('')}</div>
            ${layerCard}
            <div class="dt-run"><button type="button" class="btn-run" data-act="run">Run Analysis and Preview</button><p class="dt-hint">Figures and results appear on this page. Excel is optional.</p></div>`;

        const refresh = () => page.querySelectorAll('[data-show]').forEach((el) => {
            const rule = JSON.parse(el.dataset.show);
            el.hidden = !Object.entries(rule).every(([k, ok]) => ok.includes(byId(`dt-${tool}-${k}`).value));
        });
        let units = 'metric';
        page.addEventListener('change', (e) => {
            if (e.target.name === `dt-${tool}-units`) {
                const next = e.target.value;
                page.querySelectorAll('input[data-kind]').forEach((el) => {
                    const f = UNITS[el.dataset.kind][2];
                    if (next !== units && f !== 1 && el.value !== '') el.value = tidy(next === 'imperial' ? el.value * f : el.value / f);
                });
                page.querySelectorAll('[data-unit]').forEach((el) => { el.textContent = UNITS[el.dataset.unit][next === 'imperial' ? 1 : 0]; });
                units = next;
            }
            refresh();
        });
        page.addEventListener('click', (e) => {
            const act = e.target.closest('[data-act]')?.dataset.act;
            const body = page.querySelector('.dt-layers tbody');
            if (act === 'remove' && body.rows.length > 1) e.target.closest('tr').remove();
            if (act === 'add') {
                const last = [...body.rows[body.rows.length - 1].querySelectorAll('[data-key]')].map((el) => el.value);
                last[2] = tidy(Number(last[2] || 0) + (units === 'imperial' ? 15 : 5));
                body.insertAdjacentHTML('beforeend', layerRow(form.layers.columns, last));
            }
            if (act === 'run') run(tool, form.title, collect());
        });
        const collect = () => {
            const data = { unit_system: units };
            page.querySelectorAll('.dt-field').forEach((el) => {
                if (el.hidden) return;
                const input = el.querySelector('[data-key]');
                data[input.dataset.key] = input.value;
            });
            if (form.layers) {
                data.layers = [...page.querySelectorAll('.dt-layers tbody tr')].map((tr) => Object.fromEntries([...tr.querySelectorAll('[data-key]')].map((el) => [el.dataset.key, el.value])));
            }
            return data;
        };
        refresh();
    }

    /* ------------------------------------------------------------------ deep excavation tabs */
    const FRACTIONS = { '1/3': 1 / 3, '1/2': 1 / 2, '2/3': 2 / 3 };
    const valueOf = (id) => byId(id)?.value ?? '';
    const ratioOf = (id) => FRACTIONS[valueOf(id)] ?? valueOf(id);
    const cell = (row, cls) => row?.querySelector(`.${cls}`)?.value ?? '';

    function wallPayload(p) {
        const water = document.querySelectorAll('#cantilever-layered-water-table-body tr');
        return {
            unit_system: document.querySelector(`input[name="${p}-unit-system"]:checked`)?.value || 'metric',
            de: valueOf(`${p}-de`), dl: valueOf(`${p}-dl`), dw_ret: valueOf(`${p}-dw-ret`), dw_exc: valueOf(`${p}-dw-exc`),
            ka_method: valueOf(`${p}-ka-method`), kp_method: valueOf(`${p}-kp-method`), delta_a: ratioOf(`${p}-delta-a-phi`), delta_p: ratioOf(`${p}-delta-p-phi`),
            water_mode: valueOf(`${p}-water-pressure-mode`),
            layers: [...document.querySelectorAll(`#${p}-stratigraphic-table-body tr`)].map((row, i) => {
                const w = p === 'cantilever' ? water[i] : row;
                return {
                    code: cell(row, `${p}-layer-code`), type: cell(row, `${p}-layer-type`), bottom: cell(row, `${p}-layer-depth`), gamma: cell(row, `${p}-layer-gamma`),
                    c: cell(row, `${p}-layer-c`), phi: cell(row, `${p}-layer-phi`), su: cell(row, `${p}-layer-su`),
                    dw_exc: cell(w, `${p}-dw-exc-layer`), dw_ret: cell(w, `${p}-dw-ret-layer`), seepage: cell(w, `${p}-seepage-mode`),
                };
            }),
        };
    }

    window.runCantileverAnalysis = function () {
        run('cantilever-excavation', 'Cantilever Excavation', {
            ...wallPayload('cantilever'), fs_required: valueOf('cantilever-fss-r'), surcharge_q: valueOf('cantilever-surcharge-q'), width: valueOf('cantilever-width'),
        });
    };

    window.runDiaphragmWallAnalysis = function () {
        const strips = document.querySelector('input[name="diaphragm-surcharge-mode"]:checked')?.value === 'sub';
        run('supported-wall', 'Supported Diaphragm Wall Depth', {
            ...wallPayload('diaphragm'), ds: valueOf('diaphragm-ds'), d1: valueOf('diaphragm-d1'), ocr: valueOf('diaphragm-ocr'), k0_clay: valueOf('diaphragm-k0-clay'), ms: valueOf('diaphragm-ms'), width: valueOf('diaphragm-width'), wall_type: valueOf('diaphragm-wall-type'),
            clay_method: valueOf('diaphragm-clay-method'), su_mode: valueOf('diaphragm-su-mode'), cw_c: ratioOf('diaphragm-cw-c'), cw_su: ratioOf('diaphragm-cw-su'),
            fss_required: valueOf('diaphragm-fss-r'), fsh_required: valueOf('diaphragm-fsh-r'),
            surcharge_q: strips ? 0 : valueOf('diaphragm-surcharge-q'), surcharge_sh: strips ? 0 : valueOf('diaphragm-surcharge-sh'),
            strips: strips ? [...document.querySelectorAll('#diaphragm-sub-table-body tr')].map((row) => ({
                z: cell(row, 'diaphragm-sub-z'), a: cell(row, 'diaphragm-sub-a'), b: cell(row, 'diaphragm-sub-b'), q: cell(row, 'diaphragm-sub-q'),
            })) : [],
        });
    };

    /* ------------------------------------------------------------------ knowledge base */
    function entryHtml(e) {
        return `<article class="dt-entry"><h5>${esc(e.title)}</h5><p>${esc(e.summary)}</p>
            ${e.formulas.length ? `<ul class="dt-formulas">${e.formulas.map((f, i) => `<li${e.tex && e.tex[i] ? ` data-tex="${esc(e.tex[i])}"` : ''}>${esc(f)}</li>`).join('')}</ul>` : ''}
            ${e.limits.length ? `<p class="dt-label">Limits</p>${listHtml(e.limits)}` : ''}<p class="dt-source">Source: ${esc(e.sources.join('; '))}</p></article>`;
    }

    // Turns the one-line formulas inside `box` into textbook layout. They stay as plain text if MathJax cannot load.
    function typeset(box, tries = 40) {
        const items = [...box.querySelectorAll('li[data-tex]')];
        if (!items.length || !box.isConnected) return;
        const mj = window.MathJax;
        if (!mj || !mj.typesetPromise) {
            if (tries) setTimeout(() => typeset(box, tries - 1), 250);
            return;
        }
        items.forEach((li) => {
            const t = li.dataset.tex;
            li.textContent = t.includes('\\(') ? t : `\\[${t}\\]`;  // a sentence marks its own math
            li.removeAttribute('data-tex');
        });
        mj.startup.promise.then(() => mj.typesetPromise(items)).catch((err) => console.error('Formula layout failed:', err));
    }

    let kbEntries = null;
    function showKb() {
        const words = byId('kb-search').value.trim().toLowerCase().split(/\s+/).filter(Boolean);
        const topic = byId('kb-topic').value;
        const hits = kbEntries.filter((e) => (!topic || e.topic === topic) && words.every((w) => JSON.stringify({ ...e, tex: null }).toLowerCase().includes(w)));
        byId('kb-list').innerHTML = hits.length ? hits.map(entryHtml).join('') : '<p class="dt-hint">Nothing found. Try another word.</p>';
        typeset(byId('kb-list'));
    }
    async function loadKb() {
        if (kbEntries) return;
        const page = byId('knowledge-base-page');
        page.innerHTML = `<div class="header"><h2>Knowledge Base</h2></div><p class="dt-note">Methods, formulas and limits used by the design tools.</p>
            <div class="card dt-card dt-units"><input type="search" id="kb-search" placeholder="Search" aria-label="Search"><select id="kb-topic" aria-label="Topic"><option value="">All topics</option></select></div>
            <div id="kb-list"><p class="dt-hint">Loading…</p></div>`;
        try {
            const data = await (await fetch('/api/kb')).json();
            kbEntries = data.entries;
            [...new Set(kbEntries.map((e) => e.topic))].forEach((t) => byId('kb-topic').add(new Option(t, t)));
            byId('kb-search').addEventListener('input', showKb);
            byId('kb-topic').addEventListener('change', showKb);
            showKb();
        } catch (err) {
            kbEntries = null;
            byId('kb-list').innerHTML = '<p class="dt-hint">The knowledge base could not be loaded. Please open this page again.</p>';
        }
    }

    // Replaces the soil layers of a form. Rows follow the columns of the form and use its current units.
    function setLayers(tool, rows) {
        byId(FORMS[tool].page).querySelector('.dt-layers tbody').innerHTML = rows.map((r) => layerRow(FORMS[tool].layers.columns, r)).join('');
    }

    window.designTools = { figuresHtml, loadKb, run, setLayers };
    document.addEventListener('DOMContentLoaded', () => Object.keys(FORMS).forEach(buildForm));
})();
