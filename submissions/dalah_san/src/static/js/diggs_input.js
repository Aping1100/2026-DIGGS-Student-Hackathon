/*
 * Soil data: typed by hand or read from a DIGGS file, on every tool that uses soil layers.
 * The server returns the layers of one borehole in SI units (routes/diggs_routes.py, /soil-layers).
 * Imported values go into the normal input boxes, so every value can still be changed by hand.
 */
(function () {
    'use strict';

    const byId = (id) => document.getElementById(id);
    const FT = 3.280839895, PCF = 6.365880354, KSF = 1 / 47.88025898;
    const tidy = (v, digits = 3) => (v === '' || v == null ? '' : String(Number(Number(v).toFixed(digits))));
    const unitsOf = (name) => document.querySelector(`input[name="${name}"]:checked`)?.value || 'metric';
    const factors = (units) => (units === 'imperial' ? { len: FT, gamma: PCF, stress: KSF } : { len: 1, gamma: 1, stress: 1 });

    /* ------------------------------------------------------------------ writing the layers into each tool */
    const wallRows = (layers) => layers.map((r) => ({
        code: r.code, type: r.type, depth: r.bottom, gamma: r.gamma, c: r.type === 'D' ? 0 : '', phi: r.phi ?? '', su: r.su ?? '', spt: r.n ?? '',
        dw_exc: '', dw_ret: '', seepage: '',
    }));

    function fillPile(layers) {
        const u = factors(unitsOf('dt-pile-foundation-units'));
        window.designTools.setLayers('pile-foundation', layers.map((r) => [r.code, r.type, tidy(r.bottom * u.len), tidy(r.gamma * u.gamma, 2), r.phi ?? '', tidy(r.su == null ? '' : r.su * u.stress), r.type === 'U' ? 1 : '', r.type === 'D' ? r.n ?? '' : '', '', '', '', '']));
        const notes = ['OCR of clay is entered as 1 (normally consolidated). Change it if you have consolidation tests.'];
        if (layers.some((r) => r.type === 'D' && r.n != null)) notes.push('N from the file was entered as N60. Correct it for the hammer energy if you know it.');
        if (layers.some((r) => r.type === 'U')) notes.push('Clay layers need Cc, Cr and e0 from consolidation tests for the settlement of the group. The β method also needs φ\' of the clay.');
        return notes;
    }

    function fillSupport(layers) {
        const u = factors(unitsOf('dt-support-design-units'));
        window.designTools.setLayers('support-design', layers.map((r) => [r.code, r.type, tidy(r.bottom * u.len), tidy(r.gamma * u.gamma, 2), r.type === 'D' ? r.phi ?? '' : '', r.type === 'U' && r.su ? tidy(r.su * u.stress) : '']));
        return ['Choose the ground at the bond length yourself: it is not read from the file.'];
    }

    function fillSlope(layers) {
        const u = factors(unitsOf('dt-slope-stability-units'));
        window.designTools.setLayers('slope-stability', layers.map((r) => [r.code, r.type, tidy(r.bottom * u.len), tidy(r.gamma * u.gamma, 2), r.type === 'D' ? r.phi ?? '' : '', r.type === 'D' ? 0 : '', r.type === 'U' && r.su ? tidy(r.su * u.stress) : '']));
        return ["Depths start at the crest: use a boring from the high side. Clay came in as undrained (Su); for the long-term case change it to D and enter φ' and c'."];
    }

    // N in a DIGGS file is the field value, so it is only a first estimate of N60.
    function fillSettlement(layers) {
        const u = factors(unitsOf('dt-foundation-settlement-units'));
        window.designTools.setLayers('foundation-settlement', layers.map((r) => [r.code, r.type, tidy(r.bottom * u.len), tidy(r.gamma * u.gamma, 2), r.type === 'D' ? r.n ?? '' : '',
            r.type === 'U' && r.su ? tidy(300 * r.su * (u.stress === 1 ? 0.001 : u.stress)) : '', '', '', '', '', '']));
        const notes = ['N from the file was entered as N60. Correct it for the hammer energy if you know it.'];
        if (layers.some((r) => r.type === 'D' && r.n == null)) notes.push('Some sand layers have no N value: type N60 or Es.');
        if (layers.some((r) => r.type === 'U')) notes.push('Clay layers need Cc, Cr, e0, OCR and cv from consolidation tests. Eu was estimated as 300·Su.');
        return notes;
    }

    function fillMovement(layers) {
        const u = factors(unitsOf('dt-excavation-movement-units'));
        const notes = layers.some((r) => r.su) ? ['Su of clay was estimated from SPT N (UFC 3-220-10). Check it against lab tests.'] : [];
        return notes.concat(window.designTools.fillMovementSoil(layers.map((r) => ({ type: r.type, bottom: r.bottom * u.len, gamma: r.gamma * u.gamma, su: r.su ? r.su * u.stress : 0 })), u.len !== 1));
    }

    // The borehole is taken to start at the top of the wall.
    function fillRetainingWall(layers) {
        const field = (key) => byId(`dt-retaining-wall-${key}`);
        const u = factors(unitsOf('dt-retaining-wall-units'));
        const set = (key, v) => { field(key).value = tidy(v); field(key).dispatchEvent(new Event('input', { bubbles: true })); }; // the event redraws the input diagram
        const H = (Number(field('stem_height').value) + Number(field('base_thickness').value)) / u.len;
        const behind = layers.filter((r) => r.top < H);
        const thick = (r) => Math.min(r.bottom, H) - r.top;
        const total = behind.reduce((sum, r) => sum + thick(r), 0);
        const notes = [`Soil behind the wall is the average of the top ${tidy(H * u.len, 2)} ${u.len === 1 ? 'm' : 'ft'} of the borehole. If you use new backfill, type its values instead.`];
        set('gamma1', behind.reduce((sum, r) => sum + r.gamma * thick(r), 0) / total * u.gamma);
        if (Number(field('gamma1_sat').value) < Number(field('gamma1').value)) field('gamma1_sat').value = field('gamma1').value;
        const sands = behind.filter((r) => r.phi != null);
        if (sands.length) set('phi1', Math.min(...sands.map((r) => r.phi)));
        else notes.push("All soil behind the wall is clay: φ' behind the wall was not changed. Please type it.");
        if (sands.length && sands.length < behind.length) notes.push("Some soil behind the wall is clay. φ' is the lowest value of the sand layers only.");
        const base = layers.find((r) => r.bottom > H + 1e-6);
        if (!base) {
            notes.push('The borehole ends above the base of the wall: soil under the base was not changed.');
            return notes;
        }
        set('gamma2', base.gamma * u.gamma);
        if (base.type === 'U') {
            set('phi2', 0);
            set('c2', (base.su ?? 0) * u.stress);
            notes.push(`The base rests on clay (${base.code}): φ' = 0 and c = Su, the short-term case.${base.su == null ? ' Su is missing: please type it.' : ''}`);
        } else {
            set('phi2', base.phi);
            set('c2', 0);
        }
        return notes;
    }

    // The borehole is taken to start at the ground in front of the MSE wall: only the soil under the base is read.
    function fillMse(layers) {
        const field = (key) => byId(`dt-mse-wall-${key}`);
        const u = factors(unitsOf('dt-mse-wall-units'));
        const set = (key, v) => { field(key).value = tidy(v); field(key).dispatchEvent(new Event('input', { bubbles: true })); };
        const D = Number(field('embedment').value) / u.len, base = layers.find((r) => r.bottom > D + 1e-6);
        if (!base) throw new Error('The borehole ends above the base of the wall. Choose a deeper one.');
        const clay = base.type === 'U';
        set('gamma_f', base.gamma * u.gamma);
        field('phi_f').value = clay ? 0 : base.phi ?? '';
        set('c_f', clay ? (base.su ?? 0) * u.stress : 0);
        const notes = [`Only the foundation soil was read: the layer at the base of the wall (${base.code}). Type the reinforced fill and the retained soil yourself.`];
        if (clay) notes.push(`The base rests on clay: φ' = 0 and c = Su, the short-term case.${base.su == null ? ' Su is missing: please type it.' : ''}`);
        else if (base.phi == null) notes.push("φ' of the foundation soil is missing: please type it.");
        if (layers.some((r) => r.type === 'U' && r.top > D && r.top < D + Number(field('length').value) / u.len)) notes.push('There is clay deeper below the base. Check bearing and settlement of that layer as well.');
        return notes;
    }

    function fillNails(layers) {
        const u = factors(unitsOf('dt-soil-nail-wall-units'));
        window.designTools.setLayers('soil-nail-wall', layers.map((r) => [r.code, r.type, tidy(r.bottom * u.len), tidy(r.gamma * u.gamma, 2), r.type === 'D' ? r.phi ?? '' : '', r.type === 'D' ? 0 : '', r.type === 'U' && r.su ? tidy(r.su * u.stress) : '', tidy((r.type === 'D' ? 100 : 40) * u.stress)]));
        return ['Bond strength is not in the file: 100 kPa for sand and 40 kPa for clay were entered as a first guess (GEC-7 Tables 4.4a and 4.4b). Change them.',
            "Depths start at the top of the wall: use a boring from the high side. c' of sand was set to 0; a cut in sand without cohesion may not stand open."];
    }

    function fillShallow(layers) {
        const u = factors(unitsOf('sf-unit-system'));
        window.fillShallowFoundationLayersFromImported(layers.map((r) => ({
            z_top: r.top * u.len, z_bot: r.bottom * u.len, gamma_t: r.gamma * u.gamma, soil: r.code, drainage_type: r.type,
            Su: tidy((r.su ?? 0) * u.stress), c_prime: 0, phi_prime: r.phi ?? 0,
        })));
        return [];
    }

    const UPLIFT_NOTE = 'Only soil type, depth and unit weight are used here.';
    const TOOLS = {
        // section: the existing map panel. Without one, a small panel is built.
        liquefaction: { section: 'diggs-source-liquefaction', before: () => byId('borehole-tabs'), load: () => window.fetchDiggsBoreholes({ zoomToResults: true }), card: true },
        excavation: {
            section: 'diggs-source-excavation', before: () => byId('stratigraphic-table').closest('.card'), load: () => window.fetchDiggsBoreholesForExcavation({}), card: true,
            fill: (layers) => { window.fillStratigraphicTableFromLayers(layers.map((r) => ({ code: r.code, type: r.type, depth: r.bottom, gamma: r.gamma }))); return [UPLIFT_NOTE]; }, plain: true,
            open: ['Deep Excavation', 'uplift-sand-boil'], table: 'stratigraphic-table',
        },
        diaphragm: {
            section: 'diggs-source-diaphragm', before: () => byId('diaphragm-num-layers').parentElement.parentElement, load: () => window.fetchDiggsBoreholesForDiaphragm({}),
            fill: (layers) => {
                byId('diaphragm-su-mode').value = 'value';
                window.changeDiaphragmSuMode();
                window.fillDiaphragmStratigraphicTableFromLayers(wallRows(layers));
                return ['Su input was set to "value".'];
            },
            open: ['Deep Excavation', 'supported-diaphragm-wall'], table: 'diaphragm-stratigraphic-table',
        },
        shallow: {
            section: 'diggs-source-shallow', before: () => byId('sf-layers-table').parentElement.previousElementSibling, load: () => window.fetchDiggsBoreholesForShallow({}),
            fill: fillShallow, open: ['Shallow Foundation'], table: 'sf-layers-table',
        },
        cantilever: { before: () => byId('cantilever-num-layers').parentElement.parentElement, fill: (layers) => { window.updateCantileverStratigraphicTable(wallRows(layers)); return []; }, table: 'cantilever-stratigraphic-table' },
        pile: { before: () => document.querySelector('#pile-foundation-page .dt-split'), fill: fillPile, card: true },
        movement: { before: () => document.querySelector('#excavation-movement-page .dt-split'), fill: fillMovement, card: true, plain: true },
        support: { before: () => document.querySelector('#support-design-page .dt-split'), fill: fillSupport, card: true },
        slope: { before: () => document.querySelector('#slope-stability-page .dt-split'), fill: fillSlope, card: true },
        settlement: { before: () => document.querySelector('#foundation-settlement-page .dt-split'), fill: fillSettlement, card: true, plain: true },
        retaining: { before: () => document.querySelector('#cantilever-wall-page .dt-split'), fill: fillRetainingWall, card: true },
        mse: { before: () => document.querySelector('#mse-wall-page .dt-split'), fill: fillMse, card: true },
        nail: { before: () => document.querySelector('#soil-nail-page .dt-split'), fill: fillNails, card: true },
    };

    const statusOf = (tool) => byId(`diggs-status-${tool}`);
    function say(tool, title, lines = [], isError = false) {
        const el = statusOf(tool);
        el.style.cssText = '';
        el.className = `dt-diggs-status${isError ? ' is-error' : ''}`;
        el.textContent = title;
        if (lines.length) {
            const list = document.createElement('ul');
            lines.forEach((t) => { const li = document.createElement('li'); li.textContent = t; list.append(li); });
            el.append(list);
        }
    }

    async function read(url, options) {
        const res = await fetch(url, options);
        const data = await res.json().catch(() => null);
        if (!data || data.status !== 'success') throw new Error((data && data.message) || `The server did not answer (HTTP ${res.status}). Please try again.`);
        return data.data;
    }

    /* ------------------------------------------------------------------ import */
    async function importTo(tool, featureId, name, usePen = false) {
        const t = TOOLS[tool];
        if (!featureId) return say(tool, 'Choose a borehole first.', [], true);
        const xmlFile = byId(`diggs-xml-select-${tool}`).value;
        if (t.open) {
            window.changeTab(t.open[0]);
            await new Promise((done) => setTimeout(done, 300)); // the page builds its tables on first opening
            if (t.open[1]) window.switchExcavationTab(t.open[1]);
        }
        setMode(tool, 'diggs', false);
        say(tool, 'Reading the soil layers…');
        try {
            const data = await read('/api/diggs/soil-layers', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ xml_file: xmlFile, feature_id: featureId, use_pocket_pen: usePen }) });
            const notes = t.fill(data.layers);
            const n = data.layers.length;
            say(tool, `${n} soil layer${n === 1 ? '' : 's'} imported from ${name || data.name || featureId}. You can change every value by hand.`,
                [...(t.plain ? data.notes.filter((x) => x.startsWith('Typical')) : data.notes), ...notes]);
            if (data.pocket_pen && !t.plain) {
                const button = document.createElement('button');
                button.type = 'button';
                button.className = 'dt-small';
                button.textContent = data.pocket_pen;
                button.addEventListener('click', () => importTo(tool, featureId, name, true));
                statusOf(tool).append(button);
            }
            if (t.table) byId(t.table).scrollIntoView({ behavior: 'smooth', block: 'center' });
        } catch (err) {
            say(tool, err.message, [], true);
        }
    }

    /* ------------------------------------------------------------------ small panel for tools without a map */
    function buildPanel(tool) {
        const box = document.createElement('div');
        box.className = 'dt-diggs';
        box.innerHTML = `<div class="dt-diggs-row">
                <div><label for="diggs-xml-select-${tool}">DIGGS file</label><select id="diggs-xml-select-${tool}"></select></div>
                <div><span class="dt-diggs-label">Or use your own file (.xml, up to 60 MB)</span><label class="diggs-file-upload-btn" for="diggs-xml-upload-${tool}">Choose XML file</label><input type="file" id="diggs-xml-upload-${tool}" accept=".xml,.XML" class="diggs-file-input"></div>
                <div><label for="diggs-borehole-select-${tool}">Borehole</label><select id="diggs-borehole-select-${tool}"></select></div>
                <button type="button" class="btn-run" id="diggs-import-${tool}">Import soil layers</button></div>
            <div id="diggs-status-${tool}" role="status"></div>`;
        const list = box.querySelector(`#diggs-borehole-select-${tool}`);
        const file = box.querySelector(`#diggs-xml-select-${tool}`);
        const upload = box.querySelector('input[type="file"]');
        let request = 0;
        const load = async () => {
            const mine = ++request;
            list.replaceChildren(new Option('Loading…', ''));
            say(tool, 'Loading boreholes…');
            try {
                if (!file.value) await window.populateDiggsXmlDropdowns();
                const data = await read(`/api/diggs/borehole-names?xml_file=${encodeURIComponent(file.value)}`);
                if (mine !== request) return;
                list.replaceChildren(new Option('-- Select borehole --', ''), ...data.boreholes.map((b) => new Option(b.name, b.id)));
                if (data.boreholes.length) say(tool, `${data.boreholes.length} boreholes with soil layers. Choose one, then import.`);
                else say(tool, 'This file has no borehole with soil layers. Choose another file or type the layers by hand.', [], true);
            } catch (err) {
                if (mine === request) { list.replaceChildren(new Option('-', '')); say(tool, err.message, [], true); }
            }
        };
        file.addEventListener('change', load);
        upload.addEventListener('change', async () => {
            const chosen = upload.files[0];
            upload.value = '';
            if (!chosen) return;
            say(tool, `Uploading and reading ${chosen.name}…`);
            try {
                const name = await window.uploadDiggsXml(chosen);
                file.value = name;
                await load();
            } catch (err) {
                say(tool, err.message, [], true);
            }
        });
        box.querySelector(`#diggs-import-${tool}`).addEventListener('click', () => importTo(tool, list.value, list.value && list.selectedOptions[0].text));
        TOOLS[tool].load = load;
        return box;
    }

    /* ------------------------------------------------------------------ choice: by hand or DIGGS */
    function setMode(tool, mode, load = true) {
        const t = TOOLS[tool];
        t.panel.hidden = mode !== 'diggs';
        document.querySelector(`input[name="soil-source-${tool}"][value="${mode}"]`).checked = true;
        if (mode !== 'diggs') return;
        window.dispatchEvent(new Event('resize')); // a map drawn while hidden needs its size
        if (load && !t.loaded) {
            t.loaded = true;
            t.load();
        }
    }

    function addChoice(tool) {
        const t = TOOLS[tool];
        const anchor = t.before();
        const bar = document.createElement('div');
        bar.className = `dt-units dt-source-choice${t.card ? ' card dt-card' : ''}`;
        bar.innerHTML = `<strong>Soil data</strong>
            <label><input type="radio" name="soil-source-${tool}" value="manual" checked> Type by hand</label>
            <label><input type="radio" name="soil-source-${tool}" value="diggs"> Import a DIGGS file</label>`;
        t.panel = t.section ? byId(t.section) : buildPanel(tool);
        if (!t.section && t.card) t.panel.classList.add('card', 'dt-card');
        t.panel.hidden = true;
        anchor.before(bar, t.panel);
        bar.addEventListener('change', (e) => setMode(tool, e.target.value));
    }

    window.importDiggsStratigraphyFromPopup = (id, name) => importTo('excavation', id, name);
    window.importDiggsStratigraphyToDiaphragmFromPopup = (id, name) => importTo('diaphragm', id, name);
    window.importDiggsStratigraphyToShallowFromPopup = (id, name) => importTo('shallow', id, name);
    document.addEventListener('DOMContentLoaded', () => {
        Object.keys(TOOLS).forEach(addChoice);
        window.populateDiggsXmlDropdowns();
    });
})();
