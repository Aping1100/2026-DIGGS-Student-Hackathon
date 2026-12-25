/*
 * Design tools: Retaining Wall, MSE Wall, Soil Nail Wall, Pile Foundation, Settlement, Supported Wall, Anchors and Struts, Slope Stability, Cantilever Excavation, Liquefaction Settlement, Knowledge Base.
 * One result window shows checks, figures and tables on the page; Excel is an optional download.
 */
(function () {
    'use strict';

    const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const byId = (id) => document.getElementById(id);

    // kind: [metric label, imperial label, metric -> imperial]
    const UNITS = {
        length: ['m', 'ft', 3.280839895], distance: ['km', 'mi', 0.6213711922], settlement: ['mm', 'in', 1 / 25.4], gamma: ['kN/m³', 'pcf', 6.365880354],
        stress: ['kPa', 'ksf', 1 / 47.88025898], force: ['kN', 'kip', 1 / 4.4482216153], moment: ['kN·m', 'kip·ft', 0.7375621493],
        modulus: ['GPa', 'ksi', 145.0377377], soil_modulus: ['MPa', 'ksf', 20.88543423], cv: ['m²/yr', 'ft²/yr', 10.76391042], steel: ['MPa', 'ksi', 0.1450377377], inertia_run: ['cm⁴/m', 'in⁴/ft', 0.3048 / 41.62314256], nh: ['kN/m³', 'pci', 0.0036839606],
        lengths: ['m', 'ft', 3.280839895], forces: ['kN', 'kip', 1 / 4.4482216153], forces_m: ['kN/m', 'kip/ft', 0.0685217659], section: ['cm³', 'in³', 1 / 16.387064], section_m: ['cm³/m', 'in³/ft', 0.0186000744], steel_area: ['cm²', 'in²', 0.15500031], steel_area_run: ['cm²/m', 'in²/ft', 0.0472440945],
        force_m: ['kN/m', 'kip/ft', 0.0685217659], temperature: ['°C', '°F', 1.8], angle: ['°', '°', 1], none: ['', '', 1],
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

    /* ------------------------------------------------------------------ input sketch of the retaining wall */
    // Drawn to scale from the current inputs. Each group carries the key of its field, so the two can point at each other.
    function wallDiagram(value, unit) {
        const W = 760, HT = 452;
        const len = (k, usual) => { const v = parseFloat(value(k)); return v > 0 ? v : usual; };
        const H = len('stem_height', 6);
        const given = (k) => value(k) !== '' && Number.isFinite(Number(value(k)));
        const size = (k, usual) => (given(k) ? Math.max(0, Number(value(k))) : usual * H);
        const t1 = size('stem_top', 0.08), t2 = Math.max(size('stem_bottom', 0.12), t1), t3 = size('base_thickness', 0.12);
        const toe = size('toe', 0.12), heel = size('heel', 0.5), D = size('embedment', 0.25);
        const beta = Math.min(45, Math.max(0, Number(value('backfill_slope')) || 0));
        const B = toe + t2 + heel;
        let side = Math.max(0.3 * H, 0.25 * B), rise, S;
        for (let i = 0; i < 12; i++) { // keep at least 150 px behind the heel for the labels
            rise = (heel + side) * Math.tan(beta * Math.PI / 180);
            S = Math.min((W - 190) / (B + side), (W - 340) / B, (HT - 162) / (Math.max(H + rise, D - t3) + t3));
            side = Math.max(side, 150 / S);
        }
        const x0 = 165 + ((W - 190) - S * (B + side)) / 2, yb = HT - 100;
        const X = (v) => +(x0 + v * S).toFixed(1), Y = (v) => +(yb - v * S).toFixed(1);
        const right = B + side, top = H + t3, face = toe + t2;
        const text = (k, sym) => (given(k) ? `${sym} = ${value(k)} ${unit(k)}`.replace(" °", "°").trim() : sym);
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const dim = (k, x1, y1, x2, y2, body) => {
            const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
            return `<g class="dt-dim" data-dim="${k}"><path class="dt-hit" d="M${x1} ${y1}L${x2} ${y2}"/><path d="M${x1} ${y1}L${x2} ${y2}"/>${tick(x1, y1)}${tick(x2, y2)}${body}</g>`;
        };
        const guide = (d) => `<path class="dt-guide" d="${d}"/>`;
        const poly = (cls, pts) => `<path class="${cls}" d="M${pts.map(([x, y]) => `${X(x)} ${Y(y)}`).join('L')}Z"/>`;
        const out = [];
        // Ground, backfill and wall
        out.push(`<rect class="dt-ground" x="20" y="${Math.min(Y(D), Y(0))}" width="${X(0) - 20}" height="${HT - 10 - Math.min(Y(D), Y(0))}"/>`);
        out.push(`<rect class="dt-ground" x="${X(0)}" y="${Y(0)}" width="${X(right) - X(0)}" height="${HT - 10 - Y(0)}"/>`);
        if (D > t3) out.push(poly('dt-ground', [[0, t3], [toe, t3], [toe + (t2 - t1) * Math.min(1, (D - t3) / H), Math.min(D, top)], [0, Math.min(D, top)]]));
        out.push(poly('dt-backfill', [[face, t3], [B, t3], [B, 0], [right, 0], [right, top + rise], [face, top]]));
        out.push(poly('dt-concrete', [[0, 0], [B, 0], [B, t3], [face, t3], [face, top], [face - t1, top], [toe, t3], [0, t3]]));
        out.push(`<path class="dt-surface" d="M${X(face)} ${Y(top)}L${X(right)} ${Y(top + rise)}M20 ${Y(D)}L${X(toe + (D > t3 ? (t2 - t1) * Math.min(1, (D - t3) / H) : 0))} ${Y(D)}"/>`);
        // Water behind the wall
        const dw = Number(value('water_depth'));
        if (given('water_depth') && dw >= 0 && dw < H + t3) {
            const y = Y(top - dw), x = X(right) - 14;
            out.push(`<g class="dt-dim dt-water" data-dim="water_depth"><path class="dt-hit" d="M${X(face)} ${y}L${X(right)} ${y}"/><path stroke-dasharray="8 4" d="M${X(face)} ${y}L${X(right)} ${y}"/><path class="dt-solid" d="M${x} ${y}l-6 -9h12z"/>${label(X(right) - 26, dw > 0.75 * H ? Math.min(y, Y(t3)) - 7 : y + 16, text('water_depth', 'dw'), 'end')}</g>`);
        }
        // Surcharge and slope
        const q = Number(value('surcharge')) || 0;
        const ground = (x) => Y(top + (x - face) * Math.tan(beta * Math.PI / 180));
        if (q > 0) {
            let arrows = '';
            for (let i = 0; i < 6; i++) { const x = face + (right - face) * (i + 0.5) / 6, y = ground(x); arrows += `<path d="M${X(x)} ${y - 26}V${y - 4}m-4 -6l4 6l4 -6"/>`; }
            out.push(`<g class="dt-dim" data-dim="surcharge">${arrows}<path d="M${X(face)} ${ground(face) - 26}L${X(right)} ${ground(right) - 26}"/>${label(X((face + right) / 2), ground((face + right) / 2) - 34 - (beta ? 10 : 0), text('surcharge', 'q'))}</g>`);
        }
        if (beta > 0) out.push(`<g class="dt-dim" data-dim="backfill_slope">${guide(`M${X(face)} ${Y(top)}H${X(right)}`)}${label(X(right) - 4, Y(top) + 16, text('backfill_slope', 'β'), 'end')}</g>`);
        const kh = Number(value('kh')) || 0;
        const mid = X(face + (right - face) / 2);
        if (kh > 0) out.push(`<g class="dt-dim" data-dim="kh"><path d="M${mid + 34} ${Y(t3 + 0.25 * H)}h-68m8 -5l-8 5l8 5"/>${label(mid, Y(t3 + 0.25 * H) - 8, text('kh', 'kh'))}</g>`);
        // Soil properties
        const soil = (x, y, keys, anchor) => keys.map(([k, sym], i) => `<g class="dt-dim" data-dim="${k}">${label(x, y + 18 * i, text(k, sym), anchor)}</g>`).join('');
        out.push(soil(mid, Y(t3 + 0.6 * H), [['gamma1', 'γ'], ['phi1', "φ'"]], 'middle'));
        out.push(`<g>${['gamma2', 'phi2', 'c2'].map((k, i) => `<g class="dt-dim" data-dim="${k}">${label(X(right) - 4, HT - 48 + 17 * i, text(k, ['γ', "φ'", "c'"][i]), 'end')}</g>`).join('')}</g>`);
        // Dimensions
        const xH = X(0) - 105, xD = X(0) - 45;
        out.push(guide(`M${xH - 6} ${Y(top)}H${X(face - t1)}M${xH - 6} ${Y(t3)}H${X(0)}M${xD - 6} ${Y(0)}H${X(0)}`));
        out.push(dim('stem_height', xH, Y(top), xH, Y(t3), `<g transform="translate(${xH - 7} ${(Y(top) + Y(t3)) / 2}) rotate(-90)">${label(0, 0, text('stem_height', 'H'))}</g>`));
        out.push(dim('embedment', xD, Y(D), xD, Y(0), label(xD, Y(D) - 9, text('embedment', 'D'))));
        out.push(dim('stem_top', X(face - t1), Y(top) - 12, X(face), Y(top) - 12, label(X(face - t1) - 8, Y(top) - 8, text('stem_top', 't1'), 'end')));
        out.push(dim('base_thickness', X(B) + 12, Y(t3), X(B) + 12, Y(0), label(X(B) + 20, (Y(0) + Y(t3)) / 2 + 5, text('base_thickness', 't3'), 'start')));
        const y1 = yb + 22, y2 = yb + 66;
        out.push(guide([0, toe, face, B].map((x) => `M${X(x)} ${yb}V${y1 + 6}`).join('') + `M${X(0)} ${y1}V${y2 + 6}M${X(B)} ${y1}V${y2 + 6}`));
        out.push(dim('toe', X(0), y1, X(toe), y1, label(X(0) - 8, y1 + 5, text('toe', 'Toe'), 'end')));
        out.push(dim('stem_bottom', X(toe), y1, X(face), y1, label(X(toe) + (X(face) - X(toe)) / 2, y1 + 24, text('stem_bottom', 't2'))));
        out.push(dim('heel', X(face), y1, X(B), y1, (X(B) - X(face) > 95 ? label((X(face) + X(B)) / 2, y1 - 6, text('heel', 'Heel')) : label(X(B) + 8, y1 + 5, text('heel', 'Heel'), 'start'))));
        out.push(`<g class="dt-dim"><path d="M${X(0)} ${y2}H${X(B)}"/><path d="M${X(0) - 4} ${y2 + 4}l8 -8M${X(B) - 4} ${y2 + 4}l8 -8"/>${label((X(0) + X(B)) / 2, y2 + 18, `B = ${tidy(B)} ${unit('toe')}`)}</g>`);
        return `<svg viewBox="0 0 ${W} ${HT}" role="img" aria-label="Section of the retaining wall with the input dimensions">${out.join('')}</svg>`;
    }

    /* ------------------------------------------------------------------ input sketch of the footing on its soil layers */
    function footingDiagram(value, unit, rows) {
        const W = 560, H = 440, left = 96, right = W - 14, top = 78, foot = H - 40;
        const num = (k, usual) => { const v = parseFloat(value(k)); return v > 0 ? v : usual; };
        const text = (k, sym) => (value(k) !== '' ? `${sym} = ${value(k)} ${unit(k)}`.trim() : sym);
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const depths = rows.map((r) => Number(r.bottom)).filter((v) => v > 0);
        const Df = Math.max(0, Number(value('depth')) || 0), B = num('width', 2);
        const dw = Number(value('water_depth')), wet = value('water_depth') !== '' && dw >= 0;
        const deep = Math.max(...depths, Df + B, 1);
        const mid = (left + right) / 2, sy = (foot - top) / deep, sx = Math.min(sy, (right - left) * 0.42 / B);
        const Y = (v) => +(top + v * sy).toFixed(1), half = (B * sx) / 2;
        const out = [];
        let z = 0;
        rows.forEach((r) => {
            const bottom = Number(r.bottom);
            if (!(bottom > z)) return;
            const clay = r.type === 'U';
            let y = Y((z + bottom) / 2) + 5;
            if (wet && Math.abs(y - 5 - Y(dw)) < 12) y = Y(dw) - Y(z) > 20 ? Y(dw) - 6 : Y(dw) + 16; // keep the text off the water line
            const what = clay ? (r.cc ? `Cc = ${r.cc}, OCR = ${r.ocr || 1}` : '') : (r.modulus ? `Es = ${r.modulus}` : (r.n60 ? `N60 = ${r.n60}` : ''));
            out.push(`<rect class="${clay ? 'dt-ground' : 'dt-backfill'}" x="${left}" y="${Y(z)}" width="${right - left}" height="${(Y(bottom) - Y(z)).toFixed(1)}"/>`);
            out.push(`<path class="dt-guide" d="M${left} ${Y(bottom)}H${right}"/>`);
            if (Y(bottom) - Y(z) > 15) out.push(label(right - 8, y, [r.code, what].filter(Boolean).join('  '), 'end'));
            if (Y(bottom) - Y(z) > 15) out.push(label(left - 8, Y(bottom) + 5, tidy(bottom), 'end'));
            z = bottom;
        });
        out.push(`<path class="dt-surface" d="M${left} ${Y(0)}H${right}"/>`);
        if (wet && dw < deep) {
            out.push(`<g class="dt-dim dt-water" data-dim="water_depth"><path class="dt-hit" d="M${left} ${Y(dw)}H${right}"/><path stroke-dasharray="8 4" d="M${left} ${Y(dw)}H${right}"/><path class="dt-solid" d="M${left + 14} ${Y(dw)}l-6 -9h12z"/>${label(left + 26, Y(dw) + 16, text('water_depth', 'dw'), 'start')}</g>`);
        }
        const yb = Y(Df), th = Math.max(8, Math.min(18, yb - Y(0) || 14));
        out.push(`<path class="dt-concrete" d="M${mid - half} ${yb}V${yb - th}H${mid - 7}V${Y(0) - 14}H${mid + 7}V${yb - th}H${mid + half}V${yb}Z"/>`);
        out.push(`<g class="dt-dim" data-dim="load"><path d="M${mid} ${Y(0) - 50}V${Y(0) - 18}m-5 -8l5 8l5 -8"/>${label(mid + 10, Y(0) - 36, text('load', 'P'), 'start')}</g>`);
        const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
        if (Df > 0) {
            const x = mid - half - 22;
            out.push(`<g class="dt-dim" data-dim="depth"><path class="dt-hit" d="M${x} ${Y(0)}V${yb}"/><path d="M${x} ${Y(0)}V${yb}"/>${tick(x, Y(0))}${tick(x, yb)}${label(x, Y(0) - 8, text('depth', 'Df'))}</g>`);
        }
        out.push(`<g class="dt-dim" data-dim="width"><path class="dt-hit" d="M${mid - half} ${yb + 14}H${mid + half}"/><path d="M${mid - half} ${yb + 14}H${mid + half}"/>${tick(mid - half, yb + 14)}${tick(mid + half, yb + 14)}${label(mid, yb + 32, text('width', 'B'))}</g>`);
        out.push(`<g class="dt-dim" data-dim="length">${label(mid, H - 12, `${text('length', 'L')} (into the page)`)}</g>`);
        return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Section through the footing and the soil layers">${out.join('')}</svg>`;
    }

    /* ------------------------------------------------------------------ input sketch of the excavation and its neighbor */
    function movementDiagram(value, unit) {
        const W = 560, H = 380, top = 150, base = H - 26;
        const num = (k, usual) => { const v = parseFloat(value(k)); return v > 0 ? v : usual; };
        const zero = (k) => Math.max(0, parseFloat(value(k)) || 0);
        const text = (k, sym) => (value(k) !== '' ? `${sym} = ${value(k)} ${unit(k)}`.trim() : sym);
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const depth = num('depth', 10), a = zero('distance'), len = num('building_length', 10), h = Math.min(num('support_spacing', depth), depth);
        const high = num('building_height', 0.6 * depth), wx = 150;
        const s = Math.min((W - 24 - wx) / Math.max(a + len, depth), 128 / (depth * 1.0), 110 / high);
        const X = (v) => +(wx + v * s).toFixed(1), Y = (v) => +(top + v * s).toFixed(1), toe = Math.min(Y(depth * 1.45), base);
        const dim = (k, d, body) => `<g class="dt-dim" data-dim="${k}"><path class="dt-hit" d="${d}"/><path d="${d}"/>${body}</g>`;
        const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
        const soil = value('soil') === 'sand' ? 'dt-backfill' : 'dt-ground', out = [];
        out.push(`<path class="${soil}" d="M${wx} ${top}H${W - 8}V${base}H10V${Y(depth)}H${wx}Z"/>`);
        out.push(`<path class="dt-surface" d="M${wx} ${top}H${W - 8}M10 ${Y(depth)}H${wx}"/>`);
        out.push(`<rect class="dt-concrete" x="${wx - 8}" y="${top - 6}" width="8" height="${toe - top + 6}"/>`);
        const rows = Math.max(1, Math.min(12, Math.round(depth / h)));
        for (let i = 0; i < rows; i++) out.push(`<path class="dt-surface" d="M10 ${Y(h * (i + 0.35))}H${wx - 8}"/>`);
        out.push(`<rect class="dt-concrete" x="${X(a)}" y="${(top - high * s).toFixed(1)}" width="${(len * s).toFixed(1)}" height="${(high * s).toFixed(1)}"/>`);
        if (len * s > 62) out.push(label(X(a + len / 2), top - high * s / 2 + 5, 'Building'));
        const dx = 34;
        out.push(dim('depth', `M${dx} ${top}V${Y(depth)}`, `${tick(dx, top)}${tick(dx, Y(depth))}<path class="dt-guide" d="M${dx - 10} ${top}H${wx - 8}"/>${label(12, top - 10, text('depth', 'H'), 'start')}`));
        if (rows > 1) out.push(dim('support_spacing', `M${wx - 30} ${Y(h * 0.35)}V${Y(h * 1.35)}`, `${tick(wx - 30, Y(h * 0.35))}${tick(wx - 30, Y(h * 1.35))}${label(wx - 36, (Y(h * 0.35) + Y(h * 1.35)) / 2 + 5, text('support_spacing', 'h'), 'end')}`));
        const y1 = top + 22, y2 = top + 52;
        if (a > 0) out.push(dim('distance', `M${wx} ${y1}H${X(a)}`, `${tick(wx, y1)}${tick(X(a), y1)}${label(wx + 6, y1 + 18, text('distance', 'a'), 'start')}`));
        out.push(dim('building_length', `M${X(a)} ${y2}H${X(a + len)}`, `${tick(X(a), y2)}${tick(X(a + len), y2)}${label(Math.min(Math.max(X(a + len / 2), wx + 60), W - 80), y2 + 18, text('building_length', 'L'))}`));
        if (value('building_height') !== '') out.push(`<g class="dt-dim" data-dim="building_height">${label(X(a + len / 2), top - high * s - 8, text('building_height', 'Height'))}</g>`);
        return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Section through the excavation, the wall and the neighboring building">${out.join('')}</svg>`;
    }

    // Soil group, unit weight and Su from soil layers with bottom, gamma, type and su (all in the units of the form)
    function fillMovementSoil(layers, imperial) {
        const id = (k) => byId(`dt-excavation-movement-${k}`);
        const H = parseFloat(id('depth').value) || Infinity, reach = 1.5 * H;
        let z = 0, all = 0, weight = 0, clay = 0, su = 0, strong = 0;
        layers.forEach((r) => {
            const bottom = Number(r.bottom), t = Math.max(0, Math.min(bottom, reach) - z);
            z = Math.max(z, bottom);
            all += t; weight += t * Number(r.gamma);
            if (r.type !== 'U') return;
            clay += t;
            if (r.su > 0) { su += t * Number(r.su); strong += t; }
        });
        if (!(all > 0)) return ['No soil layers were found.'];
        const mean = strong ? su / strong : 0, notes = [];
        const soil = clay < all / 2 ? 'sand' : (mean > (imperial ? 1.0443 : 50) ? 'stiff' : 'soft');
        id('soil').value = soil;
        id('gamma').value = tidy(weight / all);
        if (soil !== 'sand') { id('su').value = mean ? tidy(mean) : ''; id('heave_fs').value = ''; }
        id('soil').dispatchEvent(new Event('change', { bubbles: true }));
        const limit = imperial ? '1.04 ksf' : '50 kPa';
        notes.push(`Soil group: ${id('soil').selectedOptions[0].textContent}. Sand or clay is what makes up most of the soil down to 1.5H; clay counts as stiff above Su = ${limit}. Check that it fits your site.`);
        if (soil === 'soft') notes.push(mean ? 'Su is the average of the clay layers. For layered clay, type the basal heave FS from the Supported Diaphragm Wall Depth tab instead.' : 'Su is missing: type it, or the basal heave FS.');
        return notes;
    }

    function copyWall(page) {
        const d = wallPayload('diaphragm'), id = (k) => byId(`dt-excavation-movement-${k}`);
        page.querySelector(`input[name="dt-excavation-movement-units"][value="${d.unit_system}"]`).click();
        id('depth').value = d.de;
        id('width').value = valueOf('diaphragm-width');
        id('surcharge').value = valueOf('diaphragm-surcharge-q');
        return `Excavation depth, width, surcharge and soil were copied. ${fillMovementSoil(d.layers, d.unit_system === 'imperial').join(' ')}`;
    }

    function supportDiagram(value, unit, rows) {
        const W = 560, H = 380, top = 58, base = H - 14;
        const num = (k, usual) => { const v = parseFloat(value(k)); return v > 0 ? v : usual; };
        const text = (k, sym) => (value(k) !== '' ? `${sym} = ${value(k)} ${unit(k)}`.trim() : sym);
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const anchor = value('support') !== 'strut', depth = num('de', 10), wall = Math.max(num('dl', 1.3 * depth), depth);
        const levels = value('supports').split(/[,;]/).map(parseFloat).filter((v) => v >= 0 && v < depth);
        const inc = anchor ? (num('inclination', 15) * Math.PI) / 180 : 0, plane = (num('plane_angle', 60) * Math.PI) / 180;
        const lines = levels.map((z) => {
            const free = num('free_length', (depth - z) * Math.cos(plane) / Math.sin(plane + inc) + 0.2 * depth), bond = num('bond_length', 0.6 * depth);
            return { z, free, end: free + bond };
        });
        const wx = anchor ? 150 : 262, far = Math.max(depth, ...lines.map((l) => (anchor ? l.end * Math.cos(inc) : 0)));
        const deep = Math.max(wall, ...lines.map((l) => (anchor ? l.z + l.end * Math.sin(inc) : 0)));
        const s = Math.min((W - 24 - wx) / far, (base - top - 10) / deep);
        const X = (v) => +(wx + v * s).toFixed(1), Y = (v) => +(top + v * s).toFixed(1), left = 10;
        const dim = (k, d, body) => `<g class="dt-dim" data-dim="${k}"><path class="dt-hit" d="${d}"/><path d="${d}"/>${body}</g>`;
        const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
        const out = [];
        let z = 0;
        rows.forEach((r, i) => {
            const end = i === rows.length - 1 ? Infinity : Number(r.bottom), y1 = Math.min(Y(z), base), y2 = Math.min(Y(Math.max(end, z)), base);
            const cut = Math.max(y1, Y(depth)), cls = r.type === 'U' ? 'dt-ground' : 'dt-backfill';
            if (y2 > y1) out.push(`<path class="${cls}" d="M${wx} ${y1}H${W - 8}V${y2}H${wx}Z"/>`);
            if (y2 > cut) out.push(`<path class="${cls}" d="M${left} ${cut}H${wx}V${y2}H${left}Z"/>`);
            if (y2 > y1 + 14) out.push(label(W - 14, y1 + 16, r.code || '', 'end'));
            if (y2 < base && y2 > y1) out.push(`<path class="dt-guide" d="M${wx} ${y2}H${W - 8}"/>`);
            z = Math.max(z, end);
        });
        out.push(`<path class="dt-surface" d="M${wx} ${top}H${W - 8}M${left} ${Y(depth)}H${wx}"/><rect class="dt-concrete" x="${wx - 7}" y="${top - 4}" width="7" height="${(Y(wall) - top + 4).toFixed(1)}"/>`);
        if (num('surcharge_q', 0)) {
            const arrows = Array.from({ length: 7 }, (_, i) => wx + 14 + i * 22).map((x) => `M${x} ${top - 20}V${top - 3}M${x - 3} ${top - 8}L${x} ${top - 3}L${x + 3} ${top - 8}`).join('');
            out.push(dim('surcharge_q', `M${wx + 14} ${top - 20}H${wx + 146}`, `<path d="${arrows}"/>${label(wx + 154, top - 10, text('surcharge_q', 'q'), 'start')}`));
        }
        if (anchor) out.push(`<path stroke-dasharray="6 4" d="M${wx} ${Y(depth)}L${X(depth / Math.tan(plane))} ${top}"/>`);
        lines.forEach((l, i) => {
            const c = Math.cos(inc), n = Math.sin(inc), y = Y(l.z);
            if (!anchor) out.push(`<rect class="dt-concrete" x="${left}" y="${y - 5}" width="${wx - 7 - left}" height="10"/>`);
            else {
                out.push(`<path class="dt-surface" d="M${wx - 7} ${y}L${X(l.free * c)} ${Y(l.z + l.free * n)}"/><path style="stroke-width:7" d="M${X(l.free * c)} ${Y(l.z + l.free * n)}L${X(l.end * c)} ${Y(l.z + l.end * n)}"/>`);
                if (i === 0) {
                    out.push(dim('inclination', `M${wx} ${y}H${wx + 74}`, label(Math.max(wx + 80, X((depth - l.z) / Math.tan(plane)) + 14), y - 3, text('inclination', 'i'), 'start')));
                    const mid = l.free + (l.end - l.free) / 2;
                    out.push(`<g class="dt-dim" data-dim="bond_length">${label(X(mid * c) + 4, Y(l.z + mid * n) - 12 - 40 * Math.tan(inc), text('bond_length', 'Bond length'))}</g>`);
                }
            }
            out.push(`<g class="dt-dim" data-dim="supports">${label(wx - 14, y - 8, `${l.z} ${unit('supports')}`, 'end')}</g>`);
        });
        const dx = 28;
        out.push(dim('de', `M${dx} ${top}V${Y(depth)}`, `${tick(dx, top)}${tick(dx, Y(depth))}<path class="dt-guide" d="M${dx - 10} ${top}H${wx - 7}"/>${label(12, top - 10, text('de', 'H'), 'start')}`));
        const dw = parseFloat(value('water_depth'));
        if (dw >= 0 && Y(dw) < base) out.push(`<g class="dt-dim dt-water" data-dim="water_depth"><path stroke-dasharray="8 4" d="M${wx} ${Y(dw)}H${W - 8}"/>${label(W - 14, Y(dw) - 5, text('water_depth', 'dw'), 'end')}</g>`);
        return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Section through the supported excavation with its anchors or struts">${out.join('')}</svg>`;
    }

    /* ------------------------------------------------------------------ input sketch of the pile and its group */
    function pileDiagram(value, unit, rows) {
        const W = 560, H = 430, top = 92, base = H - 16;
        const num = (k, usual) => { const v = parseFloat(value(k)); return v > 0 ? v : usual; };
        const zero = (k) => Math.max(0, parseFloat(value(k)) || 0);
        const text = (k, sym) => (value(k) !== '' ? `${sym} = ${value(k)} ${unit(k)}`.trim() : sym);
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const B = num('diameter', 0.8), L = num('length', 20), head = zero('head_depth'), lateral = zero('lateral'), eh = lateral ? zero('lateral_height') : 0;
        const s = (base - top - 8) / Math.max(1.22 * (head + L), 1), right = 352, mid = 186;
        const Y = (v) => +(top + v * s).toFixed(1), tip = Y(head + L), half = Math.max(5, Math.min(34, B * s / 2));
        const dim = (k, d, body) => `<g class="dt-dim" data-dim="${k}"><path class="dt-hit" d="${d}"/><path d="${d}"/>${body}</g>`;
        const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
        const out = [];
        let z = 0;
        rows.forEach((r, i) => {
            const end = i === rows.length - 1 ? Infinity : Number(r.bottom), y1 = Math.min(Y(z), base), y2 = Math.min(Y(Math.max(end, z)), base);
            if (y2 > y1) out.push(`<path class="${r.type === 'U' ? 'dt-ground' : 'dt-backfill'}" d="M10 ${y1}H${right}V${y2}H10Z"/>`);
            if (y2 > y1 + 14) out.push(label(right - 8, y1 + 16, r.code || '', 'end'));
            if (y2 < base && y2 > y1) out.push(`<path class="dt-guide" d="M10 ${y2}H${right}"/>`);
            z = Math.max(z, end);
        });
        out.push(`<path class="dt-surface" d="M10 ${top}H${right}"/>`);
        const shape = value('shape'), y0 = lateral && !head ? Math.max(Y(-eh), 54) : Y(head);
        if (shape === 'pipe' || shape === 'h') out.push(`<path class="dt-surface" d="M${mid - half} ${y0}V${tip}M${mid + half} ${y0}V${tip}${shape === 'pipe' ? '' : `M${mid} ${y0}V${tip}`}"/>`);
        else out.push(`<rect class="dt-concrete" x="${mid - half}" y="${y0}" width="${2 * half}" height="${(tip - y0).toFixed(1)}"/>`);
        const ya = Math.min(y0, top); // the load labels stay above the ground
        out.push(`<g class="dt-dim" data-dim="load"><path d="M${mid} ${ya - 42}V${ya - 6}m-5 -8l5 8l5 -8"/>${label(mid + 10, ya - 30, text('load', 'P'), 'start')}</g>`);
        if (zero('uplift')) out.push(`<g class="dt-dim" data-dim="uplift"><path d="M${mid - 14} ${ya - 6}V${ya - 42}m-5 8l5 -8l5 8"/>${label(mid - 24, ya - 30, text('uplift', 'U'), 'end')}</g>`);
        if (lateral) out.push(`<g class="dt-dim" data-dim="lateral"><path d="M${mid - half - 44} ${y0 + 6}H${mid - half - 4}m-8 -5l8 5l-8 5"/>${label(mid - half - 46, ya - 9, text('lateral', 'V'), 'end')}</g>`);
        if (lateral && zero('head_moment') && value('head_fixity') !== 'fixed') out.push(`<g class="dt-dim" data-dim="head_moment"><path d="M${mid + half + 8} ${ya - 24}a16 16 0 0 1 4 20m1 -9l-1 9l9 0"/>${label(mid + half + 32, ya - 9, text('head_moment', 'M'), 'start')}</g>`);
        if (zero('fill_stress')) out.push(`<g class="dt-dim" data-dim="fill_stress">${[16, 30, 44, 58].map((x) => `<path d="M${x} ${top - 22}V${top - 3}m-4 -7l4 7l4 -7"/>`).join('')}${label(10, top - 30, text('fill_stress', 'q'), 'start')}</g>`);
        const xl = mid - half - 26;
        out.push(dim('length', `M${xl} ${Y(head)}V${tip}`, `${tick(xl, Y(head))}${tick(xl, tip)}${label(xl - 8, (Y(head) + tip) / 2 + 26, text('length', 'L'), 'end')}`));
        if (head > 0) out.push(dim('head_depth', `M${xl} ${top}V${Y(head)}`, `${tick(xl, top)}${label(xl - 8, (top + Y(head)) / 2 + 5, text('head_depth', 'Head'), 'end')}`));
        out.push(dim('diameter', `M${mid - half} ${tip + 12}H${mid + half}`, `${tick(mid - half, tip + 12)}${tick(mid + half, tip + 12)}${label(mid, tip + 30, text('diameter', 'B'))}`));
        const dw = parseFloat(value('water_depth'));
        if (dw >= 0 && Y(dw) < base) out.push(`<g class="dt-dim dt-water" data-dim="water_depth"><path stroke-dasharray="8 4" d="M10 ${Y(dw)}H${right}"/>${label(16, Y(dw) - 5, text('water_depth', 'dw'), 'start')}</g>`);
        if (value('downdrag') === 'true') {
            const a = Y(zero('dd_top')), b = Math.min(Y(num('dd_bottom', 8)), base), x = mid + half + 10;
            if (b > a) out.push(dim('dd_bottom', `M${x + 14} ${a}V${b}`, `${[0.2, 0.5, 0.8].map((k) => `<path d="M${x} ${(a + (b - a) * k - 9).toFixed(1)}v18m-4 -7l4 7l4 -7"/>`).join('')}${label(x + 22, (a + b) / 2 + 5, 'Downdrag', 'start')}`));
        }
        // plan of the group
        const n1 = Math.max(1, Math.min(12, Math.round(num('n1', 1)))), n2 = Math.max(1, Math.min(12, Math.round(num('n2', 1)))), sp = Math.max(num('spacing', 3 * B), B);
        const px = 384, pw = W - 10 - px, cx = px + pw / 2, cy = 214, k = Math.min((pw - 26) / ((n1 - 1) * sp + B), 170 / ((n2 - 1) * sp + B), 34 / B);
        const PX = (i) => +(cx + (i - (n1 - 1) / 2) * sp * k).toFixed(1), PY = (j) => +(cy + (j - (n2 - 1) / 2) * sp * k).toFixed(1), r = Math.max(2, B * k / 2);
        out.push(label(cx, 84, 'Plan of the group'));
        const edge = r + 9;
        if (n1 * n2 > 1) out.push(`<rect class="dt-guide" fill="none" x="${PX(0) - edge}" y="${PY(0) - edge}" width="${PX(n1 - 1) - PX(0) + 2 * edge}" height="${PY(n2 - 1) - PY(0) + 2 * edge}"/>`);
        for (let i = 0; i < n1; i++) for (let j = 0; j < n2; j++) {
            out.push(shape === 'square' || shape === 'h' ? `<rect class="dt-concrete" x="${PX(i) - r}" y="${PY(j) - r}" width="${2 * r}" height="${2 * r}"/>` : `<circle class="dt-concrete" cx="${PX(i)}" cy="${PY(j)}" r="${r}"/>`);
        }
        if (lateral && n1 * n2 > 1) {
            const across = value('lateral_direction') === 'y', y = PY(0) - edge - 8, x = PX(0) - edge - 8;
            out.push(`<g class="dt-dim" data-dim="lateral_direction">${across ? `<path d="M${cx} ${y - 30}V${y}m-5 -8l5 8l5 -8"/>${label(cx + 10, y - 14, 'V', 'start')}` : `<path d="M${cx - 24} ${y}H${cx + 24}m-8 -5l8 5l-8 5"/>${label(cx, y - 8, 'V')}`}</g>`);
        }
        const low = PY(n2 - 1) + edge + 14;
        if (n1 > 1) out.push(dim('spacing', `M${PX(0)} ${low}H${PX(1)}`, `${tick(PX(0), low)}${tick(PX(1), low)}`));
        if (n1 * n2 > 1) out.push(`<g class="dt-dim" data-dim="spacing">${label(cx, low + 22, text('spacing', 's'))}</g>`);
        out.push(`<g class="dt-dim" data-dim="n1">${label(cx, low + 44, `${n1} × ${n2} pile${n1 * n2 > 1 ? 's' : ''}`)}</g>`);
        return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Section through the pile and the soil layers, with a plan of the pile group">${out.join('')}</svg>`;
    }

    /* ------------------------------------------------------------------ input sketch of the slope or wall */
    function slopeDiagram(value, unit, rows) {
        const W = 560, HT = 400, base = HT - 14;
        const num = (k, usual) => { const v = parseFloat(value(k)); return v > 0 ? v : usual; };
        const zero = (k) => Math.max(0, parseFloat(value(k)) || 0);
        const list = (k) => value(k).split(/[,;]/).filter((v) => v.trim() !== '').map(Number).filter(Number.isFinite);
        const text = (k, sym) => (value(k) !== '' ? `${sym} = ${value(k)} ${unit(k)}`.trim() : sym);
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const kind = value('geometry'), wall = kind === 'wall';
        const datum = kind === 'points' && list('ground_y').length ? Math.min(...list('ground_y')) : 0;
        let H = num('height', 10), crest = wall ? 0 : num('slope_ratio', 2) * H, pts;
        const rise = Math.tan((Math.min(40, zero('back_slope')) * Math.PI) / 180);
        if (kind === 'points') {
            const x = list('ground_x'), y = list('ground_y');
            pts = x.map((v, i) => [v, y[i]]).filter((p) => Number.isFinite(p[1]));
            if (pts.length < 2) pts = [[0, 0], [20, 10]];
            const low = Math.min(...pts.map((p) => p[1]));
            H = Math.max(...pts.map((p) => p[1])) - low || 1;
            pts = pts.map(([a, b]) => [a, b - low]);
            crest = pts.find((p) => p[1] >= H - 1e-9)[0];
        }
        const D = wall ? zero('wall_depth') : 0, long = value('anchors') === 'yes' ? ['anchor_free', 'anchor_bond'].reduce((sum, k) => sum + (list(k).length ? Math.max(0, ...list(k)) : 0.6 * H), 0) : 0;
        const side = Math.max(1.1 * H, 0.35 * crest, wall ? 1.08 * long : 1.08 * long - 0.8 * crest);
        const x0 = pts ? pts[0][0] - 0.2 * H : -Math.max(0.9 * H, 0.3 * crest), x1 = pts ? pts[pts.length - 1][0] + 0.2 * H : crest + side;
        if (!pts) pts = [[0, 0], [crest, H], [x1, H + (x1 - crest) * rise]];
        const peak = Math.max(...pts.map((p) => p[1])), deep = Math.max(0.45 * H, 1.35 * D);
        const s = Math.min((W - 20) / (x1 - x0), (base - 62) / (peak + deep));
        const X = (v) => +(10 + ((W - 20) - s * (x1 - x0)) / 2 + (v - x0) * s).toFixed(1), Y = (v) => +(62 + (peak - v) * s).toFixed(1), bottom = Math.min(base, Y(-deep));
        const ground = (x) => {
            if (x <= pts[0][0]) return pts[0][1];
            for (let i = 1; i < pts.length; i++) if (x <= pts[i][0]) return pts[i][0] === pts[i - 1][0] ? pts[i][1] : pts[i - 1][1] + ((x - pts[i - 1][0]) / (pts[i][0] - pts[i - 1][0])) * (pts[i][1] - pts[i - 1][1]);
            return pts[pts.length - 1][1];
        };
        const line = pts.map(([a, b]) => `L${X(a)} ${Y(b)}`).join(''), face = `M${X(x0)} ${Y(pts[0][1])}${line}L${X(x1)} ${Y(pts[pts.length - 1][1])}`;
        const dim = (k, d, body) => `<g class="dt-dim" data-dim="${k}"><path class="dt-hit" d="${d}"/><path d="${d}"/>${body}</g>`;
        const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
        const out = [`<defs><clipPath id="dt-slope-clip"><path d="${face}V${bottom}H${X(x0)}Z"/></clipPath></defs><g clip-path="url(#dt-slope-clip)">`];
        let z = 0;
        rows.forEach((r, i) => {
            const end = i === rows.length - 1 ? Infinity : Number(r.bottom), y1 = i ? Y(H - z) : 0, y2 = Math.min(Y(H - Math.max(end, z)), bottom);
            if (y2 > y1) out.push(`<path class="${r.type === 'U' ? 'dt-ground' : 'dt-backfill'}" d="M0 ${y1}H${W}V${y2}H0Z"/>`);
            if (y2 > y1 && y2 < bottom) out.push(`<path class="dt-guide" d="M0 ${y2}H${W}"/>`);
            z = Math.max(z, end);
        });
        out.push('</g>');
        z = 0;
        rows.forEach((r, i) => {
            const end = i === rows.length - 1 ? Infinity : Number(r.bottom), y1 = Math.max(Y(H - z), Y(ground(x1))), y2 = Math.min(Y(H - Math.max(end, z)), bottom);
            if (y2 > y1 + 14) out.push(label(X(x1) - 6, y1 + 16, r.code || '', 'end'));
            z = Math.max(z, end);
        });
        const water = value('water');
        if (water === 'levels') {
            const back = H - zero('water_depth'), front = -(parseFloat(value('water_front')) || 0), at = crest + num('water_distance', H);
            const enter = front > 0 && !wall && kind !== 'points' ? (front / H) * crest : 0;
            const d = wall ? `M${X(x0)} ${Y(front)}H${X(0)}V${Y(back)}H${X(x1)}`
                : `M${X(x0)} ${Y(front)}H${X(enter)}` + Array.from({ length: 41 }, (_, i) => enter + ((x1 - enter) * i) / 40).map((x) => `L${X(x)} ${Y(Math.min(ground(x), at > enter ? Math.min(back, front + ((back - front) * (x - enter)) / (at - enter)) : back))}`).join('');
            out.push(`<g class="dt-dim dt-water" data-dim="water_depth"><path stroke-dasharray="8 4" d="${d}"/>${label(X(x1) - 6, Y(Math.min(back, ground(x1))) - 6, text('water_depth', 'dw'), 'end')}</g>`);
        } else if (water === 'points') {
            const x = list('water_x'), y = list('water_y');
            if (x.length > 1 && x.length === y.length) out.push(`<g class="dt-dim dt-water" data-dim="water_y"><path stroke-dasharray="8 4" d="M${x.map((v, i) => `${X(v)} ${Y(y[i] - datum)}`).join('L')}"/></g>`);
        }
        out.push(`<path class="dt-surface" d="${face}"/>`);
        if (wall) {
            const a = zero('base_front'), b = zero('base_back');
            out.push(`<rect class="dt-concrete" x="${X(0) - 7}" y="${Y(H) - 4}" width="7" height="${(Y(-D) - Y(H) + 4).toFixed(1)}"/>`);
            if (a + b > 0) out.push(`<rect class="dt-concrete" x="${X(-a) - 7}" y="${Y(-D) - 8}" width="${(X(b) - X(-a) + 7).toFixed(1)}" height="8"/>`);
            if (D > 0) out.push(dim('wall_depth', `M${X(0) - 24} ${Y(0)}V${Y(-D)}`, `${tick(X(0) - 24, Y(0))}${tick(X(0) - 24, Y(-D))}${label(X(0) - 32, (Y(0) + Y(-D)) / 2 + 5, text('wall_depth', 'D'), 'end')}`));
        }
        if (value('anchors') === 'yes') {
            const inc = (zero('anchor_inclination') * Math.PI) / 180, c = Math.cos(inc), n = Math.sin(inc), free = list('anchor_free'), bond = list('anchor_bond');
            out.push('<g class="dt-dim" data-dim="anchor_depths">');
            list('anchor_depths').filter((d) => d >= 0 && d < H).forEach((d, i) => {
                const f = free[i] ?? free[0] ?? 0.6 * H, e = f + (bond[i] ?? bond[0] ?? 0.6 * H), y = H - d;
                let x = 0;
                for (let k = 0; k <= 400 && !wall; k++) { x = pts[0][0] + ((crest - pts[0][0]) * k) / 400; if (ground(x) >= y) break; }
                out.push(`<path d="M${X(x)} ${Y(y)}L${X(x + f * c)} ${Y(y - f * n)}"/><path style="stroke-width:7" d="M${X(x + f * c)} ${Y(y - f * n)}L${X(x + e * c)} ${Y(y - e * n)}"/>`);
            });
            out.push('</g>');
        }
        if (value('surface') === 'own') {
            const cx = parseFloat(value('circle_x')), cy = parseFloat(value('circle_y')) - datum, R = parseFloat(value('circle_r'));
            if (Number.isFinite(cx + cy) && R > 0) {
                const p = Array.from({ length: 161 }, (_, i) => cx - R + (R * i) / 80).map((x) => [x, cy - Math.sqrt(Math.max(R * R - (x - cx) ** 2, 0))]).filter(([x, y]) => x > x0 && x < x1 && y < ground(x) && Y(y) < bottom);
                if (p.length > 1) out.push(`<g class="dt-dim" data-dim="circle_r"><path d="M${p.map(([x, y]) => `${X(x)} ${Y(y)}`).join('L')}"/></g>`);
            }
        }
        const q = zero('surcharge_q');
        if (q) {
            const a = crest + Math.max(zero('surcharge_from'), wall ? 1e-6 : 0), b = Math.min(value('surcharge_width') === '' ? x1 : a + num('surcharge_width', 1), x1), n = Math.max(1, Math.min(14, Math.floor((X(b) - X(a)) / 22)));
            if (b > a) {
                const arrows = Array.from({ length: n + 1 }, (_, i) => a + ((b - a) * i) / n).map((x) => { const u = X(x), v = Y(ground(x)); return `M${u} ${v - 20}V${v - 3}M${u - 3} ${v - 8}L${u} ${v - 3}L${u + 3} ${v - 8}`; }).join('');
                out.push(`<g class="dt-dim" data-dim="surcharge_q"><path d="${arrows}M${X(a)} ${Y(ground(a)) - 20}L${X(b)} ${Y(ground(b)) - 20}"/>${label((X(a) + X(b)) / 2, Y(ground(b)) - 27, text('surcharge_q', 'q'))}</g>`);
            }
        }
        const zc = zero('crack_depth');
        if (zc) { const x = Math.min(crest + 0.35 * H, x1); out.push(dim('crack_depth', `M${X(x)} ${Y(ground(x))}V${Y(ground(x) - zc)}`, label(X(x) + 6, Y(ground(x) - zc) + 4, 'Crack', 'start'))); }
        if (kind !== 'points') {
            const dx = X(x0) + 30, hy = (Y(0) + Y(H)) / 2;
            out.push(dim('height', `M${dx} ${Y(0)}V${Y(H)}`, `${tick(dx, Y(0))}${tick(dx, Y(H))}<path class="dt-guide" d="M${dx - 10} ${Y(H)}H${X(crest) - 8}"/>${label(dx + 8, hy, text('height', 'H'), 'start')}`));
            if (!wall) out.push(`<g class="dt-dim" data-dim="slope_ratio">${label(X(crest / 2) - 10, Y(H / 2) - 8, `${value('slope_ratio')}H : 1V`, 'end')}</g>`);
        }
        if (zero('kh')) out.push(`<g class="dt-dim" data-dim="kh"><path d="M64 26H24m8 -5l-8 5l8 5"/>${label(72, 31, `kh = ${value('kh')}`, 'start')}</g>`);
        return `<svg viewBox="0 0 ${W} ${Math.round(bottom + 10)}" role="img" aria-label="Section through the slope or wall with its soil layers">${out.join('')}</svg>`;
    }

    // Wall, soil, water, surcharge and support depths typed in the anchors and struts tab
    function copyWall(page) {
        const from = (k) => byId(`dt-support-design-${k}`)?.value ?? '', set = (k, v) => { byId(`dt-slope-stability-${k}`).value = v; };
        const imperial = document.querySelector('input[name="dt-support-design-units"]:checked').value;
        page.querySelector(`input[name="dt-slope-stability-units"][value="${imperial}"]`).click();
        const H = Number(from('de')), anchored = from('support') === 'anchor';
        set('geometry', 'wall'); set('height', from('de')); set('wall_depth', tidy(Math.max(0, Number(from('dl')) - H))); set('base_front', 0); set('base_back', 0); set('back_slope', 0);
        const wet = from('water_depth') !== '' && Number(from('water_depth')) < H;
        set('water', wet ? 'levels' : 'none'); set('water_depth', wet ? from('water_depth') : ''); set('water_front', 0);
        set('surcharge_q', from('surcharge_q')); set('surcharge_from', 0); set('surcharge_width', '');
        const rows = [...document.querySelectorAll('#support-design-page .dt-layers tbody tr')].map((tr) => ['code', 'type', 'bottom', 'gamma', 'phi', 'su'].map((k) => tr.querySelector(`[data-key="${k}"]`)).map((el) => (el.disabled ? '' : el.value)));
        set('anchors', anchored ? 'yes' : 'none');
        if (anchored) {
            ['inclination', 'spacing'].forEach((k) => set(`anchor_${k}`, from(k)));
            set('anchor_depths', from('supports')); set('anchor_free', from('free_length')); set('anchor_bond', from('bond_length')); set('anchor_load', '');
        }
        setLayers('slope-stability', rows.map(([code, type, bottom, gamma, phi, su]) => [code, type, bottom, gamma, phi, 0, su]));
        return `Wall, soil, water and surcharge were copied.${anchored ? ' Type the anchor loads, free lengths and bond lengths from the results of that tab.' : ' Struts are not counted: they cannot hold a mass that slides under the wall.'}`;
    }

    // Excavation, soil, water and support depths typed in the supported wall tab
    function copySupports(page) {
        const d = wallPayload('diaphragm'), tool = 'support-design', set = (k, v) => { byId(`dt-${tool}-${k}`).value = v; }, notes = [];
        page.querySelector(`input[name="dt-${tool}-units"][value="${d.unit_system}"]`).click();
        const uniform = document.querySelector('input[name="diaphragm-surcharge-mode"]:checked')?.value !== 'sub';
        set('de', d.de); set('dl', d.dl); set('width', valueOf('diaphragm-width')); set('water_depth', Number(d.dw_ret) < Number(d.de) ? d.dw_ret : '');
        set('surcharge_q', uniform ? valueOf('diaphragm-surcharge-q') : 0); set('surcharge_sh', uniform ? valueOf('diaphragm-surcharge-sh') : 0);
        const first = valueOf('diaphragm-d1'), last = valueOf('diaphragm-ds');
        set('supports', first !== '' && Number(first) < Number(last) ? `${first}, ${last}` : last);
        const ratio = valueOf('diaphragm-su-mode') === 'ratio';
        setLayers(tool, d.layers.map((r) => [r.code, r.type, r.bottom, r.gamma, r.type === 'D' ? r.phi : '', r.type === 'U' && !ratio ? r.su : '']));
        notes.push('Excavation, water, surcharge and soil layers were copied, with the top and lowest support. Add the depths of the levels between them.');
        if (ratio) notes.push('Su was given as a ratio: type the Su values.');
        if (!uniform) notes.push('Strip loads are not used here: enter an equal uniform surcharge.');
        if (d.water_mode === 'layered') notes.push('Water levels by layer are not used here: check the water depth.');
        if (d.layers.some((r) => r.type === 'D' && Number(r.c) > 0)) notes.push("c' is not used by the pressure diagrams.");
        return notes.join(' ');
    }

    // Footing size, depth, load and layers typed in the bearing capacity tab
    function copyBearing(page) {
        const d = window.getSfPayload();
        page.querySelector(`input[name="dt-foundation-settlement-units"][value="${d.unit_system}"]`).click();
        const set = (k, v) => { byId(`dt-foundation-settlement-${k}`).value = tidy(v); };
        const us = d.unit_system === 'imperial';
        set('width', Math.min(d.Lx, d.Ly));
        set('length', Math.max(d.Lx, d.Ly));
        set('depth', d.Df);
        set('water_depth', d.Dw);
        set('load', Number(d.load_D.Pz) + Number(d.load_L.Pz));
        // Eu = 300 Su, in MPa or ksf
        setLayers('foundation-settlement', d.layers.map((r) => [r.soil, r.drainage_type, tidy(r.z_bot), tidy(r.gamma_t), '', r.drainage_type === 'U' && r.Su > 0 ? tidy(300 * r.Su / (us ? 1 : 1000)) : '', '', '', '', '', '']));
        return 'Size, depth, water, D + L load and soil layers were copied. Now enter N60 (or Es) for sand, and Cc, Cr, e0, OCR and cv for clay. Eu of clay was estimated as 300·Su.';
    }

    /* ------------------------------------------------------------------ forms built from a description */
    // Level ground, a slope or a free face, with the ground that liquefies and a building
    function spreadDiagram(value, unit) {
        const W = 560, H = 330, shape = value('shape'), free = shape === 'free', sloped = shape !== 'level' && parseFloat(value('slope')) > 0, floor = H - 22;
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const text = (k, sym) => (value(k) !== '' ? `${sym} = ${value(k)} ${unit(k)}`.trim() : sym);
        const dim = (k, d, body) => `<g class="dt-dim" data-dim="${k}"><path class="dt-hit" d="${d}"/><path d="${d}"/>${body}</g>`;
        const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
        const toe = 96, crest = 128, left = free ? crest : 10, right = W - 8, bed = 214, rise = sloped ? 46 : 0;
        const top = (x) => +(136 - rise * (x - left) / (right - left)).toFixed(1); // the ground surface
        const band = (x, d) => +(top(x) + d).toFixed(1), out = [];
        out.push(`<path class="dt-ground" d="M${free ? `10 ${bed}H${toe}L` : ''}${left} ${top(left)}L${right} ${top(right)}V${floor}H10Z"/>`);
        out.push(`<path class="dt-surface" d="M${free ? `10 ${bed}H${toe}L` : ''}${left} ${top(left)}L${right} ${top(right)}"/>`);
        const edge = free ? 113 : left; // where the band meets the face of the bank
        out.push(`<path class="dt-backfill" d="M${edge} ${band(left, 40)}L${right} ${band(right, 40)}V${band(right, 78)}L${free ? toe : left} ${band(left, 78)}Z"/>`);
        out.push(label(252, band(252, 64), 'Soil that liquefies'));
        const b1 = 366, b2 = 486, roof = 34, base = top((b1 + b2) / 2);
        out.push(`<rect class="dt-concrete" x="${b1}" y="${roof}" width="${b2 - b1}" height="${(base - roof).toFixed(1)}"/>`);
        [b1 + 10, b2 - 10].forEach((x) => out.push(`<rect class="dt-concrete" x="${x - 14}" y="${base.toFixed(1)}" width="28" height="9"/>`));
        out.push(dim('span', `M${b1 + 10} ${roof - 10}H${b2 - 10}`, `${tick(b1 + 10, roof - 10)}${tick(b2 - 10, roof - 10)}${label((b1 + b2) / 2, roof - 16, text('span', 's'))}`));
        out.push(label((b1 + b2) / 2, roof + 34, 'Building'));
        if (shape !== 'level') {
            const y = top(250) - 18;
            out.push(`<g class="dt-water"><path d="M320 ${y}H236M246 ${y - 6}L236 ${y}L246 ${y + 6}"/>${label(278, y - 10, 'Movement')}</g>`);
            if (free || sloped) out.push(sloped ? dim('slope', `M150 ${top(150)}H226V${top(226)}`, label(188, top(150) + 18, `S = ${value('slope')} %`)) : '');
            if (value('fault_distance') !== '') out.push(`<g class="dt-dim" data-dim="fault_distance">${label(right - 6, floor - 10, `Fault at ${text('fault_distance', 'R')}`, 'end')}</g>`);
            if (value('ldi_depth') !== '') out.push(dim('ldi_depth', `M340 ${top(340)}V${floor - 24}`, `${tick(340, top(340))}${tick(340, floor - 24)}${label(334, floor - 26, text('ldi_depth', 'Depth counted'), 'end')}`));
        }
        if (free) {
            out.push(dim('face_height', `M50 ${top(left)}V${bed}`, `${tick(50, top(left))}${tick(50, bed)}<path class="dt-guide" d="M42 ${top(left)}H${left}"/>${label(12, top(left) - 12, text('face_height', 'H'), 'start')}`));
            out.push(dim('face_distance', `M${toe} ${floor - 48}H${b1}`, `${tick(toe, floor - 48)}${tick(b1, floor - 48)}<path class="dt-guide" d="M${toe} ${bed}V${floor - 42}M${b1} ${top(b1)}V${floor - 42}"/>${label(170, floor - 54, text('face_distance', 'L'), 'start')}`));
        }
        return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Section through the site with the soil that liquefies">${out.join('')}</svg>`;
    }

    // Section through a wall with layers of reinforcement (MSE wall) or nails (soil nail wall)
    function layeredWallDiagram(value, unit, rows, nails) {
        const W = 560, base = 404, top = 66;
        const num = (k, usual) => { const v = parseFloat(value(k)); return v > 0 ? v : usual; };
        const zero = (k) => Math.max(0, parseFloat(value(k)) || 0);
        const list = (k) => value(k).split(/[,;]/).filter((v) => v.trim() !== '').map(Number).filter((v) => v > 0);
        const text = (k, sym) => (value(k) !== '' ? `${sym} = ${value(k)} ${unit(k)}`.replace(' °', '°').trim() : sym);
        const label = (x, y, t, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${esc(t)}</text>`;
        const dim = (k, d, body) => `<g class="dt-dim" data-dim="${k}"><path class="dt-hit" d="${d}"/><path d="${d}"/>${body}</g>`;
        const tick = (x, y) => `<path d="M${x - 4} ${y + 4}L${x + 4} ${y - 4}"/>`;
        const H = num('height', 8), D = nails ? 0 : Math.min(zero('embedment'), 0.6 * H);
        const deg = Math.PI / 180, tan = Math.tan(Math.min(40, zero('back_slope')) * deg), rise = tan && num('slope_rise', 0) ? num('slope_rise', 0) : Infinity;
        const lean = nails ? H * Math.tan(Math.min(30, zero('batter')) * deg) : 0, inc = nails ? Math.min(35, zero('inclination')) * deg : 0;
        const depths = (value(nails ? 'nail_mode' : 'layer_mode') === 'list' ? list('depths')
            : Array.from({ length: 60 }, (_, i) => num('first_depth', 0.1 * H) + i * num(nails ? 'vertical_spacing' : 'spacing', 0.15 * H))).filter((d) => d < H - 0.02 * H);
        const own = nails ? list('lengths') : [num('length', 0.7 * H)], len = (i) => own[i] ?? own[0] ?? 0.7 * H, long = Math.max(...(own.length ? own : [0.7 * H]));
        const x1 = Math.max(long + 0.62 * H, lean + 1.1 * H), deep = nails ? 0.45 * H : 0.36 * H;
        const over = (x) => Math.min(Math.max(0, x - lean) * tan, rise), peak = H + over(x1);
        const S = Math.min((W - 20) / (x1 + 0.72 * H), (W - 200) / x1, (base - top) / (peak + deep)), x0 = -Math.max(0.72 * H, 180 / S);
        const X = (v) => +(10 + ((W - 20) - S * (x1 - x0)) / 2 + (v - x0) * S).toFixed(1), Y = (v) => +(top + (peak - v) * S).toFixed(1), bottom = Y(-deep);
        const crest = Number.isFinite(rise) ? Math.min(lean + rise / tan, x1) : x1;
        const surface = `M${X(lean)} ${Y(H)}L${X(crest)} ${Y(H + over(crest))}L${X(x1)} ${Y(peak)}`, id = nails ? 'dt-nail-clip' : 'dt-mse-clip';
        const out = [`<defs><clipPath id="${id}"><path d="M${X(x0)} ${Y(D)}H${X(D * lean / H)}L${surface.slice(1)}V${bottom}H${X(x0)}Z"/></clipPath></defs>`];

        if (nails) { // soil layers by depth below the top of the wall
            out.push(`<g clip-path="url(#${id})">`);
            let z = 0;
            const names = [];
            rows.forEach((r, i) => {
                const end = i === rows.length - 1 ? Infinity : Number(r.bottom), y1 = i ? Y(H - z) : 0, y2 = Math.min(Y(H - Math.max(end, z)), bottom);
                if (y2 > y1) out.push(`<path class="${r.type === 'U' ? 'dt-ground' : 'dt-backfill'}" d="M0 ${y1}H${W}V${y2}H0Z"/>${y2 < bottom ? `<path class="dt-guide" d="M0 ${y2}H${W}"/>` : ''}`);
                const y = Math.max(y1, Y(peak)) + 16;
                if (y2 > y) names.push(label(X(x1) - 6, y, r.code || '', 'end'));
                z = Math.max(z, end);
            });
            out.push('</g>', ...names);
        } else {
            out.push(`<path class="dt-ground" d="M${X(x0)} ${Y(D)}H${X(0)}V${Y(0)}H${X(x1)}V${bottom}H${X(x0)}Z"/><path class="dt-backfill" d="${surface}V${Y(0)}H${X(0)}Z"/><path class="dt-backfill" d="M${X(0)} ${Y(H)}H${X(long)}V${Y(0)}H${X(0)}Z"/><path class="dt-guide" d="M${X(long)} ${Y(0)}V${Y(H + over(long))}"/>`);
        }
        out.push(`<path class="dt-surface" d="${surface}M${X(x0)} ${Y(D)}H${X(D * lean / H)}"/>`);
        out.push(`<path style="stroke-width:6;opacity:.75" d="M${X(0)} ${Y(0)}L${X(lean)} ${Y(H)}"/>`);
        const key = nails ? 'lengths' : 'length', bars = depths.map((d, i) => {
            const y = H - d, x = lean * y / H, l = len(i);
            return `M${X(x)} ${Y(y)}L${X(x + l * Math.cos(inc))} ${Y(y - l * Math.sin(inc))}`;
        }).join('');
        out.push(`<g class="dt-dim" data-dim="${key}"><path style="stroke-width:${depths.length > 24 ? 1.2 : 2}" d="${bars}"/></g>`);

        const hx = X(0) - 140;
        out.push(dim('height', `M${hx} ${Y(0)}V${Y(H)}`, `${tick(hx, Y(0))}${tick(hx, Y(H))}<path class="dt-guide" d="M${hx - 8} ${Y(H)}H${X(lean) - 6}M${hx - 8} ${Y(0)}H${X(0) - 6}"/><g transform="translate(${hx - 7} ${(Y(0) + Y(H)) / 2}) rotate(-90)">${label(0, 0, text('height', 'H'))}</g>`));
        if (depths.length > 1) {
            const sx = X(0) - 14, a = Y(H - depths[0]), b = Y(H - depths[1]), even = value(nails ? 'nail_mode' : 'layer_mode') !== 'list', k = even ? (nails ? 'vertical_spacing' : 'spacing') : 'depths';
            out.push(dim(k, `M${sx} ${a}V${b}`, `${tick(sx, a)}${tick(sx, b)}${label(sx - 8, (a + b) / 2 + 5, even ? text(k, 'Sv') : 'Sv', 'end')}`));
        }
        const q = zero(nails ? 'surcharge_q' : 'live_load'), from = nails ? lean + zero('surcharge_from') : (Number.isFinite(rise) ? crest : 0);
        const to = Math.min(x1, nails && value('surcharge_width') !== '' ? from + num('surcharge_width', H) : x1);
        if (q && to > from) {
            const g = (x) => Y(H + over(x)), n = Math.max(1, Math.min(14, Math.floor((X(to) - X(from)) / 24)));
            const arrows = Array.from({ length: n + 1 }, (_, i) => from + ((to - from) * i) / n).map((x) => `M${X(x)} ${g(x) - 20}V${g(x) - 3}m-3 -5l3 5l3 -5`).join('');
            out.push(`<g class="dt-dim" data-dim="${nails ? 'surcharge_q' : 'live_load'}"><path d="${arrows}M${[from, crest, to].filter((x) => x >= from && x <= to).map((x) => `${X(x)} ${g(x) - 20}`).join('L')}"/>${label((X(from) + X(to)) / 2, Math.min(g(to), g((from + to) / 2)) - 28, text(nails ? 'surcharge_q' : 'live_load', 'q'))}</g>`);
        }
        if (tan) out.push(`<g class="dt-dim" data-dim="back_slope"><path class="dt-guide" d="M${X(lean)} ${Y(H)}H${X(x1)}"/>${label(Math.min(X(lean) + 24 / tan, X(x1) - 60), Y(H) - 5, text('back_slope', 'β'), 'start')}</g>`);
        const dw = parseFloat(value('water_depth'));
        if (dw >= 0) {
            const y = nails ? Y(H - dw) : Y(-dw), left = nails ? X(lean * Math.max(0, H - dw) / H) : X(x0), at = X(x1) - 46;
            if (y < bottom) out.push(`<g class="dt-dim dt-water" data-dim="water_depth"><path stroke-dasharray="8 4" d="M${left} ${y}H${X(x1)}"/><path class="dt-solid" d="M${at} ${y}l-6 -9h12z"/>${label(at - 12, y - 5, text('water_depth', 'dw'), 'end')}</g>`);
        }
        if (nails) {
            const i = depths.length - 1, y = H - (depths[i] ?? 0.8 * H), x = lean * y / H, l = len(i);
            const px = X(x + l * Math.cos(inc)), py = Y(y - l * Math.sin(inc));
            out.push(`<g class="dt-dim" data-dim="lengths">${label(px + 8, py + 5, `L = ${own.length > 1 ? len(i) : value('lengths')} ${unit('lengths')}`, 'start')}</g>`);
            out.push(`<g class="dt-dim" data-dim="inclination">${label(X(0) + 12, bottom - 10, text('inclination', 'i'), 'start')}</g><g class="dt-dim" data-dim="horizontal_spacing">${label(X(0) + 98, bottom - 10, text('horizontal_spacing', 'Sh'), 'start')}</g>`);
        } else {
            const wet = dw >= 0 ? Y(-dw) : -99, apart = (a, b) => Math.max(a - wet, wet - 20 - b); // keep clear of the water line and its label
            const ly = [18, 36, 54].map((d) => Y(0) + d).filter((v) => v + 17 <= bottom || v === Y(0) + 18).reduce((a, b) => (apart(a, a + 20) >= Math.min(4, apart(b, b + 20)) ? a : b));
            out.push(dim('length', `M${X(0)} ${ly}H${X(long)}`, `${tick(X(0), ly)}${tick(X(long), ly)}${label((X(0) + X(long)) / 2, ly + 17, text('length', 'L'))}`));
            const ex = X(0) - 60;
            if (D) out.push(dim('embedment', `M${ex} ${Y(0)}V${Y(D)}`, `${tick(ex, Y(0))}${tick(ex, Y(D))}${label(ex, apart(Y(0) + 4, Y(0) + 20) < 0 ? Y(D) - 9 : Y(0) + 17, text('embedment', 'D'))}`));
            const soil = (k, x, y, keys, anchor) => keys.map(([a, sym], i) => `<g class="dt-dim" data-dim="${a}_${k}">${label(x, y + 17 * i, text(`${a}_${k}`, sym), anchor)}</g>`).join('');
            out.push(soil('b', X(x1) - 8, Y(0.42 * H), [['gamma', 'γ'], ['phi', "φ'"]], 'end'));
            out.push(soil('f', X(x1) - 8, [bottom - 26, Y(0) + 16].reduce((a, b) => (apart(a - 12, a + 20) >= Math.min(0, apart(b - 12, b + 20)) ? a : b)), [['gamma', 'γ'], ['phi', "φ'"]], 'end'));
        }
        return `<svg viewBox="0 0 ${W} ${Math.round(bottom + 10)}" role="img" aria-label="Section through the wall with its ${nails ? 'nails and soil layers' : 'reinforcement'}">${out.join('')}</svg>`;
    }
    const mseDiagram = (value, unit) => layeredWallDiagram(value, unit, [], false);
    const nailDiagram = (value, unit, rows) => layeredWallDiagram(value, unit, rows, true);

    const FORMS = {
        'retaining-wall': {
            page: 'cantilever-wall-page', title: '', name: 'Retaining Wall', note: 'Concrete cantilever wall: overturning, sliding and bearing, with optional water and earthquake.',
            diagram: wallDiagram,
            sections: [
                ['Earth pressure', [
                    ['pressure_method', 'Method for the checks (all methods are compared)', null, 'Rankine', [['Rankine', 'Rankine'], ['Coulomb', 'Coulomb'], ['Caquot-Kerisel', 'Caquot-Kerisel (log spiral)'], ['At-rest', 'At-rest K0 (wall cannot move)'], ['IBC active', 'IBC table, active'], ['IBC at-rest', 'IBC table, at-rest']]],
                    ['delta_ratio', "Wall friction δ/φ' (Coulomb, Caquot-Kerisel)", 'none', 0.667], ['ocr', 'Overconsolidation ratio OCR (at-rest)', 'none', 1],
                    ['soil_class', 'Backfill class for the IBC table', null, '', [['', 'Not given'], ...['GW', 'GP', 'GM', 'GC', 'SW', 'SP', 'SM', 'SM-SC', 'SC', 'ML', 'ML-CL', 'CL'].map((c) => [c, c])]]]],
                ['Wall size', [
                    ['stem_height', 'Stem height H (above base)', 'length', 6], ['stem_top', 'Stem thickness, top t1', 'length', 0.5], ['stem_bottom', 'Stem thickness, bottom t2', 'length', 0.7],
                    ['base_thickness', 'Base thickness t3', 'length', 0.7], ['toe', 'Toe length', 'length', 0.7], ['heel', 'Heel length', 'length', 3.2],
                    ['embedment', 'Soil depth in front, D', 'length', 1.5], ['gamma_c', 'Concrete unit weight', 'gamma', 23.6]]],
                ['Soil behind the wall', [
                    ['backfill_slope', 'Backfill slope β', 'angle', 0], ['gamma1', 'Unit weight γ', 'gamma', 18], ['gamma1_sat', 'Saturated unit weight', 'gamma', 20], ['phi1', "Friction angle φ'", 'angle', 30],
                    ['surcharge', 'Surcharge q', 'stress', 10], ['water_depth', 'Water depth below top dw (blank = none)', 'length', '']]],
                ['Soil under the base', [
                    ['foundation', 'Foundation', null, 'soil', [['soil', 'Soil'], ['rock', 'Rock']]], ['gamma2', 'Unit weight γ', 'gamma', 19], ['phi2', "Friction angle φ'", 'angle', 20], ['c2', "Cohesion c'", 'stress', 40],
                    ['k1', 'Base friction k1 (δ = k1·φ)', 'none', 0.667], ['k2', 'Base adhesion k2 (ca = k2·c)', 'none', 0.667], ['passive_fraction', 'Passive pressure counted (0 to 1)', 'none', 0]]],
                ['Earthquake and safety factors', [
                    ['kh', 'Horizontal coefficient kh (full value; the tool applies 0.7)', 'none', 0], ['kv', 'Vertical coefficient kv', 'none', 0],
                    ['fs_overturning', 'Required FS, overturning (IBC: 1.5 or more)', 'none', 1.5], ['fs_sliding', 'Required FS, sliding (IBC: 1.5 or more)', 'none', 1.5], ['fs_bearing', 'Required FS, bearing', 'none', 3]]],
            ],
        },
        'mse-wall': {
            page: 'mse-wall-page', title: '', name: 'MSE Wall', note: 'Mechanically stabilized earth wall with steel strips, steel grids or geosynthetics: sliding, bearing, tension and pullout of every layer, overall stability and earthquake (AASHTO LRFD).',
            diagram: mseDiagram, under: [['Reinforcement'], ['Method and checks', 'Earthquake (optional)']],
            sections: [
                ['Wall', [
                    ['height', 'Wall height H, from the base', 'length', 8], ['length', 'Reinforcement length L', 'length', 6], ['embedment', 'Embedment D', 'length', 0.7],
                    ['live_load', 'Traffic or live load q', 'stress', 12], ['back_slope', 'Slope above the wall β', 'angle', 0], ['slope_rise', 'Height of that slope (blank = no end)', 'length', '']]],
                ['Soil', [
                    ['gamma_r', 'Reinforced fill γ', 'gamma', 19.6], ['phi_r', "Reinforced fill φ' (34° at most without tests)", 'angle', 34], ['gamma_b', 'Retained soil γ', 'gamma', 18.9], ['phi_b', "Retained soil φ'", 'angle', 30],
                    ['gamma_f', 'Foundation soil γ', 'gamma', 18.9], ['phi_f', "Foundation φ' (0 = use Su)", 'angle', 30], ['c_f', "Foundation c' or Su", 'stress', 0],
                    ['water_depth', 'Water table below the base (blank = none)', 'length', ''], ['firm_depth', 'Firm ground below the base (blank = deep)', 'length', '']]],
                ['Layers', [
                    ['layer_mode', 'Layers', null, 'even', [['even', 'Even spacing'], ['list', 'List of depths']]], ['first_depth', 'Depth of the first layer', 'length', 0.4, null, { layer_mode: ['even'] }],
                    ['spacing', 'Vertical spacing Sv', 'length', 0.75, null, { layer_mode: ['even'] }], ['depths', 'Depths below the top', 'lengths', '0.4, 1.2, 2, 2.8, 3.6, 4.4, 5.2, 6, 6.8, 7.6', null, { layer_mode: ['list'] }]]],
                ['Reinforcement', [
                    ['reinforcement', 'Type', null, 'strip', [['strip', 'Steel strips'], ['grid', 'Steel grids'], ['geogrid', 'Geogrid / geotextile']]],
                    ['strip_width', 'Strip width', 'settlement', 50, null, { reinforcement: ['strip'] }], ['strip_thickness', 'Strip thickness', 'settlement', 4, null, { reinforcement: ['strip'] }],
                    ['mat_width', 'Mat width', 'length', 0.6, null, { reinforcement: ['grid'] }], ['wires', 'Longitudinal wires in one mat', 'none', 4, null, { reinforcement: ['grid'] }],
                    ['wire_diameter', 'Longitudinal wire diameter', 'settlement', 9.5, null, { reinforcement: ['grid'] }], ['cross_diameter', 'Cross wire diameter', 'settlement', 9.5, null, { reinforcement: ['grid'] }],
                    ['cross_spacing', 'Cross wire spacing', 'length', 0.3, null, { reinforcement: ['grid'] }],
                    ['horizontal_spacing', 'Horizontal spacing (one, or one per layer)', 'lengths', '0.75', null, { reinforcement: ['strip', 'grid'] }], ['fy', 'Yield stress Fy', 'steel', 450, null, { reinforcement: ['strip', 'grid'] }],
                    ['t_ult', 'Tult (one, or one per layer)', 'forces_m', '120', null, { reinforcement: ['geogrid'] }], ['rf_id', 'Installation damage RFID', 'none', 1.1, null, { reinforcement: ['geogrid'] }],
                    ['rf_cr', 'Creep RFCR', 'none', 1.8, null, { reinforcement: ['geogrid'] }], ['rf_d', 'Durability RFD', 'none', 1.1, null, { reinforcement: ['geogrid'] }],
                    ['coverage', 'Coverage ratio Rc', 'none', 1, null, { reinforcement: ['geogrid'] }], ['interaction', 'Pullout friction factor Ci', 'none', 0.67, null, { reinforcement: ['geogrid'] }],
                    ['stiffness', 'Stiffness J at 2% strain (blank = skip)', 'force_m', 800, null, { reinforcement: ['geogrid'] }], ['facing_factor', 'Facing stiffness factor', 'none', 1, null, { reinforcement: ['geogrid'] }],
                    ['face_type', 'Facing', null, 'stiff', [['stiff', 'Stiff (panels, blocks)'], ['flexible', 'Flexible (wrapped, wire)']], { reinforcement: ['geogrid'] }],
                    ['design_life', 'Design life, years', 'none', 75]]],
                ['Method and checks', [
                    ['method', 'Method for the checks (all are compared)', null, 'simplified', [['simplified', 'Simplified'], ['cgm', 'Coherent Gravity (steel)'], ['stiffness', 'Simplified Stiffness (geosynthetic)'], ['largest', 'Largest of all']]],
                    ['supports', 'Supports a bridge or building', null, 'no', [['no', 'No (FS 1.3)'], ['yes', 'Yes (FS 1.5)']]], ['foundation', 'Foundation', null, 'soil', [['soil', 'Soil'], ['rock', 'Rock']]]]],
                ['Earthquake (optional)', [
                    ['pga', 'Peak acceleration at the site, g (0 = skip)', 'none', 0], ['sd1', 'One-second acceleration SD1, g', 'none', 0.2], ['seismic_movement', 'Movement', null, 'some', [['some', '1 to 2 in allowed (half kh)'], ['none', 'Not allowed (full kh)']]],
                    ['gamma_eq', 'Share of the live load', 'none', 0.5], ['allowed_movement', 'Allowed sliding movement', 'settlement', 50]]],
            ],
        },
        'soil-nail-wall': {
            page: 'soil-nail-page', title: '', name: 'Soil Nail Wall', note: 'Overall stability by five methods, construction stages, nail bar and pullout, facing, movement and earthquake (FHWA GEC-7).',
            diagram: nailDiagram, under: [['Nails', 'Safety format'], ['Facing', 'Earthquake (optional)']],
            sections: [
                ['Wall', [
                    ['height', 'Wall height H', 'length', 7.5], ['batter', 'Face batter from the vertical', 'angle', 0], ['back_slope', 'Slope above the wall β', 'angle', 0], ['slope_rise', 'Height of that slope (blank = no end)', 'length', ''],
                    ['surcharge_q', 'Surcharge q', 'stress', 10], ['surcharge_from', 'Distance from the crest', 'length', 0], ['surcharge_width', 'Surcharge width (blank = no end)', 'length', ''],
                    ['water_depth', 'Water depth below the top (blank = none)', 'length', '']]],
                ['Nail layout', [
                    ['nail_mode', 'Rows', null, 'even', [['even', 'Even spacing'], ['list', 'List of depths']]], ['first_depth', 'Depth of the first row', 'length', 0.75, null, { nail_mode: ['even'] }],
                    ['vertical_spacing', 'Vertical spacing Sv', 'length', 1.5, null, { nail_mode: ['even'] }], ['depths', 'Depths below the top', 'lengths', '0.75, 2.25, 3.75, 5.25, 6.75', null, { nail_mode: ['list'] }],
                    ['horizontal_spacing', 'Horizontal spacing Sh', 'length', 1.5], ['lengths', 'Nail length (one, or one per row)', 'lengths', '7'], ['inclination', 'Inclination below horizontal', 'angle', 15]]],
                ['Nails', [
                    ['hole', 'Drill hole diameter', 'settlement', 150], ['bar', 'Bar size', null, '8', [...['6', '7', '8', '9', '10', '11', '14'].map((v) => [v, `No. ${v}`]), ['other', 'Own area']]],
                    ['bar_area', 'Bar area', 'steel_area', 5.1, null, { bar: ['other'] }], ['grade', 'Bar grade (ksi)', null, '75', [['60', 'Grade 60'], ['75', 'Grade 75'], ['95', 'Grade 95'], ['150', 'Grade 150']]],
                    ['overcut', 'Cut below a row before its nails', 'length', 0.6]]],
                ['Safety format', [
                    ['basis', 'Safety format', null, 'both', [['both', 'ASD and LRFD, stricter'], ['asd', 'ASD safety factors'], ['lrfd', 'LRFD factors']]], ['critical', 'Critical structure', null, 'yes', [['yes', 'Yes (FS 1.5)'], ['no', 'No (FS 1.35)']]],
                    ['use', 'Use', null, 'permanent', [['permanent', 'Permanent'], ['temporary', 'Temporary']]],
                    ['method', 'Method that decides (all are compared)', null, 'lowest', [['lowest', 'Lowest of the accurate ones'], ['wedge', 'Planar wedge'], ['two', 'Two-part wedge'], ['bishop', 'Bishop'], ['spencer', 'Spencer'], ['mp', 'Morgenstern-Price']]],
                    ['ground', 'Ground, for the movement', null, 'sand', [['stiff', 'Weathered rock, stiff soil'], ['sand', 'Sandy'], ['fine', 'Fine-grained']]]]],
                ['Facing', [
                    ['fc', "Concrete f'c", 'steel', 27.6], ['fy_mesh', 'Mesh and bars fy', 'steel', 414], ['initial_thickness', 'Initial facing thickness', 'settlement', 100], ['mesh_area', 'Mesh area, each way', 'steel_area_run', 1.4],
                    ['head_bars', 'Added bars at a nail head, each way', 'steel_area', 4], ['plate_width', 'Bearing plate width', 'settlement', 225], ['plate_thickness', 'Bearing plate thickness', 'settlement', 25],
                    ['final_facing', 'Final facing', null, 'yes', [['yes', 'Concrete with studs'], ['no', 'None']]], ['final_thickness', 'Final facing thickness', 'settlement', 200, null, { final_facing: ['yes'] }],
                    ['final_area', 'Final facing bars, each way', 'steel_area_run', 4.3, null, { final_facing: ['yes'] }], ['studs', 'Studs at a nail', 'none', 4, null, { final_facing: ['yes'] }],
                    ['stud_steel', 'Stud steel', null, 'A307', [['A307', 'A307'], ['A325', 'A325']], { final_facing: ['yes'] }], ['stud_diameter', 'Stud diameter', 'settlement', 12.7, null, { final_facing: ['yes'] }],
                    ['stud_length', 'Stud length', 'settlement', 105, null, { final_facing: ['yes'] }], ['stud_spacing', 'Stud spacing', 'settlement', 150, null, { final_facing: ['yes'] }],
                    ['stud_head', 'Stud head diameter', 'settlement', 25.4, null, { final_facing: ['yes'] }], ['stud_head_thickness', 'Stud head thickness', 'settlement', 7.9, null, { final_facing: ['yes'] }]]],
                ['Earthquake (optional)', [
                    ['pga', 'Peak acceleration at the site, g (0 = skip)', 'none', 0], ['sd1', 'One-second acceleration SD1, g', 'none', 0.2], ['site', 'Site class', null, 'soil', [['soil', 'Soil (C to E)'], ['rock', 'Rock (A, B)']]],
                    ['seismic_movement', 'Movement', null, 'some', [['some', '1 to 2 in allowed (half kh)'], ['none', 'Not allowed (full kh)']]], ['allowed_movement', 'Allowed movement', 'settlement', 50]]],
            ],
            layers: {
                columns: [['code', 'Layer', null, 'text'], ['type', 'Drainage', null, 'type'], ['bottom', 'Bottom, below the top', 'length'], ['gamma', 'γ', 'gamma'], ['phi', "φ'", 'angle', 'D'], ['c', "c'", 'stress', 'D'], ['su', 'Su', 'stress', 'U'], ['bond', 'Bond strength qu', 'stress']],
                rows: [['SM', 'D', 4, 19, 32, 8, '', 100], ['SC', 'D', 16, 19.5, 33, 10, '', 110]],
                hint: "Depths start at the top of the wall; the last layer must reach below its base. Bond strength is the ultimate value, grout to soil: silty sand 100 to 150 kPa (15 to 22 psi), stiff clay 40 to 60 kPa (6 to 9 psi). 1 psi = 0.144 ksf. Confirm it with nail tests.",
            },
        },
        'foundation-settlement': {
            page: 'foundation-settlement-page', title: '', name: 'Foundation Settlement', note: 'Immediate settlement, consolidation of clay with time, and long-term creep under one footing.',
            diagram: footingDiagram, copy: ['Copy from Bearing Capacity', copyBearing],
            sections: [
                ['Footing', [
                    ['width', 'Width B', 'length', 2.5], ['length', 'Length L', 'length', 3], ['depth', 'Foundation depth Df', 'length', 1.5], ['water_depth', 'Water table depth (blank = none)', 'length', 2],
                    ['load', 'Service load P, with footing and soil on it', 'force', 900]]],
                ['Limits', [
                    ['allowed', 'Allowed total settlement', 'settlement', 25.4], ['column_spacing', 'Distance to next column (blank = skip)', 'length', ''], ['design_life', 'Design life (years)', 'none', 50]]],
                ['Method', [
                    ['immediate_method', 'Sand, immediate (all are compared)', null, 'schmertmann', [['schmertmann', 'Schmertmann'], ['elastic', 'Elastic, layered']]],
                    ['stress_method', 'Stress increase for clay', null, 'center', [['center', 'Boussinesq, center'], ['average', 'Boussinesq, average'], ['2:1', '2:1 spread']]],
                    ['bottom_drainage', 'Water can drain below the last layer', null, 'no', [['no', 'No'], ['yes', 'Yes']]], ['creep_ratio', 'Secondary compression Cα/Cc', 'none', 0.04]]],
            ],
            layers: {
                columns: [['code', 'Layer', null, 'text'], ['type', 'Drainage', null, 'type'], ['bottom', 'Bottom depth', 'length'], ['gamma', 'γ', 'gamma'], ['n60', 'N60', 'none', 'D'], ['modulus', 'Es / Eu', 'soil_modulus'],
                    ['cc', 'Cc', 'none', 'U'], ['cr', 'Cr', 'none', 'U'], ['e0', 'e0', 'none', 'U'], ['ocr', 'OCR', 'none', 'U'], ['cv', 'cv', 'cv', 'U']],
                rows: [['SM', 'D', 4, 18.5, 18, '', '', '', '', '', ''], ['CL', 'U', 8, 18, '', 20, 0.25, 0.04, 0.85, 2, 3], ['SP', 'D', 18, 19.5, 30, '', '', '', '', '', '']],
                hint: 'D (sand) needs N60 or Es; Es is estimated from N60 when it is blank. U (clay) needs Cc, Cr, e0 and OCR from consolidation tests; cv gives the time rate and Eu the immediate part. Layers above the base only add weight.',
            },
        },
        'liquefaction-effects': {
            page: 'liquefaction-effects-section', title: '', heading: 'Settlement and Lateral Spreading', name: 'Liquefaction Settlement and Lateral Spreading',
            note: 'How much the ground settles and moves sideways when it liquefies. Several methods are compared. Uses the drilling data, water levels, PGA, magnitude and units entered above.',
            follow: 'unit-system', extra: () => window.collectLiquefactionRequest(),
            diagram: spreadDiagram, sketchHint: 'Schematic, not to scale. Click a label to go to its field; the field you are in is highlighted here.', action: 'Run Settlement and Spreading',
            sections: [
                ['Site', [
                    ['shape', 'Ground shape', null, 'level', [['level', 'Level, no free face'], ['slope', 'Gentle slope'], ['free', 'Free face (river)']]],
                    ['slope', 'Ground slope S (%)', 'none', 1, null, { shape: ['slope', 'free'] }],
                    ['face_height', 'Height of the free face H', 'length', 3.048, null, { shape: ['free'] }], ['face_distance', 'Distance from the toe to the site L', 'length', 30.48, null, { shape: ['free'] }],
                    ['fault_distance', 'Distance to the fault R', 'distance', 16.09344, null, { shape: ['slope', 'free'] }],
                    ['d50', 'Mean grain size D50 of the sand (mm)', 'none', 0.2, null, { shape: ['slope', 'free'] }],
                    ['ldi_depth', 'Depth counted for shear strain (blank = all)', 'length', '', null, { shape: ['slope', 'free'] }]]],
                ['Structure and limits', [
                    ['risk', 'Risk Category', null, 'II', [['II', 'I or II'], ['III', 'III'], ['IV', 'IV']]],
                    ['stories', 'Structure', null, 'multi', [['single', 'Single story'], ['multi', 'Multistory']]], ['walls', 'Concrete or masonry walls', null, 'no', [['no', 'No'], ['yes', 'Yes']]],
                    ['span', 'Distance between footings s', 'length', 9.144], ['allowed', 'Allowed total settlement (blank = skip)', 'settlement', ''],
                    ['use', 'Result used in the checks', null, 'largest', [['largest', 'Largest'], ['average', 'Average']]]]],
            ],
        },
        'excavation-movement': {
            page: 'excavation-movement-page', title: '', name: 'Excavation Movement and Adjacent Building', note: 'Wall movement, ground settlement behind the wall, and possible damage to a neighboring building.',
            diagram: movementDiagram, copy: ['Copy from Supported Wall', copyWall],
            sections: [
                ['Excavation and wall', [
                    ['depth', 'Excavation depth H', 'length', 10], ['support_spacing', 'Average vertical support spacing h', 'length', 3],
                    ['wall_type', 'Wall', null, 'concrete', [['concrete', 'Concrete wall'], ['steel', 'Sheet pile / steel']]],
                    ['thickness', 'Wall thickness', 'length', 0.8, null, { wall_type: ['concrete'] }], ['inertia', 'Moment of inertia per unit length', 'inertia_run', 50000, null, { wall_type: ['steel'] }],
                    ['modulus', 'Wall modulus E (blank = 25 or 200 GPa)', 'modulus', '']]],
                ['Soil', [
                    ['soil', 'Soil group', null, 'sand', [['sand', 'Sand, residual soil'], ['stiff', 'Stiff to hard clay'], ['soft', 'Soft to medium clay']]], ['gamma', 'Unit weight γ', 'gamma', 19],
                    ['su', 'Undrained strength Su', 'stress', 40, null, { soil: ['soft'] }], ['width', 'Excavation width B (blank = very wide)', 'length', 20, null, { soil: ['soft'] }],
                    ['firm_depth', 'Base to firm soil (blank = deep)', 'length', '', null, { soil: ['soft'] }], ['surcharge', 'Surcharge', 'stress', 10, null, { soil: ['soft'] }],
                    ['heave_fs', 'Basal heave FS (blank = calculate)', 'none', '', null, { soil: ['soft'] }]]],
                ['Movement', [
                    ['case', 'Movement level', null, 'typical', [['typical', 'Average of records'], ['upper', 'Upper end of records']]],
                    ['profile', 'Settlement shape', null, 'ufc', [['ufc', 'UFC 3-220-20'], ['concave', 'Concave trough']]],
                    ['own_wall_movement', 'Your own wall movement (optional)', 'settlement', ''], ['own_settlement', 'Your own settlement (optional)', 'settlement', '']]],
                ['Neighboring building', [
                    ['distance', 'Distance from the wall a', 'length', 5], ['building_length', 'Length away from the wall L', 'length', 15], ['bay', 'Bay length (blank = whole building)', 'length', 5], ['building_height', 'Height (blank = skip second method)', 'length', 12],
                    ['distortion_limit', 'Allowed angular distortion 1/N, N =', 'none', 500],
                    ['damage_limit', 'Highest acceptable damage', null, 'slight', [['negligible', 'Negligible'], ['very_slight', 'Very slight'], ['slight', 'Slight'], ['moderate', 'Moderate']]]]],
            ],
        },
        'support-design': {
            page: 'support-design-page', title: '', name: 'Anchor and Strut Design', note: 'Loads on ground anchors or struts, then the size of the anchor, strut, wale and wall section.',
            diagram: supportDiagram, copy: ['Copy from Supported Wall', copySupports],
            sections: [
                ['Excavation and supports', [
                    ['support', 'Support type', null, 'anchor', [['anchor', 'Ground anchors'], ['strut', 'Struts']]], ['de', 'Excavation depth H', 'length', 10], ['dl', 'Wall length, top to tip', 'length', 14],
                    ['supports', 'Support depths, top to bottom', 'lengths', '2, 5, 8'], ['spacing', 'Horizontal spacing s', 'length', 2.5], ['width', 'Excavation width (blank = very wide)', 'length', 20]]],
                ['Loads', [
                    ['surcharge_q', 'Surcharge q', 'stress', 10], ['surcharge_k', 'Surcharge factor K (blank = Ka; 1.0 in clay)', 'none', ''], ['surcharge_sh', 'Extra uniform lateral pressure', 'stress', 0],
                    ['water_depth', 'Water depth behind the wall (blank = none)', 'length', ''],
                    ['envelope', 'Pressure diagram (all are compared)', null, 'auto', [['auto', 'By support type'], ['braced', 'Braced (Terzaghi-Peck)'], ['anchored', 'Anchored (FHWA)'], ['both', 'Larger of both']]],
                    ['load_method', 'Load method (both are compared)', null, 'both', [['both', 'Larger of both'], ['tributary', 'Tributary area'], ['hinge', 'Hinge']]]]],
                ['Ground anchors', [
                    ['inclination', 'Inclination below horizontal i', 'angle', 15, null, { support: ['anchor'] }],
                    ['bond_ground', 'Ground at the bond length', null, 's_medium', [['sg_loose', 'Sand and gravel, loose (N 4-10)'], ['sg_medium', 'Sand and gravel, medium dense (N 11-30)'], ['sg_dense', 'Sand and gravel, dense (N 31-50)'], ['s_loose', 'Sand, loose (N 4-10)'], ['s_medium', 'Sand, medium dense (N 11-30)'], ['s_dense', 'Sand, dense (N 31-50)'], ['sm_loose', 'Sand and silt, loose (N 4-10)'], ['sm_medium', 'Sand and silt, medium dense (N 11-30)'], ['sm_dense', 'Sand and silt, dense (N 31-50)'], ['clay_stiff', 'Silt-clay, low plasticity, stiff (N 10-20)'], ['clay_hard', 'Silt-clay, low plasticity, hard (N 21-40)'], ['granite', 'Granite or basalt'], ['dolomite', 'Dolomitic limestone'], ['limestone', 'Soft limestone'], ['sandstone', 'Sandstone'], ['slate', 'Slate and hard shale'], ['shale', 'Soft shale'], ['own_load', 'Own value, load per length'], ['own_stress', 'Own value, bond stress']], { support: ['anchor'] }],
                    ['own_transfer', 'Ultimate load transfer', 'force_m', 145, null, { support: ['anchor'], bond_ground: ['own_load'] }], ['own_bond', 'Ultimate bond stress', 'stress', 200, null, { support: ['anchor'], bond_ground: ['own_stress'] }],
                    ['hole', 'Drill hole diameter', 'settlement', 150, null, { support: ['anchor'] }], ['bond_fs', 'Required bond FS (blank = 2 soil, 3 rock)', 'none', '', null, { support: ['anchor'] }],
                    ['tendon', 'Tendon', null, 'strand', [['strand', 'Strands, Grade 270'], ['bar', 'Bar, Grade 150']], { support: ['anchor'] }], ['strands', 'Number of strands (blank = calculate)', 'none', '', null, { support: ['anchor'], tendon: ['strand'] }],
                    ['bar', 'Bar diameter', null, 'auto', [['auto', 'Calculate'], ['26', '26 mm (1 in)'], ['32', '32 mm (1-1/4 in)'], ['36', '36 mm (1-3/8 in)'], ['45', '45 mm (1-3/4 in)'], ['64', '64 mm (2-1/2 in)']], { support: ['anchor'], tendon: ['bar'] }],
                    ['test_load', 'Test load / design load', null, '1.33', [['1.33', '1.33'], ['1.5', '1.50']], { support: ['anchor'] }],
                    ['free_length', 'Free length (blank = calculate)', 'length', '', null, { support: ['anchor'] }], ['bond_length', 'Bond length (blank = calculate)', 'length', '', null, { support: ['anchor'] }],
                    ['plane_angle', "Failure plane angle (blank = 45° + φ'/2)", 'angle', '', null, { support: ['anchor'] }], ['property_line', 'Distance to property line (blank = skip)', 'length', '', null, { support: ['anchor'] }]]],
                ['Struts', [
                    ['strut_shape', 'Section', null, 'pipe', [['pipe', 'Pipe'], ['w', 'W shape']], { support: ['strut'] }], ['strut_d', 'Diameter or depth', 'settlement', 610, null, { support: ['strut'] }],
                    ['strut_t', 'Pipe wall thickness', 'settlement', 12.7, null, { support: ['strut'], strut_shape: ['pipe'] }],
                    ['strut_bf', 'Flange width', 'settlement', 300, null, { support: ['strut'], strut_shape: ['w'] }], ['strut_tf', 'Flange thickness', 'settlement', 20, null, { support: ['strut'], strut_shape: ['w'] }],
                    ['strut_tw', 'Web thickness', 'settlement', 12, null, { support: ['strut'], strut_shape: ['w'] }], ['strut_fy', 'Yield stress Fy', 'steel', 248, null, { support: ['strut'] }], ['strut_length', 'Strut length', 'length', 20, null, { support: ['strut'] }],
                    ['unbraced_vertical', 'Unbraced length, up and down (blank = all)', 'length', '', null, { support: ['strut'] }], ['unbraced_side', 'Unbraced length, sideways (blank = all)', 'length', '', null, { support: ['strut'] }],
                    ['strut_angle', 'Angle from square to the wall', 'angle', 0, null, { support: ['strut'] }], ['strut_load', 'Extra vertical load on the strut', 'force_m', 0, null, { support: ['strut'] }], ['eccentricity', 'Load eccentricity', 'settlement', 0, null, { support: ['strut'] }],
                    ['temperature', 'Temperature rise', 'temperature', 15, null, { support: ['strut'] }], ['restraint', 'End restraint for temperature (0 to 1)', 'none', 1, null, { support: ['strut'] }]]],
                ['Wale', [
                    ['wale', 'Wale', null, 'steel', [['steel', 'Steel wale'], ['none', 'None: supports hold the wall directly']]], ['wale_spans', 'Spans', null, 'continuous', [['continuous', 'Three or more'], ['simple', 'One or two']], { wale: ['steel'] }],
                    ['wale_fy', 'Yield stress Fy', 'steel', 345, null, { wale: ['steel'] }], ['wale_s', 'Section modulus (blank = needed only)', 'section', 1000, null, { wale: ['steel'] }], ['wale_aw', 'Web area (blank = skip shear)', 'steel_area', '', null, { wale: ['steel'] }]]],
                ['Wall section', [
                    ['wall', 'Wall', null, 'sheet', [['sheet', 'Steel sheet pile'], ['soldier', 'Soldier piles'], ['concrete', 'Concrete wall']]], ['wall_fy', 'Yield stress Fy', 'steel', 345, null, { wall: ['sheet', 'soldier'] }],
                    ['wall_s', 'Section modulus (blank = needed only)', 'section_m', 1200, null, { wall: ['sheet'] }],
                    ['pile_spacing', 'Pile spacing (blank = support spacing)', 'length', '', null, { wall: ['soldier'] }], ['pile_s', 'Section modulus, one pile (blank = needed only)', 'section', '', null, { wall: ['soldier'] }],
                    ['wall_thickness', 'Thickness', 'length', 0.6, null, { wall: ['concrete'] }], ['wall_cover', 'Wall face to bar center', 'settlement', 90, null, { wall: ['concrete'] }], ['wall_fc', "Concrete strength f'c", 'steel', 28, null, { wall: ['concrete'] }],
                    ['wall_rebar_fy', 'Bar yield stress fy', 'steel', 420, null, { wall: ['concrete'] }], ['wall_as', 'Vertical steel, each face (blank = needed only)', 'steel_area_run', '', null, { wall: ['concrete'] }]]],
            ],
            layers: {
                columns: [['code', 'Layer', null, 'text'], ['type', 'Drainage', null, 'type'], ['bottom', 'Bottom depth', 'length'], ['gamma', 'γ', 'gamma'], ['phi', "φ'", 'angle', 'D'], ['su', 'Su', 'stress', 'U']],
                rows: [['SM', 'D', 4, 18, 30, ''], ['SP', 'D', 20, 19, 34, '']],
                hint: "D (sand) uses φ'. U (clay) uses Su and total stress.",
            },
        },
        'slope-stability': {
            page: 'slope-stability-page', title: 'Slope & Overall Stability', note: 'Slopes, retaining walls and supported cuts: five methods of slices, with a search for the critical slip surface.',
            diagram: slopeDiagram, copy: ['Copy from Anchors & Struts', copyWall],
            sections: [
                ['Ground', [
                    ['geometry', 'Shape', null, 'slope', [['slope', 'Simple slope'], ['wall', 'Wall or supported cut'], ['points', 'Own section (points)']]],
                    ['height', 'Height H', 'length', 10, null, { geometry: ['slope', 'wall'] }], ['slope_ratio', 'Slope, horizontal to 1 vertical', 'none', 2, null, { geometry: ['slope'] }],
                    ['wall_depth', 'Wall bottom below the ground in front', 'length', 3, null, { geometry: ['wall'] }], ['base_front', 'Base in front of the wall face', 'length', 0, null, { geometry: ['wall'] }],
                    ['base_back', 'Base behind the wall face', 'length', 0, null, { geometry: ['wall'] }],
                    ['ground_x', 'Ground x, left (toe) to right', 'lengths', '0, 12, 16, 26, 40', null, { geometry: ['points'] }], ['ground_y', 'Ground elevations', 'lengths', '0, 5, 5, 10, 10', null, { geometry: ['points'] }],
                    ['back_slope', 'Ground slope behind the crest', 'angle', 0, null, { geometry: ['slope', 'wall'] }]]],
                ['Water', [
                    ['water', 'Water', null, 'levels', [['none', 'None'], ['levels', 'Level behind and in front'], ['points', 'Water line (points)'], ['ru', 'Pore pressure ratio ru']]],
                    ['water_depth', 'Water depth behind, below the crest', 'length', 4, null, { water: ['levels'] }], ['water_front', 'Water depth in front, below the toe (minus = above)', 'length', 0, null, { water: ['levels'] }],
                    ['water_distance', 'Distance of the level behind the crest (blank = H)', 'length', '', null, { water: ['levels'], geometry: ['slope', 'points'] }],
                    ['water_x', 'Water line x', 'lengths', '0, 20, 40', null, { water: ['points'] }], ['water_y', 'Water line elevations', 'lengths', '0, 4, 7', null, { water: ['points'] }], ['ru', 'ru', 'none', 0.2, null, { water: ['ru'] }]]],
                ['Loads', [
                    ['surcharge_q', 'Surcharge q', 'stress', 10], ['surcharge_from', 'Distance from the crest', 'length', 1], ['surcharge_width', 'Surcharge width (blank = no end)', 'length', ''],
                    ['crack_depth', 'Tension crack depth (0 = none)', 'length', 0], ['crack_water', 'Water in the crack', null, 'no', [['no', 'Dry'], ['yes', 'Full']]],
                    ['kh', 'Seismic coefficient kh (0 = skip)', 'none', 0], ['fs_seismic', 'Required seismic FS', 'none', 1.1]]],
                ['Ground anchors', [
                    ['anchors', 'Anchors', null, 'none', [['none', 'None'], ['yes', 'Yes']]], ['anchor_depths', 'Depths below the crest', 'lengths', '2, 5, 8', null, { anchors: ['yes'] }],
                    ['anchor_load', 'Design load of one anchor (one value, or one per level)', 'forces', '300', null, { anchors: ['yes'] }], ['anchor_free', 'Free length (one, or one per level)', 'lengths', '7, 6, 5', null, { anchors: ['yes'] }],
                    ['anchor_bond', 'Bond length (one, or one per level)', 'lengths', '6', null, { anchors: ['yes'] }], ['anchor_inclination', 'Inclination below horizontal', 'angle', 15, null, { anchors: ['yes'] }],
                    ['anchor_spacing', 'Horizontal spacing', 'length', 2.5, null, { anchors: ['yes'] }]]],
                ['Analysis', [
                    ['condition', 'Condition', null, 'permanent', [['permanent', 'Long-term (FS 1.5)'], ['temporary', 'Temporary (FS 1.3)'], ['own', 'Own FS']]], ['fs_required', 'Required FS', 'none', 1.5, null, { condition: ['own'] }],
                    ['method', 'Method that decides (all are compared)', null, 'auto', [['auto', 'Lowest of the accurate ones'], ['bishop', 'Bishop'], ['spencer', 'Spencer'], ['mp', 'Morgenstern-Price'], ['janbu', 'Janbu'], ['ordinary', 'Ordinary (Fellenius)']]],
                    ['surface', 'Slip surface', null, 'search', [['search', 'Search'], ['own', 'One circle']]], ['circle_x', 'Center x, from the toe', 'length', 6, null, { surface: ['own'] }],
                    ['circle_y', 'Center elevation, above the toe', 'length', 18, null, { surface: ['own'] }], ['circle_r', 'Radius', 'length', 19, null, { surface: ['own'] }],
                    ['min_depth', 'Smallest slip depth (blank = 0.1 H)', 'length', '', null, { surface: ['search'] }], ['limit_depth', 'Depth limit below the crest (blank = last layer)', 'length', '']]],
            ],
            layers: {
                columns: [['code', 'Layer', null, 'text'], ['type', 'Drainage', null, 'type'], ['bottom', 'Bottom, below the crest', 'length'], ['gamma', 'γ', 'gamma'], ['phi', "φ'", 'angle', 'D'], ['c', "c'", 'stress', 'D'], ['su', 'Su', 'stress', 'U']],
                rows: [['CL', 'D', 6, 19, 28, 8, ''], ['SM', 'D', 25, 19.5, 32, 3, '']],
                hint: "Depths start at the crest. D uses φ' and c' with water pressure. U uses Su without water pressure (short-term, clay).",
            },
        },
        'pile-foundation': {
            page: 'pile-foundation-page', title: 'Pile Foundation', note: 'Single pile and group: compression, uplift, settlement, downdrag, and lateral load with p-y curves.', diagram: pileDiagram,
            under: [['Settlement of the group', 'Elastic settlement (optional)'], ['Lateral load (optional)', 'p-y curves']],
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
                ['Pile group', [['n1', 'Piles in a row', 'none', 3], ['n2', 'Number of rows', 'none', 3], ['spacing', 'Spacing, center to center', 'length', 2.4]]],
                ['Method', [
                    ['clay_method', 'Clay shaft method', null, 'alpha', [['alpha', 'α method (Su)'], ['beta', "β method (φ', OCR)"], ['lambda', 'λ method']]],
                    ['delta_ratio', "Sand δ/φ'", 'none', 0.7], ['k_sand', 'Sand K (blank = by installation)', 'none', ''], ['water_depth', 'Water table depth (blank = none)', 'length', 3],
                    ['critical_depth', 'Constant sand friction below 15 D', null, 'true', [['true', 'Yes'], ['false', 'No']]]]],
                ['Settlement of the group', [
                    ['sustained', 'Long-term load per pile (blank = compression load)', 'force', 600], ['settlement_limit', 'Allowed settlement', 'settlement', 25],
                    ['fill_stress', 'New fill or surcharge on the ground', 'stress', 0], ['base', 'Below the last layer', null, 'soil', [['soil', 'Same soil'], ['firm', 'Firm base']]], ['footing_depth', 'Equivalent footing depth (blank = UFC rules)', 'length', '']]],
                ['Elastic settlement (optional)', [['soil_modulus', 'Soil modulus Es (blank = skip)', 'steel', 30], ['poisson', "Soil Poisson's ratio", 'none', 0.35], ['xi', 'Shaft load shape factor ξ', 'none', 0.6]]],
                ['Lateral load (optional)', [
                    ['lateral', 'Lateral load per pile (0 = skip)', 'force', 60], ['lateral_height', 'Load height above pile head', 'length', 0], ['head_moment', 'Moment at pile head', 'moment', 0],
                    ['head_fixity', 'Pile head', null, 'free', [['free', 'Free'], ['fixed', 'Fixed in cap']]],
                    ['lateral_direction', 'Load direction in the plan', null, 'x', [['x', '→ along a row'], ['y', '↓ across the rows']]],
                    ['yield_moment', 'Pile yield moment My', 'moment', 700], ['ei_factor', 'Share of pile EI (cracked concrete 0.4 to 0.5)', 'none', 1], ['fs_lateral', 'Required lateral FS (IBC: 2 or more)', 'none', 2.5]]],
                ['p-y curves', [
                    ['py_sand', 'Sand', null, 'api', [['api', 'API'], ['reese', 'Reese']]], ['py_clay', 'Clay', null, 'auto', [['auto', 'By Su'], ['soft', 'Soft (Matlock)'], ['stiff', 'Stiff (Reese)']]],
                    ['py_loading', 'Loading', null, 'static', [['static', 'Static'], ['cyclic', 'Cyclic']]], ['py_cycles', 'Number of cycles', 'none', 100, null, { py_loading: ['cyclic'] }],
                    ['group_factor', 'Group p-multipliers', null, 'aashto', [['aashto', 'AASHTO'], ['mokwa', 'Mokwa']]], ['lateral_modulus', 'Linear soil modulus to compare: nh or K', 'nh', '']]],
                ['Downdrag (optional)', [
                    ['downdrag', 'Settling soil drags the pile down', null, 'false', [['false', 'No'], ['true', 'Yes']]], ['dd_top', 'Top of settling soil', 'length', 0, null, { downdrag: ['true'] }],
                    ['dd_bottom', 'Bottom of settling soil', 'length', 8, null, { downdrag: ['true'] }], ['dd_beta', "Drag factor β (drag = β·σ'v)", 'none', 0.25, null, { downdrag: ['true'] }],
                    ['dd_support', 'Pile support', null, 'end', [['end', 'End bearing'], ['friction', 'Friction (floating)']], { downdrag: ['true'] }]]],
            ],
            layers: {
                columns: [['code', 'Layer', null, 'text'], ['type', 'Drainage', null, 'type'], ['bottom', 'Bottom depth', 'length'], ['gamma', 'γ', 'gamma'], ['phi', "φ'", 'angle'], ['su', 'Su', 'stress', 'U'], ['ocr', 'OCR', 'none', 'U'], ['n60', 'N60', 'none', 'D'], ['eps50', 'ε50', 'none', 'U'],
                    ['Cc', 'Cc', 'none', 'U'], ['Cr', 'Cr', 'none', 'U'], ['e0', 'e0', 'none', 'U']],
                rows: [['CL', 'U', 8, 18, 28, 35, 1.5, '', '', 0.3, 0.04, 0.9], ['SP', 'D', 15, 19, 32, '', '', 22], ['CL', 'U', 20, 18.5, 30, 80, 2, '', '', 0.25, 0.03, 0.75], ['GP', 'D', 35, 20, 36, '', '', 40]],
                hint: "D (sand): φ' and N60. U (clay): Su; OCR, Cc, Cr and e0 give the settlement of the group. ε50 may stay blank (taken from Su). The β method also needs φ' of clay.",
            },
        },
    };

    function fieldHtml(tool, [key, label, kind, def, options, showIf]) {
        const id = `dt-${tool}-${key}`;
        const input = options
            ? `<select id="${id}" data-key="${key}">${options.map(([v, t]) => `<option value="${v}"${v === def ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select>`
            : `<input ${['lengths', 'forces', 'forces_m'].includes(kind) ? 'type="text" maxlength="400"' : 'type="number" step="any"'} id="${id}" data-key="${key}" data-kind="${kind}" value="${def}">`;
        const unit = options ? '' : `<span class="dt-unit" data-unit="${kind}">${UNITS[kind][0]}</span>`;
        return `<div class="dt-field"${showIf ? ` data-show='${JSON.stringify(showIf)}'` : ''}><label for="${id}">${esc(label)}</label><div>${input}${unit}</div></div>`;
    }

    function layerRow(columns, values) {
        const cells = columns.map(([key, label, kind, type], i) => {
            const v = values[i] ?? '', only = type === 'D' || type === 'U' ? ` data-only="${type}"` : '';
            if (type === 'type') return `<td><select data-key="type" aria-label="${label}"><option value="D"${v === 'D' ? ' selected' : ''}>D (sand)</option><option value="U"${v === 'U' ? ' selected' : ''}>U (clay)</option></select></td>`;
            if (type === 'text') return `<td><input type="text" maxlength="20" data-key="${key}" aria-label="${label}" value="${esc(v)}"></td>`;
            return `<td><input type="number" step="any" data-key="${key}" data-kind="${kind}"${only} aria-label="${esc(label)}" value="${v}"></td>`;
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
            <p class="dt-hint">${esc(form.layers.hint || "D (sand) uses φ'. U (clay) uses Su; the β method also needs φ' and OCR.")}</p></div>` : '';
        const card = ([t, fields]) => `<div class="card dt-card"><div class="section-header">${esc(t)}</div>${fields.map((f) => fieldHtml(tool, f)).join('')}</div>`;
        const under = form.under || []; // cards that go below the diagram, by column
        const cards = form.sections.filter(([t]) => !under.flat().includes(t)).map(card).join('');
        const below = under.map((names) => `<div>${names.map((n) => card(form.sections.find(([t]) => t === n))).join('')}</div>`).join('');
        const unitCard = form.follow ? '' : `<div class="card dt-card dt-units"><strong>Unit system</strong>
                <label><input type="radio" name="dt-${tool}-units" value="metric" checked> Metric (m, kN, kPa)</label>
                <label><input type="radio" name="dt-${tool}-units" value="imperial"> Imperial (ft, kip, ksf)</label>
                ${form.copy ? `<button type="button" class="dt-small" data-act="copy">${esc(form.copy[0])}</button><span class="dt-hint" role="status"></span>` : ''}</div>`;
        page.innerHTML = `${form.heading ? `<h3 class="dt-heading">${esc(form.heading)}</h3>` : ''}${form.title ? `<div class="header"><h2>${esc(form.title)}</h2></div>` : ''}<p class="dt-note">${esc(form.note)}</p>
            ${unitCard}
            ${form.diagram ? `<div class="dt-split${below ? ' dt-fill' : ''}"><div class="dt-inputs">${cards}</div><div class="dt-right"><div class="card dt-card dt-sketch"><div class="section-header">Input diagram</div><div class="dt-sketch-box"></div>
                <p class="dt-hint">${esc(form.sketchHint || 'Drawn to scale from your inputs. Click a label to go to its field; the field you are in is highlighted here.')}</p></div>${below && `<div class="dt-inputs dt-under">${below}</div>`}</div></div>` : `<div class="dt-grid">${cards}</div>`}
            ${layerCard}
            <div class="dt-run"><button type="button" class="btn-run" data-act="run">${esc(form.action || 'Run Analysis and Preview')}</button><p class="dt-hint">Figures and results appear on this page. Excel is optional.</p></div>`;

        const refresh = () => page.querySelectorAll('[data-show]').forEach((el) => {
            const rule = JSON.parse(el.dataset.show);
            el.hidden = !Object.entries(rule).every(([k, ok]) => ok.includes(byId(`dt-${tool}-${k}`).value));
            const card = el.closest('.dt-card');
            card.hidden = [...card.querySelectorAll('.dt-field')].every((f) => f.hidden);
        });
        const shade = () => page.querySelectorAll('[data-only]').forEach((el) => { // columns that this kind of soil does not use
            el.disabled = el.closest('tr').querySelector('[data-key="type"]').value !== el.dataset.only;
        });
        let units = 'metric', focused = '';
        const sketch = page.querySelector('.dt-sketch-box');
        const mark = () => sketch?.querySelectorAll('[data-dim]').forEach((g) => g.classList.toggle('is-on', g.dataset.dim === focused));
        const draw = () => {
            if (!sketch) return;
            sketch.innerHTML = form.diagram((k) => byId(`dt-${tool}-${k}`).value, (k) => byId(`dt-${tool}-${k}`).parentElement.querySelector('.dt-unit').textContent, layerData());
            mark();
        };
        if (sketch) {
            page.addEventListener('input', draw);
            page.addEventListener('focusin', (e) => { focused = e.target.dataset?.key || ''; mark(); });
            page.addEventListener('focusout', () => { focused = ''; mark(); });
            sketch.addEventListener('click', (e) => {
                const field = byId(`dt-${tool}-${e.target.closest('[data-dim]')?.dataset.dim}`);
                if (field) { field.scrollIntoView({ block: 'center' }); field.focus({ preventScroll: true }); field.select(); }
            });
        }
        const setUnits = (next) => {
            if (next === units) return;
            page.querySelectorAll('input[data-kind]').forEach((el) => {
                const f = UNITS[el.dataset.kind][2];
                if (f !== 1 && el.value !== '') el.value = el.value.split(/[,;]/).map((v) => (v.trim() === '' || Number.isNaN(Number(v)) ? v.trim() : tidy(next === 'imperial' ? v * f : v / f))).join(', ');
            });
            page.querySelectorAll('[data-unit]').forEach((el) => { el.textContent = UNITS[el.dataset.unit][next === 'imperial' ? 1 : 0]; });
            units = next;
        };
        const followed = () => document.querySelector(`input[name="${form.follow}"]:checked`)?.value || units;
        if (form.follow) { // the units of the page the form is part of
            setUnits(followed());
            document.querySelectorAll(`input[name="${form.follow}"]`).forEach((el) => el.addEventListener('change', () => { setUnits(followed()); draw(); }));
        }
        page.addEventListener('change', (e) => {
            if (e.target.name === `dt-${tool}-units`) setUnits(e.target.value);
            refresh();
            shade();
            draw();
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
            if (act === 'remove' || act === 'add') { shade(); draw(); }
            if (act === 'copy') e.target.nextElementSibling.textContent = form.copy[1](page);
            if (act === 'run') {
                if (form.follow) { setUnits(followed()); draw(); }
                const shared = form.extra ? form.extra() : {};
                if (shared) run(tool, form.title || form.name, { ...shared, ...collect() });
            }
        });
        const layerData = () => [...page.querySelectorAll('.dt-layers tbody tr')].map((tr) => Object.fromEntries([...tr.querySelectorAll('[data-key]')].map((el) => [el.dataset.key, el.disabled ? '' : el.value])));
        const collect = () => {
            const data = { unit_system: units };
            page.querySelectorAll('.dt-field').forEach((el) => {
                if (el.hidden) return;
                const input = el.querySelector('[data-key]');
                data[input.dataset.key] = input.value;
            });
            if (form.layers) {
                data.layers = layerData();
            }
            return data;
        };
        refresh();
        shade();
        draw();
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
        const body = byId(FORMS[tool].page).querySelector('.dt-layers tbody');
        body.innerHTML = rows.map((r) => layerRow(FORMS[tool].layers.columns, r)).join('');
        body.dispatchEvent(new Event('change', { bubbles: true })); // redraws the sketch
    }

    // Bearing capacity and settlement share the Shallow Foundation page
    window.switchShallowTab = function (name) {
        document.querySelectorAll('[data-sf-tab]').forEach((b) => { b.classList.toggle('active', b.dataset.sfTab === name); b.setAttribute('aria-selected', b.dataset.sfTab === name); });
        byId('sf-bearing-tab').hidden = name !== 'bearing';
        byId('foundation-settlement-page').hidden = name !== 'settlement';
        window.dispatchEvent(new Event('resize')); // a map drawn while hidden needs its size
    };

    // Three kinds of wall share the Retaining Wall page
    window.switchWallTab = function (name) {
        document.querySelectorAll('[data-wall-tab]').forEach((b) => { b.classList.toggle('active', b.dataset.wallTab === name); b.setAttribute('aria-selected', b.dataset.wallTab === name); });
        ['cantilever-wall-page', 'mse-wall-page', 'soil-nail-page'].forEach((id) => { byId(id).hidden = id !== name; });
    };

    window.designTools = { fillMovementSoil, figuresHtml, loadKb, run, setLayers };
    document.addEventListener('DOMContentLoaded', () => Object.keys(FORMS).forEach(buildForm));
})();
