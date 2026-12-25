// Looks at the entry boxes before an analysis runs. An empty or impossible value gets a red frame
// and one clear message; it is never replaced by a hidden default.
window.InputCheck = class InputCheck {
    constructor() { this.problems = []; }

    // `show` opens the tab that holds the box, when it is not the visible one.
    fail(el, text, show) { this.problems.push({ el, text, show }); return NaN; }

    // Returns the number in the box, or NaN after noting what is wrong with it.
    number(el, label, { above = -Infinity, min = -Infinity, max = Infinity, hint = '', show, value } = {}) {
        const raw = value === undefined ? el?.value : value;
        const v = raw === '' || raw === null || raw === undefined ? NaN : Number(raw);
        const tail = hint ? ` (${hint})` : '';
        if (!Number.isFinite(v)) return this.fail(el, `${label}: enter a number${tail}`, show);
        if (v <= above) return this.fail(el, `${label}: must be more than ${above}${tail}`, show);
        if (v < min) return this.fail(el, min === 0 ? `${label}: cannot be negative${tail}` : `${label}: must be at least ${min}${tail}`, show);
        if (v > max) return this.fail(el, `${label}: must not be more than ${max}${tail}`, show);
        return v;
    }

    // True when everything is fine. Otherwise marks the boxes, tells the user and goes to the first one.
    ok() {
        document.querySelectorAll('.input-problem').forEach((el) => el.classList.remove('input-problem'));
        if (!this.problems.length) return true;
        this.problems.forEach(({ el }) => {
            if (!el) return;
            el.classList.add('input-problem');
            el.addEventListener('input', () => el.classList.remove('input-problem'), { once: true });
        });
        const more = this.problems.length - 8;
        alert(`Please check these entries:\n\n${this.problems.slice(0, 8).map((p) => `• ${p.text}`).join('\n')}${more > 0 ? `\n• and ${more} more` : ''}`);
        const first = this.problems[0];
        if (first.show) first.show();
        if (first.el) { first.el.scrollIntoView({ block: 'center' }); first.el.focus({ preventScroll: true }); }
        return false;
    }
};
