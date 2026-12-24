// Light or dark page, chosen by the user and remembered in this browser.
// Loaded in <head> without defer, so the page never flashes in the wrong colours.
(function () {
    const KEY = 'dalah-theme';
    const root = document.documentElement;

    function saved() {
        try { return localStorage.getItem(KEY); } catch (e) { return null; }
    }

    function apply(theme) {
        root.dataset.theme = theme;
        document.querySelectorAll('[data-set-theme]').forEach((b) => {
            b.setAttribute('aria-pressed', String(b.dataset.setTheme === theme));
        });
    }

    apply(saved() === 'light' ? 'light' : 'dark');

    document.addEventListener('DOMContentLoaded', () => {
        apply(root.dataset.theme);
        document.querySelectorAll('[data-set-theme]').forEach((b) => b.addEventListener('click', () => {
            apply(b.dataset.setTheme);
            try { localStorage.setItem(KEY, b.dataset.setTheme); } catch (e) { /* the choice lasts until reload */ }
        }));
    });
})();
