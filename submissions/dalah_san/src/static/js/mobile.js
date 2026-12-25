// Slide-in menu for phones and small tablets (see mobile.css).
(function () {
    const root = document.documentElement;
    const open = document.getElementById('menu-open'), close = document.getElementById('menu-close');
    const sidebar = document.getElementById('sidebar');
    if (!open || !close || !sidebar) return;

    function show(on, refocus = true) {
        root.classList.toggle('menu-open', on);
        open.setAttribute('aria-expanded', String(on));
        if (on) close.focus();
        else if (refocus) open.focus();
    }

    open.addEventListener('click', () => show(true));
    close.addEventListener('click', () => show(false));
    document.getElementById('menu-backdrop').addEventListener('click', () => show(false));
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && root.classList.contains('menu-open')) show(false); });
    // Capture: the menu's own handler stops the event. Close after it has read the position of the item.
    sidebar.addEventListener('click', (e) => {
        if (!root.classList.contains('menu-open') || !e.target.closest('.menu-item')) return;
        setTimeout(() => {
            show(false, false);
            root.scrollTop = 0;
            document.body.scrollTop = 0;
        });
    }, true);
    window.matchMedia('(min-width: 901px)').addEventListener('change', (e) => { if (e.matches) show(false, false); });
})();
