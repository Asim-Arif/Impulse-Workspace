// Global 0ms double-click shield for Blazor Server write/commit buttons.
// Prevents remote/high-latency double-clicks from dispatching duplicate Save/Post/Confirm
// SignalR events before Blazor disables the button on the server round-trip.
// Strictly scoped to <button> elements with commit labels; never affects table-row
// @ondblclick, text selection, navigation, print, cancel, or pagination controls.
(function () {
    if (window.__impulseDblClickGuardInstalled) return;
    window.__impulseDblClickGuardInstalled = true;

    const COOLDOWN_MS = 800;
    const COMMIT_VERB_REGEX = /^(save|update|post|submit|approve|reject|confirm|delete|issue|receive|generate|transfer|dispose|adjust|finalize|record|create|apply)\b/i;
    const lastClickMap = new WeakMap();

    document.addEventListener('click', function (e) {
        const target = e.target;
        if (!target || typeof target.closest !== 'function') return;

        const btn = target.closest('button');
        if (!btn || btn.disabled) return;
        if (btn.getAttribute('data-allow-dblclick') === 'true') return;

        const label = (btn.innerText || btn.textContent || '').replace(/\s+/g, ' ').trim();
        const isCommitButton = (btn.type === 'submit') || COMMIT_VERB_REGEX.test(label);
        if (!isCommitButton) return;

        const now = Date.now();
        const lastTs = lastClickMap.get(btn) || 0;
        if (now - lastTs < COOLDOWN_MS) {
            e.preventDefault();
            e.stopPropagation();
            e.stopImmediatePropagation();
            return;
        }

        lastClickMap.set(btn, now);
    }, true);
})();
