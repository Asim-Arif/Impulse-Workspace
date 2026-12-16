(function () {
    const STORAGE_KEY = "impulse_last_activity_ts";
    const ACTIVITY_EVENTS = ["mousemove", "mousedown", "keydown", "click", "scroll", "wheel", "touchstart"];

    let _dotNetRef = null;
    let _timeoutMs = 30 * 60 * 1000;
    let _warningMs = 60 * 1000;
    let _intervalId = null;
    let _lastWriteTs = 0;
    let _isWarningShown = false;
    let _isLoggingOut = false;
    let _isRunning = false;

    function now() {
        return Date.now();
    }

    function getLastActivity() {
        try {
            const raw = localStorage.getItem(STORAGE_KEY);
            const parsed = raw ? parseInt(raw, 10) : 0;
            if (parsed && !isNaN(parsed)) return parsed;
        } catch (e) { }
        return _lastWriteTs || now();
    }

    function recordActivity(force) {
        if (!_isRunning || _isLoggingOut) return;
        const t = now();
        if (!force && (t - _lastWriteTs) < 3000) return;

        _lastWriteTs = t;
        try {
            localStorage.setItem(STORAGE_KEY, String(t));
        } catch (e) { }

        if (_isWarningShown) {
            _isWarningShown = false;
            safeInvoke("OnActivityResumed");
        }
    }

    function safeInvoke(methodName, ...args) {
        if (!_dotNetRef) return;
        try {
            _dotNetRef.invokeMethodAsync(methodName, ...args).catch(() => { });
        } catch (e) { }
    }

    function triggerLogout() {
        if (_isLoggingOut) return;
        _isLoggingOut = true;
        stop();
        window.location.href = "/Identity/Account/Logout?reason=IdleTimeout";
    }

    function checkIdleState() {
        if (!_isRunning || _isLoggingOut) return;

        const elapsed = now() - getLastActivity();
        const remainingMs = _timeoutMs - elapsed;

        if (remainingMs <= 0) {
            triggerLogout();
            return;
        }

        if (remainingMs <= _warningMs) {
            const secondsLeft = Math.max(1, Math.ceil(remainingMs / 1000));
            _isWarningShown = true;
            safeInvoke("OnIdleWarning", secondsLeft);
        } else if (_isWarningShown) {
            _isWarningShown = false;
            safeInvoke("OnActivityResumed");
        }
    }

    function onUserEvent() {
        // If warning modal is already visible, require explicit "Stay Logged In" click
        // so an accidental mouse bump doesn't silently hide the warning, OR reset on click/keydown
        if (_isWarningShown) return;
        recordActivity(false);
    }

    function onStorage(e) {
        if (e.key === STORAGE_KEY && _isWarningShown) {
            const remainingMs = _timeoutMs - (now() - getLastActivity());
            if (remainingMs > _warningMs) {
                _isWarningShown = false;
                safeInvoke("OnActivityResumed");
            }
        }
    }

    function onVisibilityChange() {
        if (!document.hidden) {
            checkIdleState();
        }
    }

    function start(dotNetRef, timeoutMinutes, warningSeconds) {
        stop();
        if (!timeoutMinutes || timeoutMinutes <= 0) return;

        _dotNetRef = dotNetRef;
        _timeoutMs = Math.max(1, timeoutMinutes) * 60 * 1000;
        _warningMs = Math.min(_timeoutMs / 2, Math.max(10, warningSeconds || 60) * 1000);
        _isWarningShown = false;
        _isLoggingOut = false;
        _isRunning = true;

        recordActivity(true);

        ACTIVITY_EVENTS.forEach(evt => window.addEventListener(evt, onUserEvent, { passive: true, capture: true }));
        window.addEventListener("storage", onStorage);
        document.addEventListener("visibilitychange", onVisibilityChange);

        // Check every 1 second when warning is visible, otherwise lightweight check every 5s
        _intervalId = window.setInterval(checkIdleState, 1000);
    }

    function reset() {
        _isWarningShown = false;
        recordActivity(true);
    }

    function stop() {
        _isRunning = false;
        if (_intervalId) {
            window.clearInterval(_intervalId);
            _intervalId = null;
        }
        ACTIVITY_EVENTS.forEach(evt => window.removeEventListener(evt, onUserEvent, { capture: true }));
        window.removeEventListener("storage", onStorage);
        document.removeEventListener("visibilitychange", onVisibilityChange);
        _dotNetRef = null;
    }

    window.impulseIdleTimeout = {
        start,
        reset,
        stop
    };
})();
