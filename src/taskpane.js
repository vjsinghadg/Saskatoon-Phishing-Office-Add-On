/* taskpane.js — ADGSentinel Reporter taskpane controller
   Shows message info and provides report buttons as an alternative entry point
   to the ribbon menu (useful for mobile / simplified views).
*/

/* global Office, ADGConfig */

Office.onReady(function () {
    // Show plugin version
    var versionEl = document.getElementById('tp-version');
    if (versionEl) versionEl.textContent = ADGConfig.pluginVersion;

    // Populate message metadata
    // Guard: Office.context.mailbox may be undefined when the page is opened
    // outside of an active Outlook item context (e.g. direct browser load).
    var mailbox = Office.context && Office.context.mailbox;
    var item = mailbox && mailbox.item;
    if (item) {
        setText('tp-subject', item.subject || '(no subject)');
        setText('tp-from', item.from ? (item.from.displayName + ' <' + item.from.emailAddress + '>') : '—');
    }

    // Wire up buttons
    onClick('btn-phishing', function () { triggerReport('Phishing'); });
    onClick('btn-spam', function () { triggerReport('Spam'); });
    onClick('btn-legit', function () { triggerReport('Legitimate'); });
});

// ────────────────────────────────────────────────────────────────────────────

function triggerReport(type) {
    setAllButtonsDisabled(true);
    setStatus('info', 'Preparing ' + type + ' report…');

    // Build the same confirmation URL used by commands.js
    var messages = {
        Phishing: 'Do you want to report this email as a potential phishing attempt?',
        Spam: 'Do you want to report this email as Junk / Spam?',
        Legitimate: 'Do you want to report this email as legitimate (safe)?',
    };

    var params = encodeURIComponent(messages[type]);
    var url = 'https://saskatoonapi.adgstaging.in/src/confirm.html?msg=' + params;

    // Guard: Office.context.ui may be undefined in older hosts or plain browser
    var ui = Office.context && Office.context.ui;
    if (!ui || typeof ui.displayDialogAsync !== 'function') {
        // Fallback: inline confirmation panel (window.confirm is blocked by Office.js)
        showInlineConfirm(messages[type], function (ok) {
            if (ok) { runReport(type); }
            else { setStatus('info', 'Reporting cancelled.'); setAllButtonsDisabled(false); }
        });
        return;
    }

    ui.displayDialogAsync(
        url,
        { height: 25, width: 35, displayInIframe: true },
        function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) {
                // displayDialogAsync failed — fall back to inline panel
                showInlineConfirm(messages[type], function (ok) {
                    if (ok) { runReport(type); }
                    else { setStatus('info', 'Reporting cancelled.'); setAllButtonsDisabled(false); }
                });
                return;
            }
            var dialog = result.value;
            dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (args) {
                dialog.close();
                if (args.message === 'confirmed') {
                    runReport(type);
                } else {
                    setStatus('info', 'Reporting cancelled.');
                    setAllButtonsDisabled(false);
                }
            });
            dialog.addEventHandler(Office.EventType.DialogEventReceived, function (args) {
                if (args.error === 12006) {
                    setStatus('info', 'Reporting cancelled.');
                    setAllButtonsDisabled(false);
                }
            });
        }
    );
}

function runReport(type) {
    // Guard: ensure a mail item is active before invoking the handler
    var mailbox = Office.context && Office.context.mailbox;
    if (!mailbox || !mailbox.item) {
        setStatus('error', 'No email selected. Open or select an email first.');
        setAllButtonsDisabled(false);
        return;
    }

    setStatus('info', 'Reporting as ' + type + '…');

    // Re-use the same core logic from commands.js by invoking its registered action.
    // Office.actions.run is NOT a standard API — instead we call the handler directly
    // via a synthetic event object.
    var syntheticEvent = {
        completed: function () {
            setAllButtonsDisabled(false);
        },
    };

    // Import the handler names registered in commands.js
    var handlerMap = {
        Phishing: 'reportPhishing',
        Spam: 'reportSpam',
        Legitimate: 'reportLegitimate',
    };

    try {
        // Call handlers via window.ADGSentinel (set by commands.js)
        // Office.actions.getAction() is NOT a real API and will throw.
        var sentinel = window.ADGSentinel;
        if (!sentinel) throw new Error('ADGSentinel handlers not loaded. Ensure commands.js is included before taskpane.js.');
        var fn = sentinel[handlerMap[type]];
        if (typeof fn !== 'function') throw new Error('Handler not found: ' + handlerMap[type]);
        fn(syntheticEvent);
        setStatus('success', 'Reported as ' + type + '. Thank you!');
    } catch (e) {
        setStatus('error', 'Error: ' + (e.message || e));
        setAllButtonsDisabled(false);
    }
}

// ── Inline confirmation panel ───────────────────────────────────────────────

/**
 * Shows the inline confirm panel (replaces window.confirm, which Office.js blocks).
 * Calls callback(true) on Yes, callback(false) on Cancel.
 * @param {string}   message
 * @param {function(boolean)} callback
 */
function showInlineConfirm(message, callback) {
    var panel = document.getElementById('inline-confirm');
    var msgEl = document.getElementById('confirm-msg');
    var btnYes = document.getElementById('confirm-yes');
    var btnNo = document.getElementById('confirm-no');
    if (!panel || !msgEl || !btnYes || !btnNo) { callback(true); return; }

    msgEl.textContent = message;
    panel.classList.add('visible');

    // One-shot handlers — remove themselves after first click
    function onYes() { cleanup(); callback(true); }
    function onNo() { cleanup(); callback(false); }
    function cleanup() {
        panel.classList.remove('visible');
        btnYes.removeEventListener('click', onYes);
        btnNo.removeEventListener('click', onNo);
    }
    btnYes.addEventListener('click', onYes);
    btnNo.addEventListener('click', onNo);
}

// ── DOM helpers ──────────────────────────────────────────────────────────────

function setText(id, value) {
    var el = document.getElementById(id);
    if (el) el.textContent = value;
}

function onClick(id, handler) {
    var el = document.getElementById(id);
    if (el) el.addEventListener('click', handler);
}

function setStatus(type, message) {
    var el = document.getElementById('status');
    if (!el) return;
    el.className = type;
    el.textContent = message;
}

function setAllButtonsDisabled(disabled) {
    ['btn-phishing', 'btn-spam', 'btn-legit'].forEach(function (id) {
        var el = document.getElementById(id);
        if (el) el.disabled = disabled;
    });
}
