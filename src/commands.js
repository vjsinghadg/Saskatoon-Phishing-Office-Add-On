/*
 * commands.js — ADGSentinel Reporter command handlers (Office.js)
 *
 * Ports the VSTO Ribbon.cs behavior:
 *   OnReportAction() → reportPhishing() / reportSpam() / reportLegitimate()
 *   GoPhishIntegration.setReportURL / sendReportNotificationToServer
 *   reportPhishingEmailToSecurityTeam() — builds & sends the report email
 *
 * Office.actions.associate() maps these names to the FunctionNames in manifest.xml.
 *
 * Developer: ADG / migrated from VSTO by Copilot
 * Original VSTO author: Abdulla Albreiki (github.com/0dteam)
 */

/* global Office, ADGConfig */

(function () {
    'use strict';

    // ─────────────────────────────── Exported command functions ────────────────

    /**
     * "Report Phishing" menu item handler.
     * Mirrors VSTO ReportPhishing() → reportPhishingEmailToSecurityTeam(type="Phishing")
     * @param {Office.AddinCommands.Event} event
     */
    function reportPhishing(event) {
        showConfirmDialog(
            'Do you want to report this email to the Information Security Team as a potential phishing attempt?',
            function (confirmed) {
                if (!confirmed) { event.completed(); return; }
                reportPhishingEmailToSecurityTeam('Phishing', event);
            }
        );
    }

    /**
     * "Report Spam" menu item handler.
     * Mirrors VSTO ReportSpam() → reportPhishingEmailToSecurityTeam(type="Spam") + move to Junk
     * @param {Office.AddinCommands.Event} event
     */
    function reportSpam(event) {
        showConfirmDialog(
            'Do you want to report this email as Junk / Spam?',
            function (confirmed) {
                if (!confirmed) { event.completed(); return; }
                reportPhishingEmailToSecurityTeam('Spam', event);
            }
        );
    }

    /**
     * "Report Legitimate" menu item handler.
     * Mirrors VSTO ReportLegitimate() → reportPhishingEmailToSecurityTeam(type="Legitimate")
     * @param {Office.AddinCommands.Event} event
     */
    function reportLegitimate(event) {
        showConfirmDialog(
            'Do you want to report this email to the Information Security Team?',
            function (confirmed) {
                if (!confirmed) { event.completed(); return; }
                reportPhishingEmailToSecurityTeam('Legitimate', event);
            }
        );
    }

    // ─────────────────────────────── Core report logic ──────────────────────────

    /**
     * Main report handler — mirrors VSTO reportPhishingEmailToSecurityTeam().
     * Collects message metadata, checks GoPhish, composes and displays the report
     * email, moves/deletes the original item as needed.
     *
     * @param {'Phishing'|'Spam'|'Legitimate'} type
     * @param {Office.AddinCommands.Event} event
     */
    async function reportPhishingEmailToSecurityTeam(type, event) {
        var mailbox = Office.context && Office.context.mailbox;
        var item = mailbox && mailbox.item;

        if (!item) {
            console.error('[ADGSentinel] No mail item in context. Open an email before reporting.');
            if (event && typeof event.completed === 'function') event.completed();
            return;
        }

        setNotification('adg-working', 'Preparing report...');

        try {
            // ── 1. Collect all message details ──────────────────────────────────
            var details = await collectMessageDetails(item);

            // ── 2. GoPhish campaign detection (mirrors GoPhishIntegration.setReportURL) ──
            var goPhishReportUrl = setGoPhishReportURL(details.headers, type);
            var isGoPhishCampaign = (goPhishReportUrl !== null);

            // ── 3. Determine the right recipient ────────────────────────────────
            var recipientEmail = determineRecipient(details.headers, goPhishReportUrl);

            // ── 4. Build report subject ──────────────────────────────────────────
            var subject = '[POTENTIAL ' + type.toUpperCase() + '] ' + (details.subject || '(no subject)');

            // ── 5. Build report body (mirrors GetCurrentUserInfos + GetBasicInfo +
            //        GetURLsAndAttachmentsInfo + GetPluginDetails) ─────────────────
            var body = buildReportEmailBody(type, details, isGoPhishCampaign);

            // ── 6. Compose the report email (user clicks Send) ───────────────────
            //    Attaches the original message as an item attachment, like VSTO does.
            Office.context.mailbox.displayNewMessageForm({
                toRecipients: [recipientEmail],
                subject: subject,
                htmlBody: plainToHtml(body),
                attachments: [{
                    type: 'item',
                    name: details.subject || 'reported-email',
                    itemId: details.itemId,
                }],
            });

            // ── 6b. POST report payload to local API ─────────────────────────────
            //     ADGConfig.apiEndpoint = http://localhost/api/report
            try {
                await postReport(type, details);
            } catch (apiErr) {
                console.warn('[ADGSentinel] API post failed (non-fatal):', apiErr);
            }

            // ── 7. GoPhish — notify the campaign server ──────────────────────────
            //    Mirrors GoPhishIntegration.sendReportNotificationToServer()
            if (isGoPhishCampaign) {
                try {
                    await sendGoPhishNotification(goPhishReportUrl);
                    setNotification(
                        'adg-gophish',
                        'Good job!!! You have reported a simulated phishing campaign sent by the Information Security Team.'
                    );
                } catch (gpe) {
                    console.warn('[ADGSentinel] GoPhish notification failed:', gpe);
                }
            }

            // ── 8. Spam: move original message to Junk folder ────────────────────
            //    Mirrors: mail.Move(junkFolder)
            if (type === 'Spam') {
                moveToJunk(item, function (ok) {
                    if (ok) setNotification('adg-junk', 'Email moved to Junk successfully.');
                });
            }

            // ── 9. Phishing: delete the original message ─────────────────────────
            //    Mirrors: mailItem.Delete()
            if (type === 'Phishing') {
                item.delete(function (result) {
                    if (result.status !== Office.AsyncResultStatus.Succeeded) {
                        console.warn('[ADGSentinel] Delete failed:', result.error && result.error.message);
                    }
                });
            }

            setNotification('adg-done', 'Report submitted as ' + type + '. Thank you!');

        } catch (err) {
            console.error('[ADGSentinel] Error:', err);
            setNotification('adg-error', 'There was an error! Details sent to support.');

            // Mirror VSTO: send error email to support
            Office.context.mailbox.displayNewMessageForm({
                toRecipients: [ADGConfig.supportEmail],
                subject: '[Outlook Add-in Error]',
                body: 'Addin error message: ' + (err && err.message ? err.message : String(err)),
            });
        }

        // MUST call event.completed() to dismiss the "in progress" spinner
        event.completed();
    }

    // ─────────────────────────────── Message detail helpers ─────────────────────

    /**
     * Collects all available message metadata from the current item.
     * Returns a plain object with subject, from, to, itemId, headers, attachments.
     */
    async function collectMessageDetails(item) {
        var details = {
            subject: item.subject || '',
            itemId: item.itemId || '',
            from: (item.from && item.from.emailAddress) ? item.from.emailAddress : 'Unknown',
            to: [],
            headers: '',
            attachments: item.attachments || [],
        };

        // Recipients
        if (item.to && item.to.length) {
            details.to = item.to.map(function (r) { return r.emailAddress || r.displayName || ''; });
        }

        // Internet message headers — requires Mailbox 1.8+
        // Mirrors: mailItem.HeaderString()
        try {
            details.headers = await getAllInternetHeaders(item);
        } catch (e) {
            console.warn('[ADGSentinel] Could not get headers:', e);
        }

        return details;
    }

    /** Returns a Promise that resolves to the raw internet headers string. */
    function getAllInternetHeaders(item) {
        return new Promise(function (resolve, reject) {
            if (item.getAllInternetHeadersAsync) {
                // Mailbox 1.8
                item.getAllInternetHeadersAsync(function (result) {
                    if (result.status === Office.AsyncResultStatus.Succeeded) {
                        resolve(result.value || '');
                    } else {
                        reject(new Error(result.error.message));
                    }
                });
            } else {
                // Older hosts — headers not available via JS
                resolve('');
            }
        });
    }

    // ─────────────────────────────── GoPhish integration ────────────────────────

    /**
     * Mirrors GoPhishIntegration.setReportURL(headers, type).
     * Looks for the custom header (X-SENTINEL-AJSMN: <userId>) in the raw headers
     * and builds  https://<gophishUrl>/report?rid=<userId>&type=<type>.
     *
     * @returns {string|null} The report URL, or null if the header was not found.
     */
    function setGoPhishReportURL(headers, type) {
        if (!headers) return null;
        var cfg = ADGConfig;
        var pattern = new RegExp(escapeRegExp(cfg.gophishCustomHeader) + ':\\s*([0-9a-zA-Z]+)', 'i');
        var match = pattern.exec(headers);
        if (match && match[1]) {
            var userId = match[1].trim();
            var reportUrl = cfg.gophishUrl + '/report?rid=' + userId + '&type=' + type;
            console.log('[ADGSentinel] GoPhish report URL:', reportUrl);
            return reportUrl;
        }
        return null;
    }

    /**
     * POSTs the report payload to ADGConfig.apiEndpoint (http://localhost/api/report).
     * Payload: { tag: 'Phishing'|'Spam'|'Legitimate', details: { subject, from, to, itemId, headers, ... } }
     *
     * @param {'Phishing'|'Spam'|'Legitimate'} tag
     * @param {object} details  collected message metadata
     * @returns {Promise<void>}
     */
    async function postReport(tag, details) {
        var endpoint = ADGConfig.apiEndpoint;
        if (!endpoint) { console.warn('[ADGSentinel] apiEndpoint not configured, skipping POST'); return; }

        var payload = {
            tag: tag,
            details: {
                subject: details.subject,
                from: details.from,
                to: details.to,
                itemId: details.itemId,
                hasAttachments: details.attachments && details.attachments.length > 0,
                attachmentCount: details.attachments ? details.attachments.length : 0,
                attachmentNames: details.attachments ? details.attachments.map(function (a) { return a.name || ''; }) : [],
                headers: details.headers || '',
            },
            reportedAt: new Date().toISOString(),
            reporter: (Office.context.mailbox.userProfile && Office.context.mailbox.userProfile.emailAddress) || '',
            pluginVersion: ADGConfig.pluginVersion,
        };

        var resp = await fetch(endpoint, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload),
        });

        if (!resp.ok) {
            throw new Error('API responded ' + resp.status + ' ' + resp.statusText);
        }

        console.log('[ADGSentinel] Report posted to', endpoint, '— status', resp.status);
    }

    /**
     * Mirrors GoPhishIntegration.sendReportNotificationToServer().
     * GETs the GoPhish report URL so the campaign portal records the click.
     */
    function sendGoPhishNotification(reportUrl) {
        return fetch(reportUrl, { method: 'GET', mode: 'no-cors' });
    }

    // ─────────────────────────────── Recipient routing ──────────────────────────

    /**
     * Mirrors DetermineRecipient():
     *   - If NOT a GoPhish campaign AND neither sentinel header is present
     *     → route to SpamReportEmail
     *   - Otherwise → route to InfoSec team
     *
     * @param {string} headers       Raw internet headers
     * @param {string|null} goPhishUrl  null when no GoPhish campaign detected
     * @returns {string} email address / display name of the recipient
     */
    function determineRecipient(headers, goPhishUrl) {
        var hasAJSMN = headers && headers.toLowerCase().indexOf(ADGConfig.gophishCustomHeader.toLowerCase()) >= 0;
        var hasURL = headers && headers.toLowerCase().indexOf(ADGConfig.gophishUrlHeader.toLowerCase()) >= 0;

        if (goPhishUrl === null && !hasAJSMN && !hasURL) {
            return ADGConfig.spamReportEmail || ADGConfig.infosecEmail;
        }
        return ADGConfig.infosecEmail;
    }

    // ─────────────────────────────── Report email body builder ──────────────────

    /**
     * Builds the plain-text report body, mirroring:
     *   GetCurrentUserInfos() + GetBasicInfo() + GetURLsAndAttachmentsInfo() + GetPluginDetails()
     */
    function buildReportEmailBody(type, details, isGoPhishCampaign) {
        var lines = [];

        lines.push('Type: ' + type);
        lines.push('');

        // ── GetCurrentUserInfos equivalent ──────────────────────────────────────
        lines.push('---------- User Information ----------');
        lines.push(' - Agent: Outlook Office.js Add-in');
        lines.push(' - Plugin Version: ' + ADGConfig.pluginVersion);
        if (Office.context.mailbox.userProfile) {
            var profile = Office.context.mailbox.userProfile;
            lines.push(' - Name: ' + (profile.displayName || 'N/A'));
            lines.push(' - Email: ' + (profile.emailAddress || 'N/A'));
        }
        lines.push('');

        // ── GetBasicInfo equivalent ─────────────────────────────────────────────
        lines.push('---------- Basic Info ----------');
        lines.push(' - Subject: ' + (details.subject || '(none)'));
        lines.push(' - From: ' + details.from);
        lines.push(' - To: ' + (details.to.join(', ') || 'N/A'));
        lines.push(' - GoPhish Campaign: ' + (isGoPhishCampaign ? 'Yes' : 'No'));
        lines.push('');

        // ── GetURLsAndAttachmentsInfo equivalent ────────────────────────────────
        lines.push('---------- URLs and Attachments ----------');
        lines.push(' # of Attachments: ' + (details.attachments ? details.attachments.length : 0));
        if (details.attachments && details.attachments.length > 0) {
            details.attachments.forEach(function (a) {
                lines.push('   --> Attachment: ' + (a.name || 'unnamed') + ' (' + (a.attachmentType || 'unknown') + ')');
            });
        }
        lines.push('');

        // ── Raw internet headers ──────────────────────────────────────────────
        if (details.headers) {
            lines.push('---------- Headers ----------');
            lines.push(details.headers);
            lines.push('');
        }

        // ── GetPluginDetails equivalent ──────────────────────────────────────────
        lines.push('---------- Report Phishing Plugin ----------');
        lines.push(' - Version: ' + ADGConfig.pluginVersion);
        lines.push(' - Usage: Report phishing emails to the Information Security Team.');
        lines.push(' - Support: ' + ADGConfig.supportEmail);

        return lines.join('\n');
    }

    // ─────────────────────────────── Spam: move to Junk ─────────────────────────

    /**
     * Mirrors VSTO: mail.Move(ns.GetDefaultFolder(olFolderJunk))
     * Uses the mailbox REST API to move the message.
     *
     * @param {Office.MessageRead} item
     * @param {function(boolean)} callback  called with true on success
     */
    function moveToJunk(item, callback) {
        Office.context.mailbox.getCallbackTokenAsync({ isRest: true }, function (tokenResult) {
            if (tokenResult.status !== Office.AsyncResultStatus.Succeeded) {
                console.warn('[ADGSentinel] Could not get REST token:', tokenResult.error.message);
                callback(false);
                return;
            }
            var token = tokenResult.value;
            var restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
            var restUrl = Office.context.mailbox.restUrl.replace(/\/$/, '');

            fetch(restUrl + '/v2.0/me/messages/' + restId + '/move', {
                method: 'POST',
                headers: {
                    'Authorization': 'Bearer ' + token,
                    'Content-Type': 'application/json',
                },
                body: JSON.stringify({ destinationId: 'JunkEmail' }),
            })
                .then(function (resp) { callback(resp.ok); })
                .catch(function (err) {
                    console.warn('[ADGSentinel] Move to junk failed:', err);
                    callback(false);
                });
        });
    }

    // ─────────────────────────────── Confirmation dialog ────────────────────────

    /**
     * Shows a confirmation dialog using Office.context.ui.displayDialogAsync.
     * Falls back to true (auto-confirm) if dialogs are unsupported.
     *
     * @param {string} message
     * @param {function(boolean)} callback
     */
    function showConfirmDialog(message, callback) {
        var params = encodeURIComponent(message);
        var url = 'https://saskatoonapi.adgstaging.in/src/confirm.html?msg=' + params;

        try {
            Office.context.ui.displayDialogAsync(
                url,
                { height: 25, width: 35, displayInIframe: true },
                function (result) {
                    if (result.status === Office.AsyncResultStatus.Failed) {
                        // displayDialogAsync not supported in this host — proceed without confirm
                        console.warn('[ADGSentinel] displayDialogAsync failed, auto-confirming:', result.error.code);
                        callback(true);
                        return;
                    }
                    var dialog = result.value;
                    dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (args) {
                        dialog.close();
                        callback(args.message === 'confirmed');
                    });
                    dialog.addEventHandler(Office.EventType.DialogEventReceived, function (args) {
                        // User closed the dialog without clicking (e.g. pressed Esc or X)
                        if (args.error === 12006) callback(false);
                    });
                }
            );
        } catch (e) {
            // Synchronous fallback if displayDialogAsync throws (very old hosts)
            callback(true);
        }
    }

    // ─────────────────────────────── Notification helper ────────────────────────

    /**
     * Adds or replaces a status notification bar on the current mail item.
     * Mirrors VSTO MessageBox.Show() for informational messages.
     *
     * @param {string} key     unique key (replaces existing notification with the same key)
     * @param {string} message text shown to the user under the email
     */
    function setNotification(key, message) {
        try {
            var mailbox = Office.context && Office.context.mailbox;
            var item = mailbox && mailbox.item;
            if (!item || !item.notificationMessages) { console.log('[ADGSentinel]', message); return; }
            var nm = item.notificationMessages;
            nm.replaceAsync(key, {
                type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
                message: message,
                icon: 'Icon.32x32',
                persistent: false,
            });
        } catch (e) {
            console.log('[ADGSentinel]', message);
        }
    }

    // ─────────────────────────────── Utilities ───────────────────────────────────

    function plainToHtml(text) {
        return '<pre style="font-family:monospace;font-size:12px">'
            + text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
            + '</pre>';
    }

    function escapeRegExp(str) {
        return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }

    // ─────────────────────────────── Office bootstrap ────────────────────────────

    // Expose handlers globally so taskpane.js can invoke them directly
    // (Office.actions.associate is for ribbon command invocation only)
    window.ADGSentinel = {
        reportPhishing: reportPhishing,
        reportSpam: reportSpam,
        reportLegitimate: reportLegitimate,
    };

    Office.onReady(function () {
        // Register function names exactly as declared in manifest.xml <FunctionName>
        Office.actions.associate('reportPhishing', reportPhishing);
        Office.actions.associate('reportSpam', reportSpam);
        Office.actions.associate('reportLegitimate', reportLegitimate);

        console.log('[ADGSentinel] Command handlers registered and ready.');
    });

})();
