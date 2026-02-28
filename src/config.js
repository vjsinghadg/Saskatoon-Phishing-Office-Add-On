/* config.js — ADGSentinel Reporter settings
   Mirrors Properties/Settings.settings from the VSTO add-in.
   Update these values for your environment before deploying.
*/
window.ADGConfig = {
    /* Recipient of phishing / legitimate reports (infosec_email setting) */
    infosecEmail: 'Information Security Team <ankit.bisht@adgonline.in>',

    /* Recipient of spam reports when no sentinel headers are present
       (ConfigurationManager.AppSettings["SpamReportEmail"]) */
    spamReportEmail: 'spam-reports@adgonline.in',

    /* Support email for add-in errors (support_email setting) */
    supportEmail: 'Plugin Support <ankit.bisht@adgonline.in>',

    /* ── Local API endpoint ─────────────────────────────────────────────────
       POST /api/report receives { tag, details } JSON from every report action.
       Change this to your production URL before deploying.                    */
    apiEndpoint: 'https://saskaatoon.ca/report',

    /* GoPhish base URL (gophish_url setting).
       The add-in will GET <gophishUrl>/report?rid=<userId>&type=<type>
       when a GoPhish campaign header is detected in the email.                */
    gophishUrl: 'https://saskaatoon.ca/',

    /* Custom email header that contains the GoPhish campaign user ID
       e.g. "X-SENTINEL-AJSMN: abc123"   (gophish_custom_header setting) */
    gophishCustomHeader: 'X-SENTINEL-AJSMN',

    /* Header that signals a sentinel/simulated URL is present
       (gophish_url_header setting) */
    gophishUrlHeader: 'X-SENTINEL-URL',

    /* Plugin version string shown in report body */
    pluginVersion: 'V1.1 (Office.js)',
};
