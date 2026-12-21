/* GridToSheet — lightweight click events for GA4 (only after consent update).
   Counts Chrome Web Store and Gumroad link clicks. No table data is ever sent. */
(function () {
  'use strict';

  function track(name, params) {
    if (typeof window.gtag !== 'function') return;
    try { window.gtag('event', name, params || {}); } catch (err) { /* analytics must never break the page */ }
  }

  if (typeof document === 'undefined') return;

  document.addEventListener('click', function (event) {
    var target = event.target;
    var anchor = target && target.closest ? target.closest('a[href]') : null;
    if (!anchor) return;
    var href = anchor.getAttribute('href') || '';
    var page = window.location && window.location.pathname ? window.location.pathname : '';
    if (href.indexOf('chromewebstore.google.com') !== -1) {
      track('extension_cta_click', { page: page, link_id: anchor.id || 'store_link' });
    } else if (href.indexOf('gumroad.com') !== -1) {
      track('pro_cta_click', { page: page, link_id: anchor.id || 'pro_link' });
    }
  });
})();
