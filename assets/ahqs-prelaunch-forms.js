(function () {
  'use strict';
  document.querySelectorAll('form[data-ahqs-form]').forEach(function (form) {
    const status = form.querySelector('[data-form-status]');
    const button = form.querySelector('button[type="submit"]');
    if (!status || !button || !window.fetch || !window.FormData) return;
    const idleText = button.textContent;
    let pending = false;
    form.addEventListener('submit', async function (event) {
      event.preventDefault();
      if (pending || !form.reportValidity()) return;
      pending = true;
      button.disabled = true;
      button.textContent = 'Sending…';
      status.textContent = '';
      const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
      const timeout = controller && setTimeout(function () { controller.abort(); }, 15000);
      try {
        const options = {
          method: 'POST',
          body: new FormData(form),
          headers: { Accept: 'application/json' }
        };
        if (controller) options.signal = controller.signal;
        const response = await fetch(form.action, options);
        if (!response.ok) throw new Error('Form not accepted');
        const body = await response.json();
        if (!body || (body.ok !== true && body.ok !== 'true') || (body.errors && body.errors.length)) {
          throw new Error('Form receipt not confirmed');
        }
        status.textContent = status.dataset.success;
        form.reset();
        if (form.id === 'ahqs-inquiry-form' && typeof window.gtag === 'function') {
          try { window.gtag('event', 'inquiry_form_submitted'); } catch (_) {}
        }
      } catch (_) {
        status.textContent = status.dataset.error;
      } finally {
        if (timeout) clearTimeout(timeout);
        button.textContent = idleText;
        button.disabled = false;
        pending = false;
      }
    });
  });
}());
