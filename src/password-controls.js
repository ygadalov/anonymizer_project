/* Passwords for new spreadsheet keys stay in the form until it is reset. */
(() => {
  const { $, toast } = window.RedactUI;
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghjkmnpqrstuvwxyz23456789!@#$%&+-_';
  const resets = new Map();

  function generate() {
    // The alphabet contains 64 characters, so each byte gives an unbiased choice.
    const bytes = crypto.getRandomValues(new Uint8Array(24));
    return Array.from(bytes, byte => alphabet[byte % alphabet.length]).join('');
  }

  function copySelection(value) {
    const previousFocus = document.activeElement;
    const field = document.createElement('textarea');
    field.className = 'password-clipboard-fallback';
    field.readOnly = true;
    field.value = value;
    document.body.append(field);
    try {
      field.select();
      return document.execCommand('copy');
    } finally {
      field.value = '';
      field.remove();
      previousFocus?.focus({ preventScroll: true });
    }
  }

  async function copyPassword(value) {
    if(navigator.clipboard?.writeText) {
      try { await navigator.clipboard.writeText(value); return true; }
      catch { /* Local HTML can use the selection-based copy path. */ }
    }
    try { return copySelection(value); }
    catch { return false; }
  }

  for(const controls of document.querySelectorAll('.password-create')) {
    const input = $(controls.dataset.password);
    const repeat = controls.dataset.repeat ? $(controls.dataset.repeat) : null;
    const eye = controls.querySelector('[data-password-eye]');
    const copy = controls.querySelector('[data-password-copy]');
    const paint = () => { copy.disabled = !input.value; };
    const reveal = visible => {
      const label = visible ? 'Скрыть пароль' : 'Показать пароль';
      input.type = visible ? 'text' : 'password';
      eye.setAttribute('aria-label', label);
      eye.title = label;
      eye.querySelector('use').setAttribute('href', visible ? '#i-eye-off' : '#i-eye');
    };

    input.addEventListener('input', paint);
    input.addEventListener('change', paint);
    eye.addEventListener('click', () => reveal(input.type === 'password'));
    copy.addEventListener('click', async () => {
      if(!input.value) return;
      if(await copyPassword(input.value)) toast('Пароль скопирован', 2000);
      else toast('Не удалось скопировать пароль. Покажите его и скопируйте вручную.', 6000, 'error');
    });
    controls.querySelector('[data-password-generate]').addEventListener('click', () => {
      let password;
      try { password = generate(); }
      catch { toast('Не удалось сгенерировать пароль. Введите его вручную.', 6000, 'error'); return; }
      reveal(false);
      input.value = password;
      if(repeat) repeat.value = password;
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
    resets.set(input.id, () => {
      input.value = '';
      if(repeat) repeat.value = '';
      reveal(false);
      paint();
    });
    paint();
  }
  window.RedactPassword = { reset: id => resets.get(id)?.() };
  window.addEventListener('redact-file-reset', () => window.RedactPassword.reset('keyPass'));
})();
