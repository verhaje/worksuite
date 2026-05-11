export class WordSpellingLanguageDialog {
  open(languages: string[], selectedLanguage: string | null): Promise<string | null> {
    return new Promise((resolve) => {
      const overlay = document.createElement('div');
      overlay.className = 'word-spelling-dialog-overlay';

      const modal = document.createElement('div');
      modal.className = 'word-spelling-dialog';
      modal.setAttribute('role', 'dialog');
      modal.setAttribute('aria-modal', 'true');
      modal.setAttribute('aria-label', 'Spelling language');

      const title = document.createElement('h3');
      title.className = 'word-spelling-dialog__title';
      title.textContent = 'Spelling language';

      const label = document.createElement('label');
      label.className = 'word-spelling-dialog__label';
      label.textContent = 'Dictionary language';
      label.htmlFor = 'word-spelling-language-select';

      const select = document.createElement('select');
      select.id = 'word-spelling-language-select';
      select.className = 'word-spelling-dialog__select';
      select.setAttribute('data-testid', 'word-spelling-language-select');

      const normalized = [...new Set(languages)].sort((a, b) => a.localeCompare(b));
      for (const language of normalized) {
        const option = document.createElement('option');
        option.value = language;
        option.textContent = language;
        select.appendChild(option);
      }

      if (selectedLanguage && normalized.includes(selectedLanguage)) {
        select.value = selectedLanguage;
      } else if (normalized.length > 0) {
        select.value = normalized[0];
      }

      const actions = document.createElement('div');
      actions.className = 'word-spelling-dialog__actions';

      const cancelBtn = document.createElement('button');
      cancelBtn.type = 'button';
      cancelBtn.className = 'btn btn--ghost';
      cancelBtn.textContent = 'Cancel';

      const applyBtn = document.createElement('button');
      applyBtn.type = 'button';
      applyBtn.className = 'btn btn--primary';
      applyBtn.textContent = 'Apply';

      actions.appendChild(cancelBtn);
      actions.appendChild(applyBtn);

      modal.appendChild(title);
      modal.appendChild(label);
      modal.appendChild(select);
      modal.appendChild(actions);
      overlay.appendChild(modal);
      document.body.appendChild(overlay);

      const close = (value: string | null): void => {
        overlay.remove();
        resolve(value);
      };

      cancelBtn.addEventListener('click', () => close(null));
      applyBtn.addEventListener('click', () => close(select.value || null));
      overlay.addEventListener('click', (event) => {
        if (event.target === overlay) close(null);
      });
      window.addEventListener(
        'keydown',
        (event) => {
          if (event.key === 'Escape') {
            close(null);
          }
        },
        { once: true },
      );

      select.focus();
    });
  }
}
