(function () {
  const STORAGE_KEY = 'ssi_lang';
  const DEFAULT_LANG = 'es';
  let currentLang = localStorage.getItem(STORAGE_KEY) || DEFAULT_LANG;

  if (!window.SSI_TRANSLATIONS || !window.SSI_TRANSLATIONS[currentLang]) {
    currentLang = DEFAULT_LANG;
  }

  function resolvePath(obj, key) {
    return key.split('.').reduce((acc, part) => (acc && acc[part] !== undefined ? acc[part] : undefined), obj);
  }

  function t(key, vars) {
    const dict = (window.SSI_TRANSLATIONS && window.SSI_TRANSLATIONS[currentLang]) || {};
    const fallback = (window.SSI_TRANSLATIONS && window.SSI_TRANSLATIONS[DEFAULT_LANG]) || {};
    let str = resolvePath(dict, key);
    if (str === undefined) {
      str = resolvePath(fallback, key);
    }
    if (str === undefined) {
      return key;
    }
    if (vars && typeof str === 'string') {
      Object.keys(vars).forEach((k) => {
        str = str.replace(new RegExp('\\{' + k + '\\}', 'g'), String(vars[k]));
      });
    }
    return str;
  }

  function applyTranslations() {
    document.documentElement.lang = currentLang;

    document.querySelectorAll('[data-i18n]').forEach((el) => {
      const key = el.getAttribute('data-i18n');
      if (key) {
        el.textContent = t(key);
      }
    });

    document.querySelectorAll('[data-i18n-placeholder]').forEach((el) => {
      const key = el.getAttribute('data-i18n-placeholder');
      if (key) {
        el.setAttribute('placeholder', t(key));
      }
    });

    document.querySelectorAll('[data-i18n-title]').forEach((el) => {
      const key = el.getAttribute('data-i18n-title');
      if (key) {
        el.setAttribute('title', t(key));
      }
    });
  }

  function setLanguage(lang) {
    if (!window.SSI_TRANSLATIONS || !window.SSI_TRANSLATIONS[lang]) {
      return;
    }
    currentLang = lang;
    localStorage.setItem(STORAGE_KEY, lang);
    applyTranslations();
    window.dispatchEvent(new CustomEvent('ssi:languageChanged', { detail: { lang } }));
  }

  function getLanguage() {
    return currentLang;
  }

  window.SSI_I18N = {
    t,
    setLanguage,
    getLanguage,
    applyTranslations
  };
})();
