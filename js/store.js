// Tiny localStorage-backed settings store.
window.App = window.App || {};

(function () {
  const KEY = "worksheetTranslator.v1";

  function load() {
    try {
      return JSON.parse(localStorage.getItem(KEY)) || {};
    } catch (e) {
      return {};
    }
  }

  function save(data) {
    localStorage.setItem(KEY, JSON.stringify(data));
  }

  App.store = {
    getApiKey() {
      return load().apiKey || "";
    },
    setApiKey(key) {
      const data = load();
      data.apiKey = key;
      save(data);
    },
  };
})();
