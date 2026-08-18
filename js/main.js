(function () {
  const LANGUAGES = [
    { code: "es", label: "SPANISH" },
    { code: "vi", label: "VIETNAMESE" },
    { code: "mn", label: "MONGOLIAN" },
    { code: "zh-CN", label: "SIMPLIFIED CHINESE" },
  ];

  const els = {
    apiKeyInput: document.getElementById("apiKeyInput"),
    saveKeyBtn: document.getElementById("saveKeyBtn"),
    keyStatus: document.getElementById("keyStatus"),
    step2Hint: document.getElementById("step2Hint"),
    chooseFolderBtn: document.getElementById("chooseFolderBtn"),
    folderStatus: document.getElementById("folderStatus"),
    fileInput: document.getElementById("fileInput"),
    fileQueue: document.getElementById("fileQueue"),
    translateBtn: document.getElementById("translateBtn"),
    overallStatus: document.getElementById("overallStatus"),
    logPanel: document.getElementById("logPanel"),
    log: document.getElementById("log"),
  };

  // Chrome/Edge can save straight into a folder (File System Access API).
  // Firefox/Safari don't support that, so they get a single zip download instead.
  const hasFolderPicker = !!window.showDirectoryPicker;

  let dirHandle = null;
  let queue = []; // { id, file, baseName, langState: { [code]: {status, message} } }
  let translating = false;

  function log(message) {
    els.logPanel.hidden = false;
    const time = new Date().toLocaleTimeString();
    els.log.textContent += "[" + time + "] " + message + "\n";
    els.log.scrollTop = els.log.scrollHeight;
  }

  function makeLangState() {
    const state = {};
    for (const lang of LANGUAGES) state[lang.code] = { status: "pending", message: "" };
    return state;
  }

  function updateTranslateBtn() {
    const apiKey = App.store.getApiKey();
    const folderReady = hasFolderPicker ? !!dirHandle : true;
    els.translateBtn.disabled = translating || !apiKey || !folderReady || queue.length === 0;
  }

  function renderQueue() {
    els.fileQueue.innerHTML = "";
    for (const item of queue) {
      const li = document.createElement("li");
      li.className = "file-item";

      const nameRow = document.createElement("div");
      nameRow.className = "file-item-name";
      const nameSpan = document.createElement("span");
      nameSpan.textContent = item.file.name;
      nameRow.appendChild(nameSpan);

      const removeBtn = document.createElement("button");
      removeBtn.className = "remove-btn";
      removeBtn.textContent = "Remove";
      removeBtn.disabled = translating;
      removeBtn.addEventListener("click", () => {
        queue = queue.filter((q) => q.id !== item.id);
        renderQueue();
        updateTranslateBtn();
      });
      nameRow.appendChild(removeBtn);
      li.appendChild(nameRow);

      const langRow = document.createElement("div");
      langRow.className = "lang-row";
      for (const lang of LANGUAGES) {
        const chip = document.createElement("span");
        const state = item.langState[lang.code];
        chip.className = "lang-chip " + (state.status === "pending" ? "" : state.status);
        chip.textContent = lang.label + (state.message ? " — " + state.message : "");
        langRow.appendChild(chip);
      }
      li.appendChild(langRow);

      els.fileQueue.appendChild(li);
    }
  }

  function setLangState(item, code, status, message) {
    item.langState[code] = { status, message: message || "" };
    renderQueue();
  }

  // --- API key ---

  function initApiKey() {
    els.apiKeyInput.value = App.store.getApiKey();
    if (els.apiKeyInput.value) {
      els.keyStatus.textContent = "Saved key loaded";
      els.keyStatus.className = "status-text ok";
    }
  }

  els.saveKeyBtn.addEventListener("click", () => {
    const value = els.apiKeyInput.value.trim();
    App.store.setApiKey(value);
    els.keyStatus.textContent = value ? "Saved" : "Cleared";
    els.keyStatus.className = "status-text " + (value ? "ok" : "");
    updateTranslateBtn();
  });

  // --- Folder ---

  els.chooseFolderBtn.addEventListener("click", async () => {
    try {
      dirHandle = await window.showDirectoryPicker({ mode: "readwrite" });
      els.folderStatus.textContent = "Saving into: " + dirHandle.name;
      els.folderStatus.className = "status-text ok";
    } catch (e) {
      if (e.name !== "AbortError") {
        els.folderStatus.textContent = "Could not access folder: " + e.message;
        els.folderStatus.className = "status-text error";
      }
    }
    updateTranslateBtn();
  });

  // --- File queue ---

  els.fileInput.addEventListener("change", () => {
    for (const file of Array.from(els.fileInput.files)) {
      if (!/\.docx$/i.test(file.name)) {
        log("Skipped \"" + file.name + "\" — not a .docx file.");
        continue;
      }
      queue.push({
        id: "f" + Date.now() + Math.random().toString(36).slice(2),
        file,
        baseName: file.name.replace(/\.docx$/i, ""),
        langState: makeLangState(),
      });
    }
    els.fileInput.value = "";
    renderQueue();
    updateTranslateBtn();
  });

  // --- Translation ---

  async function saveToFolder(filename, blob) {
    const fileHandle = await dirHandle.getFileHandle(filename, { create: true });
    const writable = await fileHandle.createWritable();
    await writable.write(blob);
    await writable.close();
  }

  function downloadBlob(filename, blob) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  // Returns { filename, blob } for one translated worksheet; does not save it.
  async function translateFileToLanguage(item, arrayBuffer, lang, apiKey) {
    setLangState(item, lang.code, "working", "reading");
    const { zip, parts } = await App.docx.load(arrayBuffer.slice(0));
    const runs = App.docx.collectTranslatableRuns(parts);
    const texts = runs.map((r) => r.text);

    setLangState(item, lang.code, "working", "translating " + texts.length + " text runs");
    const translated = await App.translate.translateBatch(texts, lang.code, apiKey, (done, total) => {
      setLangState(item, lang.code, "working", "translating " + done + "/" + total);
    });

    App.docx.applyTranslatedRuns(runs, translated);
    const blob = await App.docx.serialize(zip, parts);
    const filename = item.baseName + " - " + lang.label + ".docx";
    return { filename, blob };
  }

  els.translateBtn.addEventListener("click", async () => {
    const apiKey = App.store.getApiKey();
    if (!apiKey || queue.length === 0) return;
    if (hasFolderPicker && !dirHandle) return;

    translating = true;
    updateTranslateBtn();

    const outputZip = hasFolderPicker ? null : new JSZip();

    let fileIndex = 0;
    for (const item of queue) {
      fileIndex++;
      els.overallStatus.textContent = "File " + fileIndex + " of " + queue.length + ": " + item.file.name;
      let arrayBuffer;
      try {
        arrayBuffer = await item.file.arrayBuffer();
      } catch (e) {
        log("Could not read \"" + item.file.name + "\": " + e.message);
        for (const lang of LANGUAGES) setLangState(item, lang.code, "error", "read failed");
        continue;
      }

      for (const lang of LANGUAGES) {
        try {
          const { filename, blob } = await translateFileToLanguage(item, arrayBuffer, lang, apiKey);
          if (outputZip) {
            setLangState(item, lang.code, "working", "adding to zip");
            outputZip.file(filename, blob);
          } else {
            setLangState(item, lang.code, "working", "saving");
            await saveToFolder(filename, blob);
          }
          setLangState(item, lang.code, "done", outputZip ? "in zip" : "saved");
          log((outputZip ? "Added \"" : "Saved \"") + filename + "\"" + (outputZip ? " to zip" : ""));
        } catch (e) {
          setLangState(item, lang.code, "error", e.message);
          log("Error translating \"" + item.file.name + "\" to " + lang.label + ": " + e.message);
        }
      }
    }

    if (outputZip) {
      els.overallStatus.textContent = "Zipping translated worksheets…";
      const zipBlob = await outputZip.generateAsync({ type: "blob" });
      const zipName = "Translated Worksheets - " + new Date().toISOString().slice(0, 10) + ".zip";
      downloadBlob(zipName, zipBlob);
      log("Downloaded \"" + zipName + "\"");
    }

    els.overallStatus.textContent = "Done.";
    translating = false;
    updateTranslateBtn();
  });

  // --- Init ---

  if (!hasFolderPicker) {
    els.step2Hint.textContent = "Your browser can't save straight into a folder, so translated worksheets will be bundled into one .zip file for you to download and unzip wherever you like.";
    els.chooseFolderBtn.hidden = true;
    els.folderStatus.hidden = true;
    els.translateBtn.textContent = "Translate & Download ZIP";
  }
  initApiKey();
  updateTranslateBtn();
})();
