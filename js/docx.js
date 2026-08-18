// Reads a .docx (a zip of OOXML parts), finds every translatable text run,
// and lets the caller swap in translated text while preserving all original
// formatting/structure (fonts, bold, tables, images, etc. are untouched —
// only the text inside <w:t> runs changes).
window.App = window.App || {};

(function () {
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const XML_NS = "http://www.w3.org/XML/1998/namespace";
  const PART_PATTERN = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;

  async function load(arrayBuffer) {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const parts = [];

    for (const name of Object.keys(zip.files)) {
      if (!PART_PATTERN.test(name)) continue;
      const file = zip.file(name);
      if (!file) continue;

      const xmlString = await file.async("string");
      const dom = new DOMParser().parseFromString(xmlString, "application/xml");
      if (dom.getElementsByTagName("parsererror").length) {
        throw new Error("Could not parse " + name + " — the file may not be a valid .docx");
      }

      const textEls = Array.from(dom.getElementsByTagNameNS(W_NS, "t"));
      parts.push({ name, dom, textEls });
    }

    if (!parts.some((p) => p.name === "word/document.xml")) {
      throw new Error("This doesn't look like a Word .docx file (no word/document.xml found).");
    }

    return { zip, parts };
  }

  // Flat, ordered list of { part, el, text } for every run with non-blank text.
  function collectTranslatableRuns(parts) {
    const runs = [];
    for (const part of parts) {
      for (const el of part.textEls) {
        const text = el.textContent;
        if (text && text.trim() !== "") {
          runs.push({ part, el, text });
        }
      }
    }
    return runs;
  }

  function applyTranslatedRuns(runs, translatedTexts) {
    if (translatedTexts.length !== runs.length) {
      throw new Error("Translation count mismatch: expected " + runs.length + " got " + translatedTexts.length);
    }
    runs.forEach((run, i) => {
      run.el.textContent = translatedTexts[i];
      run.el.setAttributeNS(XML_NS, "xml:space", "preserve");
    });
  }

  async function serialize(zip, parts) {
    const serializer = new XMLSerializer();
    for (const part of parts) {
      const xmlString = serializer.serializeToString(part.dom);
      zip.file(part.name, xmlString);
    }
    return zip.generateAsync({ type: "blob" });
  }

  App.docx = { load, collectTranslatableRuns, applyTranslatedRuns, serialize };
})();
