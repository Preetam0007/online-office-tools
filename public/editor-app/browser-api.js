/* ============================================================
   Docs Editor — browser bridge for window.officeAPI
   Desktop app ke Electron preload ko browser me replace karta hai:
   file open/save, image picker, print, PDF (print dialog) aur
   clipboard — sab kuch bina install, browser ke andar.
   ============================================================ */
(function () {
  "use strict";

  var handles = Object.create(null); // path -> FileSystemFileHandle (jahan support ho)

  function safeName(name) {
    return String(name || "Document").replace(/[\\/:*?"<>|]+/g, "-").trim() || "Document";
  }

  function extOf(name) {
    var m = String(name || "").match(/\.[^.\\/]+$/);
    return m ? m[0].toLowerCase() : "";
  }

  function mimeFor(ext) {
    if (ext === ".html" || ext === ".htm") return "text/html;charset=utf-8";
    if (ext === ".txt") return "text/plain;charset=utf-8";
    return "application/msword";
  }

  function downloadBlob(name, content, ext) {
    var blob = new Blob([content], { type: mimeFor(ext) });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = name;
    a.rel = "noopener";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () {
      URL.revokeObjectURL(url);
    }, 5000);
  }

  /* ---------------- pick a file ---------------- */

  function pickFile(accept) {
    return new Promise(function (resolve) {
      var input = document.createElement("input");
      input.type = "file";
      if (accept) input.accept = accept;
      input.style.position = "fixed";
      input.style.left = "-9999px";
      input.style.top = "0";
      document.body.appendChild(input);

      var done = false;
      function finish(value) {
        if (done) return;
        done = true;
        input.remove();
        resolve(value);
      }

      input.addEventListener("change", function () {
        finish(input.files && input.files[0] ? input.files[0] : null);
      });
      input.addEventListener("cancel", function () {
        finish(null);
      });
      window.addEventListener(
        "focus",
        function () {
          setTimeout(function () {
            if (!done && (!input.files || !input.files.length)) finish(null);
          }, 500);
        },
        { once: true },
      );

      input.click();
    });
  }

  /* ---------------- text decoding ---------------- */

  function decodeBytes(buffer) {
    var bytes = new Uint8Array(buffer);
    var text;
    try {
      text = new TextDecoder("utf-8", { fatal: false }).decode(bytes);
    } catch (e) {
      text = "";
    }
    if (text.indexOf("\uFFFD") !== -1) {
      try {
        text = new TextDecoder("windows-1252").decode(bytes);
      } catch (e) {
        /* utf-8 hi rahega */
      }
    }
    return text.replace(/^\uFEFF/, "");
  }

  /* ---------------- DOCX (text-only) ---------------- */

  async function inflateRaw(bytes) {
    if (typeof DecompressionStream === "undefined") {
      throw new Error("Is browser me DOCX import support nahi hai. .doc / .txt try karein.");
    }
    var stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function readDocxText(buffer) {
    var u8 = new Uint8Array(buffer);
    var view = new DataView(buffer);
    var EOCD = 0x06054b50;
    var eocd = -1;
    var lowest = Math.max(0, u8.length - 66000);
    for (var i = u8.length - 22; i >= lowest; i--) {
      if (view.getUint32(i, true) === EOCD) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) throw new Error("DOCX: zip directory nahi mila");

    var count = view.getUint16(eocd + 10, true);
    var off = view.getUint32(eocd + 16, true);
    var target = null;
    var decoder = new TextDecoder("utf-8");

    for (var n = 0; n < count; n++) {
      if (off + 46 > u8.length || view.getUint32(off, true) !== 0x02014b50) break;
      var method = view.getUint16(off + 10, true);
      var compSize = view.getUint32(off + 20, true);
      var nameLen = view.getUint16(off + 28, true);
      var extraLen = view.getUint16(off + 30, true);
      var commentLen = view.getUint16(off + 32, true);
      var localOff = view.getUint32(off + 42, true);
      var name = decoder.decode(u8.subarray(off + 46, off + 46 + nameLen)).replace(/\\/g, "/");
      if (name === "word/document.xml") {
        target = { method: method, compSize: compSize, localOff: localOff };
        break;
      }
      off += 46 + nameLen + extraLen + commentLen;
    }
    if (!target) throw new Error("DOCX: word/document.xml nahi mila");

    var lo = target.localOff;
    if (lo + 30 > u8.length || view.getUint32(lo, true) !== 0x04034b50) {
      throw new Error("DOCX: local header galat");
    }
    var lNameLen = view.getUint16(lo + 26, true);
    var lExtraLen = view.getUint16(lo + 28, true);
    var dataStart = lo + 30 + lNameLen + lExtraLen;
    var raw = u8.subarray(dataStart, dataStart + target.compSize);
    var xmlBytes = target.method === 0 ? raw : await inflateRaw(raw);

    var xml = new TextDecoder("utf-8").decode(xmlBytes);
    var s = xml
      .replace(/<w:tab\/>/g, "\t")
      .replace(/<w:br\/>/g, "\n")
      .replace(/<w:cr\/>/g, "\n")
      .replace(/<\/w:p>/g, "\n")
      .replace(/<[^>]+>/g, "")
      .replace(/&amp;/g, "&")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&#(\d+);/g, function (_m, d) {
        return String.fromCharCode(Number(d));
      })
      .replace(/&#x([0-9a-f]+);/gi, function (_m, h) {
        return String.fromCharCode(parseInt(h, 16));
      });
    return s.replace(/\n{3,}/g, "\n\n").trim();
  }

  /* ---------------- HTML import safety ---------------- */

  function sanitizeHtml(html) {
    var tpl = document.createElement("template");
    tpl.innerHTML = String(html || "");
    tpl.content
      .querySelectorAll("script, style, iframe, object, embed, link, meta, base, form")
      .forEach(function (node) {
        node.remove();
      });
    Array.prototype.forEach.call(tpl.content.querySelectorAll("*"), function (el) {
      Array.prototype.slice.call(el.attributes).forEach(function (attr) {
        var name = attr.name.toLowerCase();
        if (name.indexOf("on") === 0) el.removeAttribute(attr.name);
        if ((name === "href" || name === "src") && /^\s*javascript:/i.test(attr.value)) {
          el.removeAttribute(attr.name);
        }
      });
    });
    return tpl.innerHTML;
  }

  function parseOpenedFile(file, buffer) {
    var ext = extOf(file.name);
    if (ext === ".docx") {
      return readDocxText(buffer).then(function (text) {
        return { path: file.name, ext: ext, html: false, content: text };
      });
    }
    var text = decodeBytes(buffer);
    if (ext === ".doc" || ext === ".html" || ext === ".htm") {
      var m =
        text.match(/<div[^>]+id=["']doc["'][^>]*>([\s\S]*?)<\/div>\s*<\/body>/i) ||
        text.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
      if (m) return { path: file.name, ext: ext, html: true, content: sanitizeHtml(m[1]) };
    }
    return { path: file.name, ext: ext, html: false, content: text };
  }

  /* ---------------- save ---------------- */

  function readAsArrayBuffer(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () {
        resolve(reader.result);
      };
      reader.onerror = function () {
        reject(reader.error || new Error("File read fail"));
      };
      reader.readAsArrayBuffer(file);
    });
  }

  async function writeHandle(handle, content) {
    var writable = await handle.createWritable();
    await writable.write(content);
    await writable.close();
  }

  async function saveAs(content, defaultName, text) {
    var name = safeName(defaultName || "Document.doc");
    if (!extOf(name)) name += ".doc";
    var ext = extOf(name);
    var data = ext === ".txt" ? String(text == null ? "" : text) : content;

    if (window.showSaveFilePicker) {
      try {
        var handle = await window.showSaveFilePicker({ suggestedName: name });
        await writeHandle(handle, data);
        handles[name] = handle;
        if (handle.name && handle.name !== name) handles[handle.name] = handle;
        return { ok: true, path: handle.name || name, ext: ext };
      } catch (err) {
        if (err && err.name === "AbortError") return null;
        /* picker fail — download fallback */
      }
    }

    downloadBlob(name, data, ext);
    return { ok: true, path: name, ext: ext };
  }

  async function saveFile(filePath, content) {
    var name = safeName(filePath || "Document.doc");
    var ext = extOf(name);
    var handle = handles[name];
    if (handle) {
      try {
        if (handle.queryPermission) {
          var state = await handle.queryPermission({ mode: "readwrite" });
          if (state !== "granted" && handle.requestPermission) {
            state = await handle.requestPermission({ mode: "readwrite" });
          }
          if (state !== "granted") throw new Error("File permission nahi mili");
        }
        await writeHandle(handle, content);
        return { ok: true, path: handle.name || name };
      } catch (err) {
        /* fall through to download */
      }
    }
    downloadBlob(name, content, ext);
    return { ok: true, path: name };
  }

  /* ---------------- clipboard ---------------- */

  async function copyText(text) {
    var value = String(text == null ? "" : text);
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(value);
        return { ok: true };
      }
    } catch (e) {
      /* fallback niche */
    }
    try {
      var area = document.createElement("textarea");
      area.value = value;
      area.setAttribute("readonly", "");
      area.style.position = "fixed";
      area.style.top = "-1000px";
      area.style.opacity = "0";
      document.body.appendChild(area);
      area.select();
      var ok = document.execCommand("copy");
      area.remove();
      return { ok: ok };
    } catch (e) {
      return { ok: false };
    }
  }

  async function readText() {
    try {
      if (navigator.clipboard && navigator.clipboard.readText) {
        return (await navigator.clipboard.readText()) || "";
      }
    } catch (e) {
      /* permission nahi mili */
    }
    return "";
  }

  /* ---------------- image ---------------- */

  function pickImage() {
    return pickFile("image/*").then(function (file) {
      if (!file) return null;
      return new Promise(function (resolve) {
        var reader = new FileReader();
        reader.onload = function () {
          resolve({ dataUrl: String(reader.result || ""), name: file.name });
        };
        reader.onerror = function () {
          resolve(null);
        };
        reader.readAsDataURL(file);
      });
    });
  }

  /* ---------------- print / PDF ---------------- */

  function print() {
    setTimeout(function () {
      try {
        window.print();
      } catch (e) {
        /* ignore */
      }
    }, 60);
    return Promise.resolve({ ok: true });
  }

  function exportPDF() {
    setTimeout(function () {
      try {
        window.print();
      } catch (e) {
        /* ignore */
      }
    }, 60);
    return Promise.resolve({
      ok: true,
      path: 'Print dialog — destination me "Save as PDF" chunein',
    });
  }

  /* ---------------- public API ---------------- */

  window.officeAPI = {
    openFile: function () {
      return pickFile(".doc,.docx,.html,.htm,.txt,text/plain,text/html")
        .then(function (file) {
          if (!file) return null;
          return readAsArrayBuffer(file).then(
            function (buffer) {
              return parseOpenedFile(file, buffer);
            },
            function (err) {
              return { error: err && err.message ? err.message : "File read fail", path: file.name };
            },
          );
        })
        .catch(function (err) {
          return { error: err && err.message ? err.message : "Open fail" };
        });
    },
    saveFile: saveFile,
    saveAs: saveAs,
    pickImage: pickImage,
    print: print,
    exportPDF: exportPDF,
    quit: function () {
      return Promise.resolve({ ok: true });
    },
    pathInfo: function () {
      return Promise.resolve({ sep: "/", dirname: "/" });
    },
    copyText: copyText,
    readText: readText,
    onMenu: function () {
      return function () {};
    },
  };
})();
