/* Cloud Computing — Experiments (+AddExp, Word .docx import, viewer & lightbox) */
(function () {
  'use strict';

  var STORAGE_KEY = 'cc_custom_experiments_v1';
  var REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatText(raw) {
    var urlRe = /https?:\/\/[^\s<>)]+/g;
    var text = String(raw == null ? '' : raw);
    var out = '';
    var last = 0;
    var m;
    while ((m = urlRe.exec(text)) !== null) {
      out += escapeHtml(text.slice(last, m.index));
      out += '<a href="' + escapeHtml(m[0]) + '" target="_blank" rel="noopener">' + escapeHtml(m[0]) + '</a>';
      last = m.index + m[0].length;
    }
    out += escapeHtml(text.slice(last));
    return out;
  }

  function loadExperiments() {
    try {
      var raw = window.localStorage.getItem(STORAGE_KEY);
      var list = raw ? JSON.parse(raw) : [];
      return Array.isArray(list) ? list : [];
    } catch (err) {
      return [];
    }
  }

  function saveExperiments(list) {
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(list));
    } catch (err) {
      throw new Error('Browser storage is full. Try fewer or smaller pictures, or delete an old experiment first.');
    }
  }

  function countImages(blocks) {
    var total = 0;
    (blocks || []).forEach(function (b) {
      if (b.type === 'images' && Array.isArray(b.images)) total += b.images.length;
    });
    return total;
  }

  function nextExperimentLabel(list) {
    var max = 1;
    list.forEach(function (e) {
      var m = /^Exp\s+(\d+)$/i.exec(e.label || '');
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
    return 'Exp ' + (max + 1);
  }

  function isHeadingText(line) {
    var t = line.trim();
    if (!t || t.length > 170) return false;
    if (/^(step\s*\d+\b|question\s*\d+\b|exp(eriment)?\s*\d+\b|aim\b|objective\b|procedure\b|algorithm\b|output\s*:?$|result(s)?\b|conclusion\b|discussion\b)/i.test(t)) {
      return true;
    }
    if (t.length <= 95 && /[A-Za-z]/.test(t) && t === t.toUpperCase()) return true;
    return false;
  }

  function textToBlocks(text) {
    var lines = String(text || '').split(/\r?\n/);
    var blocks = [];
    var paraBuf = [];

    function flushPara() {
      if (paraBuf.length) {
        blocks.push({ type: 'p', text: paraBuf.join(' ').trim() });
        paraBuf = [];
      }
    }

    lines.forEach(function (rawLine) {
      var line = rawLine.trim();
      if (!line) {
        flushPara();
        return;
      }
      if (isHeadingText(line)) {
        flushPara();
        blocks.push({ type: 'h', text: line.replace(/:$/, '') });
      } else if (/^\d+[.)]\s+/.test(line) || /^[-*•]\s+/.test(line)) {
        flushPara();
        blocks.push({ type: 'p', text: line });
      } else {
        paraBuf.push(line);
      }
    });
    flushPara();
    return blocks;
  }

  function readAsDataUrl(blob) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(reader.result); };
      reader.onerror = function () { reject(new Error('Could not read image file.')); };
      reader.readAsDataURL(blob);
    });
  }

  function fileToCompressedDataUrl(fileOrBlob, maxWidth, quality) {
    var maxW = maxWidth || 1280;
    var q = quality || 0.86;

    if (fileOrBlob.size < 110 * 1024 && /^image\/(png|jpeg|webp|gif)$/.test(fileOrBlob.type)) {
      return readAsDataUrl(fileOrBlob);
    }

    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(fileOrBlob);
      var img = new Image();
      img.onload = function () {
        try {
          var w = img.naturalWidth || img.width;
          var h = img.naturalHeight || img.height;
          if (!w || !h) throw new Error('Empty image');
          var scale = Math.min(1, maxW / w, 1800 / h);
          if (scale === 1 && fileOrBlob.size < 350 * 1024) {
            URL.revokeObjectURL(url);
            readAsDataUrl(fileOrBlob).then(resolve, reject);
            return;
          }
          var cw = Math.max(1, Math.round(w * scale));
          var ch = Math.max(1, Math.round(h * scale));
          var canvas = document.createElement('canvas');
          canvas.width = cw;
          canvas.height = ch;
          var ctx = canvas.getContext('2d');
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, cw, ch);
          ctx.drawImage(img, 0, 0, cw, ch);
          URL.revokeObjectURL(url);
          resolve(canvas.toDataURL('image/jpeg', q));
        } catch (err) {
          URL.revokeObjectURL(url);
          reject(new Error('Could not process one of the pictures.'));
        }
      };
      img.onerror = function () {
        URL.revokeObjectURL(url);
        reject(new Error('One of the selected files is not a readable image.'));
      };
      img.src = url;
    });
  }

  /* ---------- Minimal .docx (ZIP) reader using native DecompressionStream ---------- */

  function unzipBuffer(buffer) {
    var bytes = new Uint8Array(buffer);
    var view = new DataView(buffer);

    // OLE2 header -> legacy .doc file
    if (bytes.length > 4 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
      throw new Error('This is an older .doc (Word 97–2003) file. Please open it in Word and “Save As” .docx, then import it again.');
    }

    var eocd = -1;
    var minPos = Math.max(0, bytes.length - 65557);
    for (var i = bytes.length - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    if (eocd === -1) throw new Error('This file is not a valid .docx document.');

    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Your browser cannot unzip .docx files here. Please use a current version of Chrome, Edge or Firefox.');
    }

    var count = view.getUint16(eocd + 10, true);
    var offset = view.getUint32(eocd + 16, true);
    var decoder = new TextDecoder('utf-8');
    var entries = [];

    for (var n = 0; n < count; n++) {
      if (offset + 46 > bytes.length || view.getUint32(offset, true) !== 0x02014b50) break;
      var method = view.getUint16(offset + 10, true);
      var compSize = view.getUint32(offset + 20, true);
      var nameLen = view.getUint16(offset + 28, true);
      var extraLen = view.getUint16(offset + 30, true);
      var commentLen = view.getUint16(offset + 32, true);
      var localOffset = view.getUint32(offset + 42, true);
      var name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLen));
      entries.push({ name: name, method: method, compSize: compSize, localOffset: localOffset });
      offset += 46 + nameLen + extraLen + commentLen;
    }

    var result = new Map();
    var chain = Promise.resolve();

    entries.forEach(function (entry) {
      chain = chain.then(function () {
        if (entry.name.slice(-1) === '/') return;
        var lo = entry.localOffset;
        if (view.getUint32(lo, true) !== 0x04034b50) return;
        var lNameLen = view.getUint16(lo + 26, true);
        var lExtraLen = view.getUint16(lo + 28, true);
        var dataStart = lo + 30 + lNameLen + lExtraLen;
        var raw = bytes.subarray(dataStart, dataStart + entry.compSize);

        if (entry.method === 0) {
          result.set(entry.name, raw.slice());
          return Promise.resolve();
        }
        if (entry.method === 8) {
          var ds = new DecompressionStream('deflate-raw');
          var stream = new Blob([raw]).stream().pipeThrough(ds);
          return new Response(stream).arrayBuffer().then(function (ab) {
            result.set(entry.name, new Uint8Array(ab));
          });
        }
        return Promise.resolve();
      });
    });

    return chain.then(function () { return result; });
  }

  function resolveZipPath(baseFile, target) {
    if (target.charAt(0) === '/') return target.slice(1);
    var parts = baseFile.split('/');
    parts.pop();
    target.split('/').forEach(function (seg) {
      if (!seg || seg === '.') return;
      if (seg === '..') parts.pop();
      else parts.push(seg);
    });
    return parts.join('/');
  }

  function insideFallback(node) {
    for (var p = node.parentNode; p && p.nodeType === 1; p = p.parentNode) {
      if (p.localName === 'Fallback') return true;
    }
    return false;
  }

  function paragraphText(pEl) {
    var parts = [];
    function walk(node) {
      for (var i = 0; i < node.childNodes.length; i++) {
        var child = node.childNodes[i];
        if (child.nodeType !== 1) continue;
        if (child.localName === 't') parts.push(child.textContent || '');
        else if (child.localName === 'tab') parts.push(' ');
        else if (child.localName === 'br' || child.localName === 'cr') parts.push('\n');
        else if (child.localName !== 'instrText') walk(child);
      }
    }
    walk(pEl);
    return parts.join('').replace(/[ \t]+/g, ' ').replace(/\s*\n\s*/g, '\n').trim();
  }

  function paraStyle(pEl) {
    var nodes = pEl.getElementsByTagName('*');
    for (var i = 0; i < nodes.length; i++) {
      if (nodes[i].localName === 'pStyle') {
        return nodes[i].getAttributeNS(W_NS, 'val') || nodes[i].getAttribute('w:val') || nodes[i].getAttribute('val') || '';
      }
    }
    return '';
  }

  function pushDocImageBlock(blocks, images) {
    if (!images.length) return;
    var last = blocks[blocks.length - 1];
    if (last && last.type === 'images') {
      last.images = last.images.concat(images);
    } else {
      blocks.push({ type: 'images', images: images });
    }
  }

  function parseDocx(file) {
    return file.arrayBuffer()
      .then(unzipBuffer)
      .then(function (zip) {
        var xmlBytes = zip.get('word/document.xml');
        if (!xmlBytes) throw new Error('This .docx archive does not contain word/document.xml.');

        var rels = {};
        var relBytes = zip.get('word/_rels/document.xml.rels');
        if (relBytes) {
          var relDoc = new DOMParser().parseFromString(new TextDecoder('utf-8').decode(relBytes), 'application/xml');
          Array.from(relDoc.getElementsByTagName('*')).forEach(function (rel) {
            if (rel.localName !== 'Relationship') return;
            var id = rel.getAttribute('Id');
            var target = rel.getAttribute('Target');
            var external = rel.getAttribute('TargetMode') === 'External';
            if (id && target) {
              rels[id] = { target: external ? target : resolveZipPath('word/document.xml', target), external: external };
            }
          });
        }

        var xmlDoc = new DOMParser().parseFromString(new TextDecoder('utf-8').decode(xmlBytes), 'application/xml');
        var root = xmlDoc.documentElement;
        if (!root || root.localName === 'parsererror' || xmlDoc.getElementsByTagName('parsererror').length) {
          throw new Error('Could not parse the Word document XML.');
        }

        var bodyEl = null;
        Array.from(xmlDoc.getElementsByTagName('*')).some(function (el) {
          if (el.localName === 'body') { bodyEl = el; return true; }
          return false;
        });
        if (!bodyEl) throw new Error('No document body found in the .docx file.');

        var chain = Promise.resolve([]);
        var blocks = [];

        function processParagraph(pEl) {
          var txt = paragraphText(pEl);
          var style = paraStyle(pEl);
          var isH = /^(heading|title)/i.test(style) || isHeadingText(txt);
          var textLines = [];

          if (txt) {
            txt.split('\n').forEach(function (line) {
              var t = line.trim();
              if (t) textLines.push(t);
            });
          }

          var rids = [];
          Array.from(pEl.getElementsByTagName('*')).forEach(function (el) {
            if (insideFallback(el)) return;
            if (el.localName === 'blip') {
              var rid = el.getAttributeNS(REL_NS, 'embed') || el.getAttribute('r:embed') || el.getAttribute('embed');
              if (rid) rids.push(rid);
            }
          });
          if (!rids.length) {
            Array.from(pEl.getElementsByTagName('*')).forEach(function (el) {
              if (el.localName === 'imagedata' || (el.tagName && el.tagName.indexOf('imagedata') !== -1)) {
                if (insideFallback(el)) return;
                var rid2 = el.getAttributeNS(REL_NS, 'id') || el.getAttribute('r:id') || el.getAttribute('id');
                if (rid2) rids.push(rid2);
              }
            });
          }

          var uniqueRids = rids.filter(function (v, idx, arr) { return arr.indexOf(v) === idx; });
          chain = chain.then(function () {
            textLines.forEach(function (t) {
              blocks.push({ type: isH ? 'h' : 'p', text: t });
            });
            var localChain = Promise.resolve([]);
            uniqueRids.forEach(function (rid) {
              localChain = localChain.then(function (acc) {
                var rel = rels[rid];
                if (!rel || rel.external) return acc;
                var entry = zip.get(rel.target);
                if (!entry) return acc;
                var extMatch = /\.([a-z0-9]+)$/i.exec(rel.target);
                var ext = extMatch ? extMatch[1].toLowerCase() : 'png';
                var mimeMap = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp' };
                if (!mimeMap[ext]) return acc;
                var blob = new Blob([entry], { type: mimeMap[ext] });
                return fileToCompressedDataUrl(blob, 1280, 0.88).then(function (dataUrl) {
                  acc.push({ src: dataUrl, caption: '' });
                  return acc;
                });
              });
            });
            return localChain.then(function (imgs) {
              pushDocImageBlock(blocks, imgs);
            });
          });
        }

        Array.from(bodyEl.children).forEach(function (child) {
          if (child.localName === 'p') {
            processParagraph(child);
          } else if (child.localName === 'tbl') {
            chain = chain.then(function () {
              Array.from(child.getElementsByTagName('*')).forEach(function (tr) {
                if (tr.localName !== 'tr') return;
                var cells = [];
                Array.from(tr.children).forEach(function (tc) {
                  if (tc.localName === 'tc') cells.push(paragraphText(tc).replace(/\n/g, ' '));
                });
                var line = cells.filter(Boolean).join(' | ').trim();
                if (line) blocks.push({ type: 'p', text: line });
              });
            });
          }
        });

        return chain.then(function () {
          if (!blocks.length) throw new Error('No readable text or pictures were found in this Word file.');
          return blocks;
        });
      });
  }

  /* ---------- Rendering helpers ---------- */

  function renderFiguresHtml(images) {
    var cls = images.length > 1 ? 'lab-figures' : 'lab-figures lab-figures--single';
    var items = images.map(function (im, idx) {
      var cap = im.caption || '';
      var alt = cap || 'Experiment screenshot ' + (idx + 1);
      return (
        '<figure class="lab-figure">' +
          '<a class="lab-figure-link" href="' + escapeHtml(im.src) + '" data-lightbox data-caption="' + escapeHtml(cap) + '">' +
            '<img src="' + escapeHtml(im.src) + '" alt="' + escapeHtml(alt) + '" loading="lazy">' +
          '</a>' +
          (cap ? '<figcaption>' + escapeHtml(cap) + '</figcaption>' : '') +
        '</figure>'
      );
    }).join('');
    return '<div class="' + cls + '">' + items + '</div>';
  }

  function renderBlocksHtml(blocks) {
    var introParas = [];
    var sections = [];
    var current = null;

    (blocks || []).forEach(function (b) {
      if (b.type === 'h') {
        current = { title: b.text, items: [] };
        sections.push(current);
      } else if (b.type === 'p') {
        if (!current) introParas.push(b.text);
        else current.items.push(b);
      } else if (b.type === 'images' && Array.isArray(b.images) && b.images.length) {
        if (!current) {
          current = { title: '', items: [] };
          sections.push(current);
        }
        current.items.push(b);
      }
    });

    var html = '';

    if (introParas.length) {
      html += '<div class="callout lab-aim">' +
        '<p class="card-kicker">Experiment matter · Questions</p>' +
        introParas.map(function (t) { return '<p class="lab-aim-text">' + formatText(t) + '</p>'; }).join('') +
        '</div>';
    }

    var stepNo = 0;
    sections.forEach(function (sec) {
      var itemsHtml = sec.items.map(function (b) {
        if (b.type === 'p') return '<p>' + formatText(b.text) + '</p>';
        if (b.type === 'images') return renderFiguresHtml(b.images);
        return '';
      }).join('');

      var badge = sec.title ? String(++stepNo).padStart(2, '0') : '•';
      html += '<article class="lab-step">' +
        '<div class="lab-step-head">' +
          '<span class="lab-step-num">' + badge + '</span>' +
          (sec.title ? '<h3>' + escapeHtml(sec.title) + '</h3>' : '<h3>Procedure &amp; screenshots</h3>') +
        '</div>' +
        itemsHtml +
        '</article>';
    });

    if (!html) {
      html = '<div class="callout"><h3>No content</h3><p>This experiment does not have any saved text or pictures.</p></div>';
    }

    html += '<div class="lab-end-nav"><a class="btn btn-primary" href="../index.html#experiments">← Back to all experiments</a></div>';
    return html;
  }

  /* ---------- Cloud Computing page: Experiments list + AddExp dialog ---------- */

  function initExperimentsSection() {
    var addBtn = document.getElementById('add-exp-btn');
    var grid = document.getElementById('experiment-grid');
    var dialog = document.getElementById('add-exp-dialog');
    var form = document.getElementById('add-exp-form');
    if (!addBtn || !grid || !dialog || !form) return;

    var titleInput = document.getElementById('exp-title-input');
    var matterInput = document.getElementById('exp-matter-input');
    var imagesInput = document.getElementById('exp-images-input');
    var previews = document.getElementById('exp-image-previews');
    var docxInput = document.getElementById('exp-docx-input');
    var docxStatus = document.getElementById('exp-docx-status');
    var errorBox = document.getElementById('exp-form-error');
    var saveBtn = document.getElementById('save-exp-btn');

    var pendingDocBlocks = null;
    var pendingDocName = '';
    var pendingDocDataUrl = '';
    var parseToken = 0;

    function showError(msg) {
      errorBox.textContent = msg;
      errorBox.hidden = false;
    }

    function clearError() {
      errorBox.textContent = '';
      errorBox.hidden = true;
    }

    function resetDialogState() {
      form.reset();
      previews.innerHTML = '';
      docxStatus.textContent = '';
      docxStatus.classList.remove('is-error');
      pendingDocBlocks = null;
      pendingDocName = '';
      pendingDocDataUrl = '';
      clearError();
    }

    function renderCustomCards() {
      Array.from(grid.querySelectorAll('.exp-card--custom')).forEach(function (el) { el.remove(); });
      var list = loadExperiments();

      list.forEach(function (exp) {
        var href = 'experiments/view.html?id=' + encodeURIComponent(exp.id);
        var heading = exp.title ? exp.label + ' · ' + exp.title : exp.label;
        var imgCount = exp.imageCount != null ? exp.imageCount : countImages(exp.blocks);
        var badge = exp.badge || 'EX';
        var meta = ['<li>Experiment</li>'];
        if (imgCount) meta.push('<li>' + imgCount + (imgCount === 1 ? ' picture' : ' pictures') + '</li>');
        if (exp.sourceName) meta.push('<li>DOCX</li>');
        meta.push('<li>Custom</li>');

        grid.insertAdjacentHTML('beforeend',
          '<article class="material-card exp-card exp-card--custom">' +
            '<div class="material-head">' +
              '<span class="material-icon material-icon--exp" aria-hidden="true">' + escapeHtml(badge) + '</span>' +
              '<div>' +
                '<h3><a href="' + href + '" target="_blank" rel="noopener">' + escapeHtml(heading) + '</a></h3>' +
                '<p class="exp-summary">' + escapeHtml(exp.summary || exp.label) + '</p>' +
              '</div>' +
            '</div>' +
            '<ul class="material-meta">' + meta.join('') + '</ul>' +
            '<div class="material-actions">' +
              '<a class="btn btn-primary" href="' + href + '" target="_blank" rel="noopener">Open ' + escapeHtml(exp.label) + '</a>' +
              '<button class="btn btn-ghost btn-danger-ghost" type="button" data-delete-exp="' + escapeHtml(exp.id) + '">Delete</button>' +
            '</div>' +
          '</article>'
        );
      });
    }

    grid.addEventListener('click', function (e) {
      var del = e.target.closest('[data-delete-exp]');
      if (!del) return;
      if (!window.confirm('Delete this experiment?')) return;
      var id = del.getAttribute('data-delete-exp');
      saveExperiments(loadExperiments().filter(function (item) { return item.id !== id; }));
      renderCustomCards();
    });

    addBtn.addEventListener('click', function () {
      clearError();
      if (typeof dialog.showModal === 'function') dialog.showModal();
      else dialog.setAttribute('open', '');
      titleInput.focus();
    });

    Array.from(dialog.querySelectorAll('[data-close-dialog]')).forEach(function (btn) {
      btn.addEventListener('click', function () { dialog.close(); });
    });

    dialog.addEventListener('click', function (e) {
      if (e.target === dialog) dialog.close();
    });

    imagesInput.addEventListener('change', function () {
      previews.innerHTML = '';
      var files = Array.from(imagesInput.files || []);
      files.slice(0, 12).forEach(function (f) {
        var img = document.createElement('img');
        img.src = URL.createObjectURL(f);
        img.alt = f.name;
        img.onload = function () { URL.revokeObjectURL(img.src); };
        previews.appendChild(img);
      });
      if (files.length > 12) {
        var more = document.createElement('span');
        more.className = 'preview-more';
        more.textContent = '+' + (files.length - 12) + ' more';
        previews.appendChild(more);
      }
    });

    docxInput.addEventListener('change', function () {
      var file = docxInput.files && docxInput.files[0];
      pendingDocBlocks = null;
      pendingDocName = '';
      pendingDocDataUrl = '';
      clearError();
      if (!file) {
        docxStatus.textContent = '';
        return;
      }

      var token = ++parseToken;
      docxStatus.classList.remove('is-error');
      docxStatus.textContent = 'Reading ' + file.name + '…';
      saveBtn.disabled = true;

      parseDocx(file).then(function (blocks) {
        if (token !== parseToken) return;
        pendingDocBlocks = blocks;
        pendingDocName = file.name;
        var imgs = countImages(blocks);
        var texts = blocks.filter(function (b) { return b.type !== 'images'; }).length;
        docxStatus.innerHTML = '✓ Loaded ' + texts + ' text block(s) and ' + imgs + ' picture(s) from <strong>' +
          escapeHtml(file.name) + '</strong>. ' +
          '<button type="button" class="inline-link" id="clear-docx-btn">Remove</button>';
        var clearBtn = document.getElementById('clear-docx-btn');
        if (clearBtn) {
          clearBtn.addEventListener('click', function () {
            pendingDocBlocks = null;
            pendingDocName = '';
            pendingDocDataUrl = '';
            docxInput.value = '';
            docxStatus.textContent = '';
            docxStatus.classList.remove('is-error');
          });
        }
        if (!titleInput.value.trim()) {
          var firstH = blocks.find(function (b) { return b.type === 'h'; });
          if (firstH) titleInput.value = firstH.text.slice(0, 120);
        }
        if (file.size <= 1.5 * 1024 * 1024) {
          readAsDataUrl(file).then(function (url) {
            if (token === parseToken) pendingDocDataUrl = url;
          }).catch(function () { /* optional */ });
        }
      }).catch(function (err) {
        if (token !== parseToken) return;
        docxStatus.textContent = err.message || 'Could not read this .docx file.';
        docxStatus.classList.add('is-error');
      }).then(function () {
        if (token === parseToken) saveBtn.disabled = false;
      });
    });

    form.addEventListener('submit', function (e) {
      e.preventDefault();
      clearError();

      var title = titleInput.value.trim();
      var matter = matterInput.value.trim();
      var imageFiles = Array.from(imagesInput.files || []);

      if (!title && !matter && !imageFiles.length && !pendingDocBlocks) {
        showError('Please enter some matter/questions, choose pictures, or import a .docx file first.');
        return;
      }

      saveBtn.disabled = true;
      saveBtn.textContent = 'Adding…';

      var blocksPromise = Promise.resolve([]);
      if (matter) {
        blocksPromise = blocksPromise.then(function () { return textToBlocks(matter); });
      }

      blocksPromise.then(function (textBlocks) {
        var chain = Promise.resolve(textBlocks);
        if (imageFiles.length) {
          chain = chain.then(function (acc) {
            return Promise.all(imageFiles.map(function (f) { return fileToCompressedDataUrl(f, 1280, 0.86); }))
              .then(function (urls) {
                acc.push({ type: 'images', images: urls.map(function (src) { return { src: src, caption: '' }; }) });
                return acc;
              });
          });
        }
        return chain;
      }).then(function (blocks) {
        if (pendingDocBlocks) blocks = blocks.concat(pendingDocBlocks);
        var list = loadExperiments();
        var label = nextExperimentLabel(list);
        var num = parseInt(label.replace(/\D/g, ''), 10);
        var firstText = blocks.find(function (b) { return b.type === 'p' || b.type === 'h'; });
        var summary = (title || (firstText && firstText.text) || label);
        if (firstText && title && firstText.text !== title) summary += ' — ' + firstText.text;
        if (summary.length > 220) summary = summary.slice(0, 217).trim() + '…';

        var exp = {
          id: 'exp-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7),
          label: label,
          badge: String(num).padStart(2, '0'),
          title: title,
          summary: summary,
          blocks: blocks,
          imageCount: countImages(blocks),
          sourceName: pendingDocName,
          sourceDataUrl: pendingDocDataUrl,
          createdAt: new Date().toISOString()
        };

        list.push(exp);
        saveExperiments(list);
        resetDialogState();
        dialog.close();
        renderCustomCards();

        var cards = grid.querySelectorAll('.exp-card--custom');
        var lastCard = cards[cards.length - 1];
        if (lastCard) {
          lastCard.classList.add('is-new');
          lastCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
      }).catch(function (err) {
        showError(err.message || 'Could not add this experiment.');
      }).then(function () {
        saveBtn.disabled = false;
        saveBtn.textContent = 'Add Experiment';
      });
    });

    renderCustomCards();
  }

  /* ---------- Generic experiment viewer (view.html?id=...) ---------- */

  function initViewerPage() {
    var root = document.getElementById('viewer-content');
    if (!root) return;

    var id = new URLSearchParams(window.location.search).get('id');
    var exp = loadExperiments().find(function (e) { return e.id === id; });
    var titleEl = document.getElementById('viewer-title');
    var leadEl = document.getElementById('viewer-lead');
    var crumbEl = document.getElementById('viewer-crumb');
    var chipsEl = document.getElementById('viewer-chips');
    var dlBtn = document.getElementById('viewer-download-docx');

    if (!exp) {
      document.title = 'Experiment not found · Cloud Computing Lab';
      titleEl.textContent = 'Experiment not found';
      leadEl.textContent = 'This experiment may have been deleted, or it was saved in a different browser or on another device.';
      root.innerHTML = '<div class="callout"><h3>Open it from the Experiments list</h3><p>Use the button above to return to Cloud Computing → Experiments.</p></div>';
      return;
    }

    var fullTitle = exp.title ? exp.label + ': ' + exp.title : exp.label;
    document.title = fullTitle + ' · Cloud Computing Lab';
    crumbEl.textContent = exp.label;
    titleEl.textContent = fullTitle;
    leadEl.textContent = exp.sourceName
      ? 'Full matter, questions and pictures imported from ' + exp.sourceName + '.'
      : 'Experiment matter, questions and screenshots saved from the Cloud Computing page.';

    var blocks = exp.blocks || [];
    var headings = blocks.filter(function (b) { return b.type === 'h'; }).length;
    var imgs = countImages(blocks);
    var chips = ['<span class="chip">' + escapeHtml(exp.label) + '</span>'];
    if (headings) chips.push('<span class="chip">' + headings + ' section' + (headings === 1 ? '' : 's') + '</span>');
    chips.push('<span class="chip">' + imgs + ' picture' + (imgs === 1 ? '' : 's') + '</span>');
    if (exp.sourceName) chips.push('<span class="chip">Word document</span>');
    chipsEl.innerHTML = chips.join('');

    if (exp.sourceDataUrl && dlBtn) {
      dlBtn.href = exp.sourceDataUrl;
      dlBtn.setAttribute('download', exp.sourceName || (exp.label + '.docx'));
      dlBtn.hidden = false;
    }

    root.innerHTML = renderBlocksHtml(blocks);
  }

  /* ---------- Image lightbox (works on Exp 1 and custom experiments) ---------- */

  function initLightbox() {
    var lb = document.getElementById('lab-lightbox');
    if (!lb) return;

    var imgEl = document.getElementById('lightbox-img');
    var capEl = document.getElementById('lightbox-caption');
    var counterEl = document.getElementById('lightbox-counter');
    var origLink = document.getElementById('lightbox-open-original');
    var prevBtn = lb.querySelector('[data-lightbox-prev]');
    var nextBtn = lb.querySelector('[data-lightbox-next]');
    var closeBtn = lb.querySelector('.lightbox-close');

    var items = [];
    var index = 0;
    var lastFocus = null;

    function show(i) {
      items = Array.from(document.querySelectorAll('a[data-lightbox]'));
      if (!items.length) return;
      index = (i + items.length) % items.length;
      var link = items[index];
      var src = link.getAttribute('href');
      var cap = link.getAttribute('data-caption') || '';
      imgEl.src = src;
      imgEl.alt = cap || 'Experiment screenshot';
      capEl.textContent = cap;
      counterEl.textContent = (index + 1) + ' / ' + items.length;

      if (src.indexOf('data:') === 0) origLink.hidden = true;
      else { origLink.hidden = false; origLink.setAttribute('href', src); }

      prevBtn.hidden = items.length < 2;
      nextBtn.hidden = items.length < 2;

      if (lb.hidden) {
        lb.hidden = false;
        lastFocus = document.activeElement;
        document.body.style.overflow = 'hidden';
        closeBtn.focus();
      }
    }

    function close() {
      if (lb.hidden) return;
      lb.hidden = true;
      document.body.style.overflow = '';
      imgEl.removeAttribute('src');
      if (lastFocus && typeof lastFocus.focus === 'function') lastFocus.focus();
    }

    document.addEventListener('click', function (e) {
      var link = e.target.closest('a[data-lightbox]');
      if (link) {
        e.preventDefault();
        var all = Array.from(document.querySelectorAll('a[data-lightbox]'));
        show(Math.max(0, all.indexOf(link)));
        return;
      }
      if (e.target.closest('[data-lightbox-close]')) close();
    });

    prevBtn.addEventListener('click', function () { show(index - 1); });
    nextBtn.addEventListener('click', function () { show(index + 1); });

    document.addEventListener('keydown', function (e) {
      if (lb.hidden) return;
      if (e.key === 'Escape') close();
      else if (e.key === 'ArrowRight') show(index + 1);
      else if (e.key === 'ArrowLeft') show(index - 1);
    });
  }

  function initPrintAndToc() {
    document.addEventListener('click', function (e) {
      if (e.target.closest('[data-print-lab]')) window.print();
    });

    var tocLinks = Array.from(document.querySelectorAll('.lab-toc-list a'));
    if (!tocLinks.length || typeof IntersectionObserver === 'undefined') return;

    var map = new Map();
    tocLinks.forEach(function (link) {
      var target = document.querySelector(link.getAttribute('href'));
      if (target) map.set(target, link);
    });

    var observer = new IntersectionObserver(function (entries) {
      entries.forEach(function (entry) {
        if (entry.isIntersecting) {
          tocLinks.forEach(function (l) { l.classList.remove('is-active'); });
          var active = map.get(entry.target);
          if (active) active.classList.add('is-active');
        }
      });
    }, { rootMargin: '-15% 0px -70% 0px', threshold: 0 });

    map.forEach(function (_, target) { observer.observe(target); });
  }

  initExperimentsSection();
  initViewerPage();
  initLightbox();
  initPrintAndToc();
})();
