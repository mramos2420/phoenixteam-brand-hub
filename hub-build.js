/* Builds the files the hub cannot hold ready-made: the PowerPoint and Word templates and the ZIP downloads.
   Each is made in the browser, on request, from the logo files published beside the page.
   HubBuild.pptx(B), .docx(B), .letter(B), .logosZip(B) and .fontsZip() each resolve to a Blob. */
window.HubBuild = (function () {
  'use strict';
  var CDN = {
    zip: 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js',
    pptx: 'https://cdn.jsdelivr.net/npm/pptxgenjs@4.0.1/dist/pptxgen.min.js',
    docx: 'https://cdn.jsdelivr.net/npm/docx@9.8.1/dist/index.iife.js'
  };
  // On the company's own website the three libraries are served from the site itself (window.HUB_LIBS names them) instead of from the public libraries.
  if (window.HUB_LIBS) Object.keys(window.HUB_LIBS).forEach(function (k) { CDN[k] = window.HUB_LIBS[k]; });
  var FONT_FILES = ['Sora-Regular.ttf', 'Sora-SemiBold.ttf', 'Sora-Bold.ttf', 'HankenGrotesk-Regular.ttf', 'HankenGrotesk-Italic.ttf', 'HankenGrotesk-SemiBold.ttf', 'HankenGrotesk-Bold.ttf', 'HankenGrotesk-BoldItalic.ttf',
    'Sora-OFL-license.txt', 'HankenGrotesk-OFL-license.txt', 'How-to-install.txt'];
  var loaded = {};
  function load(key) {
    if (!loaded[key]) loaded[key] = new Promise(function (ok, no) { var s = document.createElement('script'); s.src = CDN[key]; s.onload = ok; s.onerror = function () { loaded[key] = null; no({ code: 'library' }); }; document.head.appendChild(s); });
    return loaded[key];
  }
  function bytes(path) { return fetch('files/' + path).then(function (r) { if (!r.ok) throw { code: 'missing' }; return r.arrayBuffer(); }); }
  function b64(buf) { var u = new Uint8Array(buf), s = ''; for (var i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); return btoa(s); }
  function png(path) { return bytes(path).then(function (b) { return 'image/png;base64,' + b64(b); }); }
  function hx(c) { return c.replace('#', '').toUpperCase(); }

  // Office files are ZIP packages. This rewrites one without the entries that only name a folder, which some co-editing services refuse, after an optional edit.
  function repack(buf, edit) {
    return JSZip.loadAsync(buf).then(function (zip) { return Promise.resolve(edit ? edit(zip) : null).then(function () {
      Object.keys(zip.files).forEach(function (n) { if (zip.files[n].dir) delete zip.files[n]; });
      return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' }); }); });
  }

  function logosZip(B) {
    return load('zip').then(function () {
      var zip = new JSZip(), root = B.file + '-logos/', jobs = [];
      // the print versions are password protected, so the ZIP holds the web and digital logos only, in PNG, SVG and EPS
      B.items.forEach(function (it) { if (it.lock) return; ['png', 'svg', 'eps'].forEach(function (ext) { if (!it[ext]) return;
        jobs.push(bytes(B.slug + '/' + (ext === 'eps' ? 'eps/' : '') + it.file + '.' + ext).then(function (b) { zip.file(root + ext.toUpperCase() + '/' + it.file + '.' + ext, b, { createFolders: false }); })); }); });
      return Promise.all(jobs).then(function () { return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' }); });
    });
  }
  function fontsZip() {
    return load('zip').then(function () {
      var zip = new JSZip();
      return Promise.all(FONT_FILES.map(function (f) { return bytes('fonts/' + f).then(function (b) { zip.file('PhoenixTeam-brand-fonts/' + f, b, { createFolders: false }); }); }))
        .then(function () { return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' }); });
    });
  }

  // ---------------------------------------------------------------- PowerPoint
  // The deck itself is written by tpl-core.js, the same code that builds the template on the command line. This only hands it the pictures.
  var pictures = {};
  function dataOf(path) { if (!pictures[path]) pictures[path] = bytes(path).then(function (b) { return 'image/' + (/\.jpe?g$/.test(path) ? 'jpeg' : 'png') + ';base64,' + b64(b); }, function (e) { pictures[path] = null; throw e; }); return pictures[path]; }
  function pptx(B) {
    return Promise.all([load('zip'), load('pptx')]).then(function () {
      if (!window.BrandDeck) throw { code: 'library' };
      return window.BrandDeck.build(PptxGenJS, JSZip, { key: B.key, name: B.name, logo_ratio: B.logoRatio }, function (name) {
        if (/^(logo-color|logo-color-for-dark|icon-color)$/.test(name)) return dataOf(B.slug + '/' + B.file + '-' + name + '.png');
        if (!B.tplPictures[name]) return Promise.reject({ code: 'missing' });
        return dataOf(B.slug + '/tpl/' + name + '.' + B.tplPictures[name]); });
    }).then(function (out) { return new Blob([out]); });
  }

  // ---------------------------------------------------------------- Email signature
  function signature(B) {
    return Promise.all([load('zip'), load('docx')]).then(function () {
      if (!window.SigDoc) throw { code: 'library' };
      return window.SigDoc.build(window.docx, JSZip, { key: B.key, name: B.name, logo_ratio: B.logoRatio, text: B.text, tint: B.tint, accent: B.accent }, function (name) { return bytes(B.slug + '/sig/' + name + '.png').then(function (b) { return new Uint8Array(b); }); });
    }).then(function (out) { return new Blob([out]); });
  }

  // ---------------------------------------------------------------- Word
  function docx(B) {
    var logo, bar;
    return Promise.all([load('zip'), load('docx')]).then(function () {
      return Promise.all([bytes(B.slug + '/' + B.file + '-logo-color.png').then(function (b) { logo = new Uint8Array(b); }), bytes(B.slug + '/art/bar.png').then(function (b) { bar = new Uint8Array(b); })]);
    }).then(function () {
      var D = window.docx, NAVY = '0D1E40', DEEP = '0C1C49', BODY = '1D2A44', GREY = '5B6B8C', RULE = 'D9DEE8', ACC = hx(B.text), TINT = hx(B.tint), MARK = hx(B.accent);
      var P = D.Paragraph, T = D.TextRun, none = { style: D.BorderStyle.NONE, size: 0, color: 'FFFFFF' };
      function p(text, o) { return new P(Object.assign({ children: [new T(text)] }, o || {})); }
      function bullet(text) { return new P({ numbering: { reference: 'bullets', level: 0 }, children: [new T(text)] }); }
      function step(text) { return new P({ numbering: { reference: 'steps', level: 0 }, children: [new T(text)] }); }
      function head(level, text) { return new P({ heading: level, children: [new T(text)] }); }
      function cell(text, w, top) { return new D.TableCell({ width: { size: w, type: D.WidthType.DXA }, verticalAlign: D.VerticalAlign.CENTER, margins: { top: 110, bottom: 110, left: 140, right: 140 },
        shading: top ? { type: D.ShadingType.CLEAR, fill: DEEP, color: 'auto' } : undefined, borders: { top: none, left: none, right: none, bottom: { style: D.BorderStyle.SINGLE, size: 6, color: top ? DEEP : RULE } },
        children: [new P({ spacing: { before: 0, after: 0 }, children: [new T({ text: text, bold: !!top, color: top ? 'FFFFFF' : BODY })] })] }); }
      var widths = [4160, 2600, 2600];
      var rows = [['Item', 'Owner', 'Date'], ['Describe the first item in a short sentence.', 'Name', 'Month and day'], ['Describe the second item in a short sentence.', 'Name', 'Month and day'], ['Describe the third item in a short sentence.', 'Name', 'Month and day']];
      var table = new D.Table({ width: { size: 9360, type: D.WidthType.DXA }, columnWidths: widths, rows: rows.map(function (r, i) { return new D.TableRow({ tableHeader: i === 0, children: r.map(function (t, k) { return cell(t, widths[k], i === 0); }) }); }) });
      var single = { line: 240, lineRule: D.LineRuleType.AUTO };
      var doc = new D.Document({
        creator: B.name, title: B.name + ' document template', description: 'Document template',
        styles: {
          default: {
            document: { run: { font: 'Hanken Grotesk', size: 22, color: BODY }, paragraph: { spacing: { after: 160, line: 310 } } },
            title: { run: { font: 'Sora', size: 60, bold: true, color: NAVY }, paragraph: { spacing: { before: 480, after: 80, line: 660 }, keepNext: true } },
            heading1: { run: { font: 'Sora', size: 36, bold: true, color: NAVY }, paragraph: { spacing: { before: 420, after: 140, line: 420 }, keepNext: true } },
            heading2: { run: { font: 'Sora', size: 27, bold: true, color: ACC }, paragraph: { spacing: { before: 320, after: 110, line: 340 }, keepNext: true } },
            heading3: { run: { font: 'Sora', size: 23, bold: true, color: NAVY }, paragraph: { spacing: { before: 260, after: 90, line: 310 }, keepNext: true } }
          },
          paragraphStyles: [
            { id: 'Subtitle', name: 'Subtitle', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: 'Hanken Grotesk', size: 30, color: ACC }, paragraph: { spacing: { before: 0, after: 200, line: 380 } } },
            { id: 'Callout', name: 'Callout', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { color: NAVY }, paragraph: { spacing: { before: 200, after: 240, line: 310 }, indent: { left: 240, right: 240 },
              shading: { type: D.ShadingType.CLEAR, fill: TINT, color: 'auto' }, border: { left: { style: D.BorderStyle.SINGLE, size: 24, color: MARK, space: 12 }, top: { style: D.BorderStyle.SINGLE, size: 4, color: TINT, space: 8 }, bottom: { style: D.BorderStyle.SINGLE, size: 4, color: TINT, space: 8 } } } },
            { id: 'Small', name: 'Small text', basedOn: 'Normal', quickFormat: true, run: { size: 18, color: GREY }, paragraph: { spacing: { after: 80, line: 260 } } }
          ] },
        numbering: { config: [
          { reference: 'bullets', levels: [{ level: 0, format: D.LevelFormat.BULLET, text: '•', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 260 }, spacing: { after: 90 } }, run: { color: MARK } } }] },
          { reference: 'steps', levels: [{ level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 340 }, spacing: { after: 90 } }, run: { bold: true, color: ACC } } }] }] },
        sections: [{
          properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1800, right: 1440, bottom: 1440, left: 1440, header: 620, footer: 620 } } },
          headers: { default: new D.Header({ children: [new P({ spacing: Object.assign({ before: 0, after: 0 }, single), children: [new D.ImageRun({ type: 'png', data: logo, transformation: { width: Math.round(28 * B.logoRatio), height: 28 }, altText: { title: B.name + ' logo', description: B.name + ' logo', name: B.name + ' logo' } })] })] }) },
          footers: { default: new D.Footer({ children: [new P({ style: 'Small', spacing: { after: 0 }, tabStops: [{ type: D.TabStopType.RIGHT, position: 9360 }], children: [new T(B.name), new T({ children: ['\t', D.PageNumber.CURRENT] })] })] }) },
          children: [
            head(D.HeadingLevel.TITLE, 'Document title'),
            new P({ style: 'Subtitle', children: [new T('A subtitle, an author or a date')] }),
            new P({ spacing: Object.assign({ before: 0, after: 360 }, single), children: [new D.ImageRun({ type: 'png', data: bar, transformation: { width: 624, height: 5 }, altText: { title: 'Brand colors', description: 'The ' + B.name + ' color blend', name: 'Brand colors' } })] }),
            head(D.HeadingLevel.HEADING_1, 'How to use this template'),
            p('This is the ' + B.name + ' document template. The text you are reading shows each style, and you can replace it with your own. Install Sora and Hanken Grotesk from the brand hub first, so the document looks the way it was designed.'),
            step('Save a copy of this file under a new name before you start writing.'),
            step('Pick styles from the Styles gallery on the Home tab instead of changing fonts and sizes by hand.'),
            step('Replace the sample text and delete the parts you do not need.'),
            new P({ style: 'Callout', children: [new T({ text: 'Callout. ', bold: true }), new T('Use this style for the sentence a reader must not miss, such as a decision, a deadline or a warning.')] }),
            head(D.HeadingLevel.HEADING_1, 'Heading 1 opens a main section'),
            p('Body text is set in Hanken Grotesk at 11 points. Keep paragraphs short, and put the most important sentence first so a reader who skims still gets the point.'),
            head(D.HeadingLevel.HEADING_2, 'Heading 2 divides a section'),
            p('Use a bulleted list when the order of the items does not matter.'),
            bullet('Write each item as a full sentence.'), bullet('Keep every item about the same length.'), bullet('Use a numbered list when the reader has to follow steps in order.'),
            head(D.HeadingLevel.HEADING_3, 'Heading 3 labels a detail'),
            p('A table works best for information a reader will compare across rows. The header row repeats at the top of each page when the table runs long.'),
            table,
            new P({ style: 'Small', spacing: { before: 160 }, children: [new T('Small text is for notes, sources and captions.')] })
          ] }] });
      return D.Packer.toBlob(doc).then(function (blob) { return blob.arrayBuffer(); }).then(function (buf) { return repack(buf); });
    });
  }

  // ---------------------------------------------------------------- Letterhead
  // The letter itself is written by letter-core.js, the same code that builds it on the command line. This only hands it the two pictures.
  function letter(B) {
    return Promise.all([load('zip'), load('docx')]).then(function () {
      if (!window.LetterDoc) throw { code: 'library' };
      return window.LetterDoc.build(window.docx, { key: B.key, name: B.name, logoRatio: B.logoRatio, text: B.text }, function (name) {
        return bytes(name === 'logo' ? B.slug + '/' + B.file + '-logo-color.png' : B.slug + '/art/bar.png').then(function (b) { return new Uint8Array(b); }); });
    }).then(function (doc) { return window.docx.Packer.toBlob(doc); }).then(function (blob) { return blob.arrayBuffer(); }).then(function (buf) { return repack(buf); });
  }

  return { pptx: pptx, docx: docx, letter: letter, sig: signature, logosZip: logosZip, fontsZip: fontsZip, cdn: CDN };
})();
