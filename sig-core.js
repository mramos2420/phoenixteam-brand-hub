/* Email signatures for each brand, as a Word document people copy from into Outlook: one signature without a photo and one with a placeholder headshot.
   This one file builds the document both on the command line (tpl/build_sig.js) and in the brand hub's page.
   SigDoc.build(docx, JSZip, info, get) resolves to the finished .docx as bytes. info is { key, name, text, tint, accent }; get(name) resolves to a picture's bytes. */
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.SigDoc = factory(); })(typeof self !== 'undefined' ? self : this, function () {
  const SITE = { pt: 'www.phoenixoutcomes.com', burst: 'www.phoenixburst.ai', bluephx: 'www.bluphx.com', futures: 'www.aifutures.com' };

  async function build(D, JSZip, INFO, get) {
    const NAVY = '0D1E40', BODY = '1D2A44', GREY = '55638A', RULE = 'D9DEE8'; const hx = (c) => c.replace('#', '').toUpperCase();
    const ACC = hx(INFO.text), MARK = hx(INFO.accent), TINT = hx(INFO.tint);
    const logo = await get('logo'), icon = await get('icon'), rule = await get('divider'), ruleTall = await get('divider-tall'), head = await get('headshot');
    const P = D.Paragraph, T = D.TextRun; const none = { style: D.BorderStyle.NONE, size: 0, color: 'FFFFFF' }; const noBorders = { top: none, bottom: none, left: none, right: none };
    const tight = (o) => Object.assign({ before: 0, after: 0, line: 240, lineRule: D.LineRuleType.AUTO }, o || {});
    // The signature itself is set in Arial, which every mail program has, so it looks the same for the person who receives it.
    const sig = (text, o) => new T(Object.assign({ text, font: 'Arial', size: 20, color: BODY }, o || {}));
    // Every picture is placed at exactly its own size in pixels, read from the file, so a mail program has nothing to rescale when the signature is pasted.
    const size = (u) => [(u[16] << 24 | u[17] << 16 | u[18] << 8 | u[19]) >>> 0, (u[20] << 24 | u[21] << 16 | u[22] << 8 | u[23]) >>> 0];
    const pic = (data, name) => { const [w, h] = size(data); return new D.ImageRun({ type: 'png', data, transformation: { width: w, height: h }, altText: { title: name, description: name, name } }); };
    const bar = () => sig('   |   ', { color: RULE });
    const contact = () => [
      new P({ spacing: tight({ after: 20 }), children: [sig('000.000.0000'), bar(), sig('name@email.com')] }),
      // The website line shows the brand's name, linked to its website, in place of the address written out.
      new P({ spacing: tight(), children: [new D.ExternalHyperlink({ link: 'https://' + (SITE[INFO.key] || 'www.website.com'), children: [sig(INFO.name, { color: ACC, bold: true })] })] })];
    const details = (withLogo) => [
      new P({ spacing: tight({ after: 20 }), children: [sig('Full Name', { bold: true, size: 29, color: NAVY })] }),
      new P({ spacing: tight({ after: 130 }), children: withLogo ? [sig('Job Title', { size: 21, color: ACC })] : [sig('Job Title', { size: 21, color: ACC }), sig('  |  ', { size: 21, color: RULE }), sig(INFO.name, { size: 21, bold: true, color: NAVY })] })]
      .concat(contact(), withLogo ? [new P({ spacing: tight({ before: 150 }), children: [pic(logo, INFO.name + ' logo')] })] : []);
    const px = (n) => n * 15;      // pixels to the twentieths of a point Word measures in
    const cell = (children, w, pad) => new D.TableCell({ width: { size: w, type: D.WidthType.DXA }, borders: noBorders, verticalAlign: D.VerticalAlign.CENTER, margins: { top: 60, bottom: 60, left: px(pad ? pad[0] : 0), right: px(pad ? pad[1] : 0) }, children });
    const tableBorders = Object.assign({ insideHorizontal: none, insideVertical: none }, noBorders);
    const block = (lead, leadName, line, withLogo) => { const cols = [px(size(lead)[0]), px(size(line)[0] + 40), 5200];
      return new D.Table({ width: { size: cols[0] + cols[1] + cols[2], type: D.WidthType.DXA }, columnWidths: cols, borders: tableBorders, rows: [new D.TableRow({ children: [
        cell([new P({ spacing: tight(), children: [pic(lead, leadName)] })], cols[0]),
        cell([new P({ spacing: tight(), children: [pic(line, 'Brand colors')] })], cols[1], [20, 20]),
        cell(details(withLogo), cols[2])] })] }); };
    const plain = block(icon, INFO.name + ' icon', rule, false);
    const withPhoto = block(head, 'Placeholder for your photo', ruleTall, true);

    const h = (level, text) => new P({ heading: level, children: [new T(text)] });
    const p = (text, o) => new P(Object.assign({ children: [new T(text)] }, o || {}));
    const step = (text) => new P({ numbering: { reference: 'steps', level: 0 }, children: [new T(text)] });
    const doc = new D.Document({
      creator: INFO.name, title: INFO.name + ' email signature', description: 'Email signature',
      styles: { default: {
        document: { run: { font: 'Hanken Grotesk', size: 22, color: BODY }, paragraph: { spacing: { after: 140, line: 300 } } },
        title: { run: { font: 'Sora', size: 48, bold: true, color: NAVY }, paragraph: { spacing: { before: 0, after: 140, line: 560 }, keepNext: true } },
        heading1: { run: { font: 'Sora', size: 28, bold: true, color: NAVY }, paragraph: { spacing: { before: 380, after: 120, line: 340 }, keepNext: true } },
        heading2: { run: { font: 'Sora', size: 24, bold: true, color: ACC }, paragraph: { spacing: { before: 320, after: 160, line: 300 }, keepNext: true } } },
        paragraphStyles: [{ id: 'Small', name: 'Small text', basedOn: 'Normal', quickFormat: true, run: { size: 19, color: GREY }, paragraph: { spacing: { before: 160, after: 80, line: 270 } } }] },
      numbering: { config: [{ reference: 'steps', levels: [{ level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 460, hanging: 320 }, spacing: { after: 70 } }, run: { bold: true, color: ACC } } }] }] },
      sections: [{ properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1300, right: 1440, bottom: 1200, left: 1440 } } }, children: [
        h(D.HeadingLevel.TITLE, INFO.name + ' email signature'),
        p('This document holds the two ' + INFO.name + ' email signatures. Pick one, replace the sample details with your own, and copy it into Outlook.'),
        h(D.HeadingLevel.HEADING_1, 'How to add it to Outlook'),
        step('Replace the name, job title, phone number and email address in the signature you want with your own.'),
        step('Click anywhere in that signature, then click the small square handle at its top left corner to select the whole block, and copy it.'),
        step('In Outlook, open the signature settings. In Outlook for Windows they are under File, Options, Mail, Signatures. In the new Outlook and Outlook on the web they are under Settings, Accounts, Signatures.'),
        step('Create a new signature, paste, and save it.'),
        h(D.HeadingLevel.HEADING_2, 'Signature without a photo'), plain,
        h(D.HeadingLevel.HEADING_2, 'Signature with a photo'), withPhoto,
        new P({ style: 'Small', children: [new T('To use your own photo, right-click the grey circle and choose Change Picture. Start with a square photo, then use Crop to Shape on the Picture Format tab and pick the oval, so the photo stays round.')] }),
        new P({ style: 'Small', children: [new T('The signature is set in Arial on purpose. Arial is on every computer and phone, so the signature looks the same for the person who receives it.')] })] }] });
    const zip = await JSZip.loadAsync(await (await D.Packer.toBlob(doc)).arrayBuffer());
    for (const name of Object.keys(zip.files)) if (zip.files[name].dir) delete zip.files[name];      // entries that only name a folder trouble some co-editing services
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }
  return { build: build };
});
