/* The one-page letterhead for each brand, as a Word document: the logo at the top, a sample letter to type over, and the brand's color line and website at the foot.
   This one file builds the letterhead both on the command line (build_letter.js) and in the brand hub's page.
   LetterDoc.build(docx, info, get) resolves to a docx Document, ready to pack. info is { key, name, logoRatio, text }; get('logo') and get('bar') resolve to the pictures as bytes. */
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.LetterDoc = factory(); })(typeof self !== 'undefined' ? self : this, function () {
  'use strict';
  var SITE = { pt: 'www.phoenixoutcomes.com', burst: 'www.phoenixburst.ai', bluephx: 'www.bluphx.com', futures: 'www.aifutures.com' };
  var ENDORSE = { burst: 'A PHOENIXTEAM COMPANY', futures: 'A PhoenixTeam Initiative' };
  var NAVY = '0D1E40', BODY = '1D2A44', GREY = '5B6B8C';
  function hx(c) { return String(c).replace('#', '').toUpperCase(); }

  function build(D, info, get) {
    return Promise.all([get('logo'), get('bar')]).then(function (pics) {
      var P = D.Paragraph, T = D.TextRun, ACC = hx(info.text), name = info.name;
      var single = { line: 240, lineRule: D.LineRuleType.AUTO };
      function line(text, after, o) { return new P(Object.assign({ spacing: { before: 0, after: after, line: 300 }, children: [new T(text)] }, o || {})); }
      var footLeft = [new T({ text: name, bold: true, color: NAVY })];
      if (ENDORSE[info.key]) {      // the line after the name; where it writes PHOENIXTEAM in capitals, that word is bold
        var words = ENDORSE[info.key], at = words.indexOf('PHOENIXTEAM');
        if (at < 0) footLeft.push(new T({ text: '   ' + words, color: GREY }));
        else footLeft.push(new T({ text: '   ' + words.slice(0, at), color: GREY }), new T({ text: 'PHOENIXTEAM', bold: true, color: GREY }), new T({ text: words.slice(at + 11), color: GREY }));
      }
      return new D.Document({
        creator: name, title: name + ' letterhead', description: 'Letterhead',
        styles: { default: { document: { run: { font: 'Hanken Grotesk', size: 22, color: BODY }, paragraph: { spacing: { after: 200, line: 300 } } } },
          paragraphStyles: [{ id: 'Small', name: 'Small text', basedOn: 'Normal', quickFormat: true, run: { size: 18, color: GREY }, paragraph: { spacing: { after: 0, line: 260 } } }] },
        sections: [{
          properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 2500, right: 1440, bottom: 1700, left: 1440, header: 800, footer: 640 } } },
          headers: { default: new D.Header({ children: [new P({ spacing: Object.assign({ before: 0, after: 0 }, single),
            children: [new D.ImageRun({ type: 'png', data: pics[0], transformation: { width: Math.round(36 * info.logoRatio), height: 36 }, altText: { title: name + ' logo', description: name + ' logo', name: name + ' logo' } })] })] }) },
          footers: { default: new D.Footer({ children: [
            new P({ spacing: Object.assign({ before: 0, after: 140 }, single), children: [new D.ImageRun({ type: 'png', data: pics[1], transformation: { width: 624, height: 4 }, altText: { title: 'Brand colors', description: 'The ' + name + ' color line', name: 'Brand colors' } })] }),
            new P({ style: 'Small', tabStops: [{ type: D.TabStopType.RIGHT, position: 9360 }], children: footLeft.concat([new T({ text: '\t' + SITE[info.key], bold: true, color: ACC })]) })] }) },
          children: [
            line('Month day, year', 360),
            line('Recipient name', 0), line('Title', 0), line('Company', 0), line('Street address', 0), line('City, State ZIP', 360),
            line('Dear Recipient name,', 200),
            line('This is the ' + name + ' letterhead. Replace this text with your letter. Use the first paragraph to say why you are writing, so the reader knows what the letter is about from the start.', 200),
            line('Use the middle of the letter for the details the reader needs, such as dates, amounts and next steps. Keep each paragraph to one subject, and keep the whole letter on one page when you can.', 200),
            line('Close by saying what you would like the reader to do next and how to reach you.', 360),
            line('Sincerely,', 760),
            new P({ spacing: { before: 0, after: 0, line: 300 }, children: [new T({ text: 'Your name', bold: true, color: NAVY })] }),
            line('Your title', 0), line('Email address and phone number', 0)
          ] }] });
    });
  }
  return { build: build, SITE: SITE, ENDORSE: ENDORSE };
});
