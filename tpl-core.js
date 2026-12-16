/* The family's PowerPoint template: backgrounds in the style of phoenixoutcomes.com and the kinds of slides the company's decks use, in each brand's own colors.
   Every word on the sample slides is placeholder text. This one file builds the deck both on the command line (build_brand.js) and in the brand hub's page.
   BrandDeck.build(PptxGenJS, JSZip, info, get) resolves to the finished .pptx as bytes. info is { key, name, logo_ratio }; get(name) resolves to a picture as 'image/png;base64,...'. */
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.BrandDeck = factory(); })(typeof self !== 'undefined' ? self : this, function () {
const NAVY = '0D1E40', DEEP = '0C1C49', MUTED = '55638A', LINE = 'D9DEE8', SOFT = 'F4F6FA', WHITE = 'FFFFFF', PALE = 'C9D3EE';
// What differs from brand to brand.
//   accent     the flat brand color for accent words, labels and the first chart color
//   onDark     the flat brand color for labels and dates on the dark slides
//   chart      the chart colors, in order
//   tint       the pale fill behind icons and tags, and its outline
//   blend      the brand blend for shapes;  icon: the blend for icons, the Done marks and the sparkle
//   mascots    true for PhoenixTeam: Flare and Pivot appear small on a few sample slides, and one slide holds every mascot picture
//   endorse    the line that ties the brand to PhoenixTeam; a picture of it in the PhoenixTeam blend sits at the foot of the two title slides, away from the logo
// PhoenixTeam only: red is never a flat color. It appears only as the short first part of the blend, which is mostly dark orange to light orange.
const BRANDS = {
  pt:      { mascots: true, accent: 'F5681E', onDark: 'F5681E', second: 'FF9A22', line: 'ED461F', chart: ['F5681E', DEEP, 'FF9A22'], tint: 'FFF2E8', tintLine: 'FBD3B8', extra: 'ED461F',
             blend: [[0, 'D4182A'], [10000, 'E9331F'], [34000, 'F5681E'], [100000, 'FF9A22']], icon: [[0, 'D4182A'], [35000, 'E9331F'], [100000, 'F5681E']],
             titleNote: 'Title slide. Color one phrase of the title orange, the way the website does.' },
  burst:   { accent: '5567E3', onDark: '07B1D8', second: '07B1D8', line: '5567E3', chart: ['5567E3', DEEP, '07B1D8'], tint: 'EEF1FD', tintLine: 'C9D2F8', extra: 'A61CEF',
             blend: [[0, '07B1D8'], [50000, '5567E3'], [100000, 'A61CEF']], icon: [[0, '07B1D8'], [50000, '5567E3'], [100000, 'A61CEF']], endorse: 'Powered by PhoenixTeam' },
  bluephx: { accent: '46A4DA', onDark: '46A4DA', second: '46A4DA', line: '46A4DA', chart: ['46A4DA', DEEP, 'EA1F28'], tint: 'EAF4FB', tintLine: 'C2DDF0', extra: 'EA1F28',
             blend: [[0, '46A4DA'], [100000, '46A4DA']], icon: [[0, '46A4DA'], [100000, '46A4DA']], onBlend: '0C1C49' },
  futures: { accent: '01A26C', onDark: 'ACF450', second: 'ACF450', line: '01A26C', chart: ['01A26C', DEEP, 'ACF450'], tint: 'E8F7F1', tintLine: 'BFE6D5', extra: '006E79',
             blend: [[0, '006E79'], [50000, '01A26C'], [100000, 'ACF450']], icon: [[0, '006E79'], [50000, '01A26C'], [100000, 'ACF450']], endorse: 'A PhoenixTeam Initiative',
             hero: { file: 'sparkle_futures.png', ratio: 1729 / 1792, h: 5.8, right: 0.4, y: 0.82 } },      // the glass sparkle and its ring of photographs from the top of aifutures.com take the place of the stacked layers
};

async function build(PptxGenJS, JSZip, INFO, get) {
  const KEY = INFO.key, BR = BRANDS[KEY], NAME = INFO.name;
  const W = 13.333, H = 7.5, M = 0.75, CW = W - 2 * M;
  const ORANGE = BR.accent, ON_DARK = BR.onDark, AMBER = BR.second, SOLID = BR.line, TINT = BR.tint;       // the names date from the PhoenixTeam build: ORANGE is the flat accent, AMBER the lighter second color
  // PowerPoint can fill shapes with a blend, but pptxgenjs cannot ask for that, so shapes that should carry one are given a stand-in color that is swapped for the blend after the deck is written.
  const BLEND = BR.blend, WARM = BR.blend, ICON_BLEND = BR.icon; const AS_BLEND = 'FE0101', AS_WARM = 'FE0303', AS_ICON = 'FE0404';
  const LOGO_RATIO = INFO.logo_ratio;      // width over height of the logo
  const THEME = { name: NAME, headFontFace: 'Sora', bodyFontFace: 'Hanken Grotesk',
    colors: { dk1: NAVY, lt1: WHITE, dk2: DEEP, lt2: TINT, accent1: ORANGE, accent2: DEEP, accent3: BR.chart[2], accent4: BR.extra, accent5: '8A94A8', accent6: '5B6B8C', hlink: BR.extra === 'EA1F28' ? ORANGE : BR.extra, folHlink: '5B6B8C' } };
  const pres = new PptxGenJS(); pres.layout = 'LAYOUT_WIDE'; pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = NAME + ' presentation template'; pres.author = NAME; pres.company = NAME; pres.subject = 'Presentation template';
  const C = pres.SchemeColor; const IMG = {}; for (const n of ['logo-color', 'logo-color-for-dark', 'icon-color', 'bg-light', 'bg-wash', 'bg-dark', 'bg-calm', 'hero', 'hero-dark', 'spark']) IMG[n] = await get(n); if (BR.endorse) IMG.endorse = await get('endorse');
  const logo = (id) => IMG[id]; const icon = (name, color) => get('icon-' + name + '-' + color);
  const sparkO = IMG.spark;
  const lw = (h) => h * LOGO_RATIO;

  // ------------------------------------------------------------------ layouts
  const num = (color) => ({ x: W - M - 0.8, y: 6.88, w: 0.8, h: 0.3, fontSize: 11, color, align: 'right' });
  const foot = (dark) => ({ image: { data: logo(dark ? 'logo-color-for-dark' : 'logo-color'), x: M, y: 6.88, w: lw(0.27), h: 0.27 } });
  const ph = (name, type, o, text) => ({ placeholder: { options: Object.assign({ name, type, x: M, w: CW, align: 'left', valign: 'top', margin: 0, color: C.text1 }, o), text } });
  const label = (o) => ph('label', 'body', Object.assign({ y: 0.55, h: 0.32, fontSize: 13, bold: true, color: C.accent1, valign: 'middle' }, o), 'Add a short label');
  const title = (o) => ph('title', 'title', Object.assign({ y: 0.86, h: 0.95, fontSize: 30, bold: true, valign: 'middle' }, o), 'Click to add a title');
  const body = (name, o, text) => ph(name, 'body', Object.assign({ y: 2.05, h: 4.45, fontSize: 20, paraSpaceAfter: 12 }, o), text || 'Click to add text');
  const cover = (dark) => [
    { image: { data: logo(dark ? 'logo-color-for-dark' : 'logo-color'), x: M, y: 0.62, w: lw(0.44), h: 0.44 } },
    BR.hero ? { image: { data: IMG.hero, x: W - BR.hero.right - BR.hero.h * BR.hero.ratio, y: BR.hero.y, w: BR.hero.h * BR.hero.ratio, h: BR.hero.h } }
      : { image: { data: dark ? IMG['hero-dark'] : IMG.hero, x: W - 0.45 - 6.0 * 840 / 860, y: 0.75, w: 6.0 * 840 / 860, h: 6.0 } },      // the stacked layers from the home page, as an outline
    title({ y: 1.95, w: 6.5, h: 2.75, fontSize: 44, valign: 'bottom', color: dark ? C.background1 : C.text1 }),
    body('subtitle', { y: 4.9, w: 6.0, h: 0.95, fontSize: 20, color: dark ? PALE : MUTED }, 'Click to add a subtitle'),
    body('date', { y: 5.95, w: 7.5, h: 0.4, fontSize: 14, color: dark ? PALE : MUTED }, 'Presenter and date')]
    .concat(BR.endorse ? [{ image: { data: IMG.endorse, x: M, y: 6.86, w: 14 * 0.27, h: 0.27, altText: BR.endorse } }] : []);      // a picture 14 wide by 1 high, in the PhoenixTeam blend
  pres.defineSlideMaster({ title: 'Title', background: { path: 'bg-wash.jpg', data: IMG['bg-wash'] }, objects: cover(false) });
  pres.defineSlideMaster({ title: 'Title, dark', background: { path: 'bg-dark.jpg', data: IMG['bg-dark'] }, objects: cover(true) });
  pres.defineSlideMaster({ title: 'Section', background: { path: 'bg-dark.jpg', data: IMG['bg-dark'] }, objects: [
    label({ y: 2.25, color: ON_DARK }), title({ y: 2.62, w: 9.6, h: 1.7, fontSize: 44, color: C.background1, valign: 'top' }),
    body('subtitle', { y: 4.45, w: 8.2, h: 0.9, fontSize: 20, color: PALE }, 'Click to add a line about this section'), foot(true)], slideNumber: num(PALE) });
  const light = { path: 'bg-light.png', data: IMG['bg-light'] }, calm = { path: 'bg-calm.jpg', data: IMG['bg-calm'] };
  pres.defineSlideMaster({ title: 'Title and content', background: light, objects: [label({}), title({}), body('body', {}), foot(false)], slideNumber: num(MUTED) });
  pres.defineSlideMaster({ title: 'Two columns', background: light, objects: [label({}), title({}), body('left', { w: 5.7 }), body('right', { x: W - M - 5.7, w: 5.7 }), foot(false)], slideNumber: num(MUTED) });
  pres.defineSlideMaster({ title: 'Text and picture', background: light, objects: [label({ y: 1.55, w: 5.3 }), title({ y: 1.9, w: 5.3, h: 2.0, fontSize: 32, valign: 'top' }), body('body', { y: 4.05, w: 5.3, h: 2.4, fontSize: 18 }), foot(false)], slideNumber: num(MUTED) });
  pres.defineSlideMaster({ title: 'Title only', background: light, objects: [label({}), title({}), foot(false)], slideNumber: num(MUTED) });
  pres.defineSlideMaster({ title: 'Title only, dark', background: calm, objects: [label({ color: ON_DARK }), title({ color: C.background1 }), foot(true)], slideNumber: num(PALE) });
  pres.defineSlideMaster({ title: 'Statement', background: { path: 'bg-dark.jpg', data: IMG['bg-dark'] }, objects: [
    { image: { data: sparkO, x: M, y: 1.25, w: 0.6, h: 0.6 } },
    title({ y: 2.05, w: 10.6, h: 2.7, fontSize: 36, color: C.background1, valign: 'top' }),
    body('source', { y: 4.95, w: 10.6, h: 0.9, fontSize: 18, color: PALE }, 'Click to add who said it'), foot(true)], slideNumber: num(PALE) });
  pres.defineSlideMaster({ title: 'Closing', background: { path: 'bg-dark.jpg', data: IMG['bg-dark'] }, objects: [
    { image: { data: logo('logo-color-for-dark'), x: (W - lw(0.9)) / 2, y: 2.45, w: lw(0.9), h: 0.9 } },
    title({ y: 3.95, h: 0.9, fontSize: 32, color: C.background1, align: 'center' }),
    body('contact', { y: 4.9, h: 1.2, fontSize: 18, color: PALE, align: 'center' }, 'Click to add contact details')] });

  // ------------------------------------------------------------------ helpers for the sample slides
  let n = 0; const nm = (s) => `${s} ${++n}`;
  const tx = (s, text, o) => s.addText(text, Object.assign({ fontSize: 14, color: C.text1, margin: 0, valign: 'top', isTextBox: true, objectName: nm('Text') }, o));
  const box = (s, x, y, w, h, o = {}) => s.addShape(pres.ShapeType.roundRect, Object.assign({ x, y, w, h, rectRadius: 0.12, fill: { color: WHITE }, line: { color: LINE, width: 0.75 }, objectName: nm('Card') }, o));
  const pill = (s, text, x, y, w, o = {}) => s.addText(text, Object.assign({ shape: pres.ShapeType.roundRect, rectRadius: 0.14, x, y, w, h: 0.3, fontSize: 11, bold: true, color: C.accent1, fill: { color: TINT }, line: { color: BR.tintLine, width: 0.75 }, align: 'center', valign: 'middle', margin: 0, objectName: nm('Tag') }, o));
  const chip = async (s, name, x, y, size = 0.62, dark = false) => { s.addShape(pres.ShapeType.roundRect, { x, y, w: size, h: size, rectRadius: 0.1, fill: { color: dark ? '16295F' : TINT }, line: { color: dark ? '2B3E78' : BR.tintLine, width: 0.75 }, objectName: nm('Icon tile') });
    s.addImage({ data: await icon(name, 'blend'), x: x + size * 0.22, y: y + size * 0.22, w: size * 0.56, h: size * 0.56, objectName: nm('Icon') }); };
  const add = (master, section, t, lab, notes) => { const s = pres.addSlide({ masterName: master, sectionTitle: section }); if (t) s.addText(t, { placeholder: 'title' }); if (lab) s.addText(lab, { placeholder: 'label' }); if (notes) s.addNotes(notes); return s; };
  const acc = (a, b, dark) => [{ text: a }, { text: b, options: { color: dark ? ON_DARK : C.accent1 } }];      // words are flat orange; the blend is kept for shapes and artwork, where it draws the same in every program
  // a mascot, small and out of the way of the words; every mascot picture is square
  const mascot = async (s, name, x, y, size) => { if (BR.mascots) s.addImage({ data: await get('mascot-' + name), x, y, w: size, h: size, altText: name.replace(/-/g, ' '), objectName: nm('Mascot') }); };
  let s;

  // ------------------------------------------------------------------ sample slides
  // A one-off deck built on these layouts (an announcement, say) passes its own slides in INFO.slides; the template itself gets the sample slides.
  if (typeof INFO.slides === 'function') await INFO.slides({ pres, add, acc, tx, box, chip, icon, mascot, nm, C, W, H, M, CW, MUTED, PALE, LINE, ON_DARK, AS_BLEND, WHITE, NAVY, DEEP }); else {
  pres.addSection({ title: 'Opening' });
  s = add('Title', 'Opening', acc('Presentation title with ', 'an accent phrase.'), null, BR.titleNote || 'Title slide. Color one phrase of the title in the brand color.');
  s.addText('A subtitle that says who this is for and what they will get from it.', { placeholder: 'subtitle' }); s.addText('Presenter name, month and year', { placeholder: 'date' });
  s = add('Title, dark', 'Opening', acc('Presentation title with ', 'an accent phrase.', true), null, 'The dark version of the title slide. Keep whichever of the two title slides suits the room and delete the other.');
  s.addText('A subtitle that says who this is for and what they will get from it.', { placeholder: 'subtitle' }); s.addText('Presenter name, month and year', { placeholder: 'date' });

  s = add('Title only', 'Opening', 'Agenda', 'Kickoff call', 'Agenda. One row for each part of the meeting, with a line of detail and the time it takes.');
  const ag = [['Introductions', 'Say who is in the room and what each person is responsible for.', '10 min'], ['Approach', 'Walk through the scope, the schedule and how the teams will work together.', '25 min'], ['Next steps', 'Agree the actions for the coming week and who owns each.', '10 min'], ['Open discussion', 'Leave time for questions and for anything that needs adjusting.', '15 min']];
  ag.forEach((r, i) => { const y = 2.1 + i * 1.08;
    s.addText('0' + (i + 1), { shape: pres.ShapeType.ellipse, x: M, y: y + 0.08, w: 0.62, h: 0.62, fontSize: 14, bold: true, color: C.background1, fill: { color: C.text1 }, align: 'center', valign: 'middle', margin: 0, objectName: nm('Number') });
    tx(s, r[0], { x: M + 0.95, y, w: 8.6, h: 0.4, fontSize: 20, bold: true }); tx(s, r[1], { x: M + 0.95, y: y + 0.42, w: 8.6, h: 0.36, fontSize: 14, color: MUTED });
    tx(s, r[2], { x: W - M - 1.6, y: y + 0.14, w: 1.6, h: 0.4, fontSize: 16, bold: true, align: 'right' });
    if (i < ag.length - 1) s.addShape(pres.ShapeType.line, { x: M, y: y + 0.94, w: CW, h: 0, line: { color: LINE, width: 0.75 }, objectName: nm('Rule') }); });

  await mascot(s, 'Flare-coffee', W - M - 1.2, 0.6, 1.2);

  pres.addSection({ title: 'Layouts' });
  s = add('Section', 'Layouts', 'Section title', 'Part one', 'Section divider. Use it between the main parts of a longer deck.'); s.addText('A short line that says what this section covers.', { placeholder: 'subtitle' });

  s = add('Title and content', 'Layouts', 'How to use this template', 'Start here', 'Plain title and text. Type into the placeholders.');
  s.addText(['Install Sora and Hanken Grotesk from the brand hub before you start, so the slides look the way they were designed.', 'Add a slide with New Slide and pick a layout. Each layout carries the right background, fonts and logo.',
    'Copy a sample slide when you need its cards, timeline or table, then replace the placeholder words.', 'Give each slide one message and write the title as that message.', 'Delete the sample slides you do not need.'].map((t, i, a) => ({ text: t, options: { bullet: true, breakLine: i < a.length - 1 } })), { placeholder: 'body' });

  s = add('Text and picture', 'Layouts', acc('A headline that makes one point, ', 'with a picture beside it.'), 'Overview', 'Headline on the left and a picture, diagram or screenshot on the right.');
  s.addText('Two or three sentences explain the point in plain words. Keep this short, because the picture on the right should carry most of the slide.', { placeholder: 'body' });
  box(s, 6.75, 1.25, W - M - 6.75, 5.2, { fill: { color: SOFT } }); s.addImage({ data: await icon('FiImage', '8A94A8'), x: 9.25, y: 3.1, w: 0.9, h: 0.9, objectName: nm('Icon') });
  tx(s, 'Place a picture, a diagram or a screenshot here.', { x: 7.2, y: 4.15, w: W - M - 7.65, h: 0.4, fontSize: 14, color: MUTED, align: 'center' });

  s = add('Text and picture', 'Layouts', 'A framework with parts that overlap', 'How it fits together', 'Four overlapping circles for a framework, with the logo where they meet. Change the words in each circle.');
  s.addText('Use this slide when several areas of work meet in one place. Name each area in its circle and say in a sentence here what happens where they overlap.', { placeholder: 'body' });
  const cx = 9.55, cy = 3.85, r = 1.55, off = 1.05;
  [['First area', 0, -off, ORANGE], ['Second area', off, 0, DEEP], ['Third area', 0, off, ORANGE], ['Fourth area', -off, 0, DEEP]].forEach(([t, dx, dy, col]) => {
    s.addShape(pres.ShapeType.ellipse, { x: cx + dx - r, y: cy + dy - r, w: 2 * r, h: 2 * r, fill: { color: col, transparency: 14 }, line: { color: WHITE, width: 1.5 }, objectName: nm('Circle') });
    tx(s, t, { x: cx + dx * 1.72 - 0.75, y: cy + dy * 1.72 - 0.3, w: 1.5, h: 0.6, fontSize: 14, bold: true, color: C.background1, align: 'center', valign: 'middle' }); });
  s.addShape(pres.ShapeType.ellipse, { x: cx - 0.62, y: cy - 0.62, w: 1.24, h: 1.24, fill: { color: WHITE }, line: { color: WHITE, width: 1 }, objectName: nm('Center') });
  s.addImage({ data: logo('icon-color'), x: cx - 0.46, y: cy - 0.46, w: 0.92, h: 0.92, objectName: nm('Logo') });

  s = add('Title only', 'Layouts', 'Services or workstreams in columns', 'What we do', 'Columns for services, workstreams or options. Each card has a heading, a line that sums it up and a short list.');
  const cols = [['FiLayers', 'First service'], ['FiCompass', 'Second service'], ['FiCpu', 'Third service'], ['FiBookOpen', 'Fourth service']]; const gw = 0.28, cw4 = (CW - 3 * gw) / 4;
  for (let i = 0; i < 4; i++) { const x = M + i * (cw4 + gw); box(s, x, 2.05, cw4, 3.6); await chip(s, cols[i][0], x + 0.25, 2.28);
    tx(s, cols[i][1], { x: x + 0.25, y: 3.05, w: cw4 - 0.5, h: 0.38, fontSize: 18, bold: true }); tx(s, 'One line that sums up this service.', { x: x + 0.25, y: 3.45, w: cw4 - 0.5, h: 0.5, fontSize: 13, bold: true, color: C.accent1 });
    tx(s, ['Name the first thing it includes.', 'Name the second thing.', 'Name the third thing.', 'Name the fourth thing.'].map((t, k, a) => ({ text: t, options: { bullet: { indent: 13 }, breakLine: k < a.length - 1 } })), { x: x + 0.25, y: 4.02, w: cw4 - 0.5, h: 1.5, fontSize: 13, paraSpaceAfter: 5 }); }
  box(s, M, 5.87, CW, 0.78, { fill: { color: SOFT } }); tx(s, 'Partners and proof points', { x: M + 0.3, y: 5.87, w: 3, h: 0.78, fontSize: 14, bold: true, valign: 'middle' });
  for (let i = 0; i < 5; i++) s.addText('Logo', { shape: pres.ShapeType.roundRect, rectRadius: 0.08, x: 4.3 + i * 1.7, y: 6.03, w: 1.4, h: 0.46, fontSize: 11, color: MUTED, fill: { color: WHITE }, line: { color: LINE, width: 0.75 }, align: 'center', valign: 'middle', margin: 0, objectName: nm('Logo space') });

  s = add('Title only', 'Layouts', 'Objectives and outcomes', 'Working session', 'Objectives on the left and what came out of the session on the right.');
  const half = (CW - 0.4) / 2; box(s, M, 2.05, half, 4.5); box(s, M + half + 0.4, 2.05, half, 4.5, { fill: { color: C.text2 }, line: { color: C.text2, width: 0.75 } });
  tx(s, 'Objectives', { x: M + 0.35, y: 2.3, w: half - 0.7, h: 0.4, fontSize: 20, bold: true }); tx(s, 'Outcomes', { x: M + half + 0.75, y: 2.3, w: half - 0.7, h: 0.4, fontSize: 20, bold: true, color: C.background1 });
  for (let i = 0; i < 4; i++) { const y = 2.95 + i * 0.86;
    s.addImage({ data: await icon('FiCheckCircle', 'blend'), x: M + 0.35, y: y + 0.04, w: 0.3, h: 0.3, objectName: nm('Icon') }); tx(s, 'State an objective for the session in one sentence.', { x: M + 0.8, y, w: half - 1.15, h: 0.7, fontSize: 16 });
    s.addImage({ data: await icon('FiArrowRightCircle', 'blend'), x: M + half + 0.75, y: y + 0.04, w: 0.3, h: 0.3, objectName: nm('Icon') }); tx(s, 'State what was decided or produced in one sentence.', { x: M + half + 1.2, y, w: half - 1.15, h: 0.7, fontSize: 16, color: C.background1 }); }

  s = add('Title only', 'Layouts', 'Session objectives', 'Today', 'A few large cards, each with an icon and a short statement.');
  const g2 = [['FiMap', 'First objective'], ['FiTrendingUp', 'Second objective'], ['FiZap', 'Third objective'], ['FiSearch', 'Fourth objective']];
  for (let i = 0; i < 4; i++) { const x = M + (i % 2) * (half + 0.4), y = 2.05 + Math.floor(i / 2) * 2.3; box(s, x, y, half, 2.0); await chip(s, g2[i][0], x + 0.35, y + 0.38, 0.9);
    tx(s, g2[i][1], { x: x + 1.55, y: y + 0.4, w: half - 1.9, h: 0.4, fontSize: 20, bold: true }); tx(s, 'Describe it in a sentence that a new reader would understand.', { x: x + 1.55, y: y + 0.86, w: half - 1.9, h: 0.8, fontSize: 15, color: MUTED }); }

  s = add('Title only', 'Layouts', 'Key themes', 'What we heard', 'A longer list of themes or findings, each with an icon, a name and a line of detail.');
  const th = ['FiTarget', 'FiAlertTriangle', 'FiEye', 'FiDatabase', 'FiShield', 'FiUsers', 'FiSmile', 'FiSettings'];
  for (let i = 0; i < 8; i++) { const x = M + (i % 2) * (half + 0.4), y = 2.05 + Math.floor(i / 2) * 1.14; box(s, x, y, half, 0.98); await chip(s, th[i], x + 0.2, y + 0.19, 0.6);
    tx(s, 'Theme name', { x: x + 1.0, y: y + 0.14, w: half - 1.2, h: 0.34, fontSize: 16, bold: true }); tx(s, 'Say what the theme is and why it matters, in one sentence.', { x: x + 1.0, y: y + 0.5, w: half - 1.2, h: 0.36, fontSize: 13, color: MUTED }); }

  s = add('Title only', 'Layouts', 'The team', 'Who you will work with', 'Team slide. Replace each circle with a photo and keep the description to a sentence or two.');
  for (let i = 0; i < 4; i++) { const x = M + i * (cw4 + gw); box(s, x, 2.05, cw4, 4.45);
    s.addShape(pres.ShapeType.ellipse, { x: x + (cw4 - 1.5) / 2, y: 2.4, w: 1.5, h: 1.5, fill: { color: SOFT }, line: { color: LINE, width: 0.75 }, objectName: nm('Photo') }); s.addImage({ data: await icon('FiUser', '8A94A8'), x: x + (cw4 - 0.7) / 2, y: 2.8, w: 0.7, h: 0.7, objectName: nm('Icon') });
    tx(s, 'Full name', { x: x + 0.25, y: 4.12, w: cw4 - 0.5, h: 0.38, fontSize: 18, bold: true, align: 'center' }); tx(s, 'Role on this work', { x: x + 0.25, y: 4.53, w: cw4 - 0.5, h: 0.3, fontSize: 13, bold: true, color: C.accent1, align: 'center' });
    tx(s, 'A sentence about this person’s experience and what they will do on this work.', { x: x + 0.3, y: 4.98, w: cw4 - 0.6, h: 1.3, fontSize: 13, color: MUTED, align: 'center' }); }

  s = add('Title only', 'Layouts', 'A plan in phases', 'Approach', 'A plan that moves left to right in phases. Change the tags to weeks, months or stages.');
  const pw = (CW - 4 * 0.24) / 5; s.addShape(pres.ShapeType.line, { x: M + 0.4, y: 2.4, w: CW - 0.8, h: 0, line: { color: SOLID, width: 1.5 }, objectName: nm('Line') });
  for (let i = 0; i < 5; i++) { const x = M + i * (pw + 0.24); pill(s, ['Week 1', 'Week 2', 'Week 3', 'Weeks 4 and 5', 'Week 6'][i], x + (pw - 1.5) / 2, 2.25, 1.5); box(s, x, 2.85, pw, 2.9);
    tx(s, ['First', 'Second', 'Third', 'Fourth', 'Final'][i] + ' phase', { x: x + 0.22, y: 3.08, w: pw - 0.44, h: 0.36, fontSize: 16, bold: true }); tx(s, 'Say what happens in this phase in a sentence or two.', { x: x + 0.22, y: 3.5, w: pw - 0.44, h: 1.0, fontSize: 13, color: MUTED });
    s.addShape(pres.ShapeType.line, { x: x + 0.22, y: 4.62, w: pw - 0.44, h: 0, line: { color: LINE, width: 0.75 }, objectName: nm('Rule') }); tx(s, 'Deliverable', { x: x + 0.22, y: 4.74, w: pw - 0.44, h: 0.26, fontSize: 11, bold: true, color: C.accent1 }); tx(s, 'Name what is handed over.', { x: x + 0.22, y: 5.02, w: pw - 0.44, h: 0.5, fontSize: 13 }); }
  box(s, M, 5.98, CW, 0.56, { fill: { color: SOFT } }); tx(s, 'Add a note here about anything that falls outside the plan, such as preparation before the first week.', { x: M + 0.3, y: 5.98, w: CW - 0.6, h: 0.56, fontSize: 13, color: MUTED, valign: 'middle' });

  s = add('Title only', 'Layouts', 'Schedule and milestones', 'Plan', 'A table for a schedule. It is a real table, so rows and columns can be added in PowerPoint.');
  const hd = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: DEEP }, fontSize: 14 } }); const cellO = (i) => ({ fill: { color: i % 2 ? SOFT : WHITE }, fontSize: 14, color: NAVY });
  const rows = [[hd('When'), hd('Phase'), hd('What happens'), hd('Deliverable')]].concat(['Week 0', 'Week 1', 'Week 2', 'Week 3', 'Weeks 4 and 5', 'Week 6'].map((wk, i) => [{ text: wk, options: Object.assign(cellO(i), { bold: true }) }, { text: `Phase ${i + 1} name`, options: cellO(i) }, { text: 'Describe the main activity in a few words.', options: cellO(i) }, { text: 'Name the deliverable.', options: cellO(i) }]));
  s.addTable(rows, { x: M, y: 2.05, w: CW, colW: [1.9, 2.7, 4.5, CW - 9.1], rowH: 0.64, border: { type: 'solid', color: LINE, pt: 0.75 }, valign: 'middle', margin: [0, 0.16, 0, 0.16], objectName: 'Schedule table' });

  s = add('Title only', 'Layouts', 'The work at a glance', 'Summary', 'A summary with a few large numbers. Keep each label under the number to a few words.');
  tx(s, 'About this work', { x: M, y: 2.1, w: 5.4, h: 0.36, fontSize: 16, bold: true, color: C.accent1 });
  tx(s, 'Summarize the work in three or four sentences. Say who it is for, what problem it solves and how the teams have worked together so far.', { x: M, y: 2.55, w: 5.4, h: 1.7, fontSize: 15 });
  const sw3 = (W - M - 6.75 - 0.5) / 3; [['4', 'Label for the first number'], ['12', 'Label for the second number'], ['5+', 'Label for the third number']].forEach(([v, l], i) => { const x = 6.75 + i * (sw3 + 0.25); box(s, x, 2.05, sw3, 2.2);
    tx(s, v, { x, y: 2.25, w: sw3, h: 0.95, fontSize: 48, bold: true, color: C.accent1, align: 'center', valign: 'middle', fontFace: 'Sora' }); tx(s, l, { x: x + 0.2, y: 3.3, w: sw3 - 0.4, h: 0.7, fontSize: 13, bold: true, align: 'center' }); });
  box(s, M, 4.6, CW, 1.9, { fill: { color: SOFT } }); await chip(s, 'FiPackage', M + 0.35, 4.95, 1.2);
  tx(s, 'What we are building', { x: M + 1.95, y: 4.9, w: CW - 2.3, h: 0.36, fontSize: 16, bold: true, color: C.accent1 }); tx(s, 'Describe the thing being built or delivered in two sentences, and say what it will let people do that they cannot do today.', { x: M + 1.95, y: 5.32, w: CW - 2.3, h: 1.0, fontSize: 15 });

  s = add('Title only, dark', 'Layouts', 'Timeline and milestones', 'Progress', 'Dated milestones on the dark background. Fill the tag for what is done and outline the tag for what is coming.');
  for (let i = 0; i < 8; i++) { const x = M + (i % 2) * (half + 0.4), y = 2.1 + Math.floor(i / 2) * 1.08, done = i < 5;
    s.addShape(pres.ShapeType.roundRect, { x, y, w: half, h: 0.9, rectRadius: 0.1, fill: { color: '16295F', transparency: 25 }, line: { color: '2B3E78', width: 0.75 }, objectName: nm('Row') });
    pill(s, done ? 'Done' : 'Next', x + 0.22, y + 0.3, 0.9, done ? { color: BR.onBlend || WHITE, fill: { color: AS_ICON }, line: { color: SOLID, width: 0 } } : { color: ON_DARK, fill: { color: DEEP }, line: { color: ON_DARK, width: 0.75 } });
    tx(s, 'Month and day', { x: x + 1.35, y: y + 0.13, w: half - 1.6, h: 0.3, fontSize: 13, bold: true, color: ON_DARK }); tx(s, 'Name the milestone in a few words.', { x: x + 1.35, y: y + 0.45, w: half - 1.6, h: 0.32, fontSize: 14, color: C.background1 }); }

  await mascot(s, 'Pivot-flying', W - M - 1.9, 0.35, 1.9);

  s = add('Title only', 'Layouts', 'Charts pick up the brand colors on their own', 'Results', 'A chart with a short comment. Charts take the theme colors in this order.');
  s.addChart(pres.charts.BAR, ['This year', 'Last year', 'Two years ago'].map((name, k) => ({ name, labels: ['First quarter', 'Second quarter', 'Third quarter', 'Fourth quarter'], values: [[42, 51, 58, 66], [35, 40, 47, 52], [28, 31, 36, 41]][k] })), {
    x: M, y: 2.05, w: 7.6, h: 4.45, barDir: 'col', barGrouping: 'clustered', barGapWidthPct: 60, chartColors: BR.chart, showLegend: true, legendPos: 'b', legendFontFace: '+mn-lt', legendFontSize: 12, legendColor: NAVY,
    catAxisLabelFontFace: '+mn-lt', valAxisLabelFontFace: '+mn-lt', catAxisLabelColor: NAVY, valAxisLabelColor: NAVY, catAxisLabelFontSize: 12, valAxisLabelFontSize: 12, valGridLine: { color: LINE, size: 0.75 }, catGridLine: { style: 'none' }, objectName: 'Sample chart' });
  box(s, 8.75, 2.05, W - M - 8.75, 4.45); tx(s, 'Sample data', { x: 9.05, y: 2.35, w: W - M - 9.35, h: 0.36, fontSize: 16, bold: true, color: C.accent1 });
  tx(s, 'Replace this sample with your own numbers. Say what the chart shows in the slide title, and use this card for the one thing the audience should notice.', { x: 9.05, y: 2.8, w: W - M - 9.35, h: 3.3, fontSize: 15 });

  s = add('Statement', 'Layouts', 'A quotation or a single statement goes here, set large enough to read from the back of the room.', null, 'A quotation, a single statement or a conclusion.'); s.addText('Name, title and organization', { placeholder: 'source' });

  if (BR.mascots) {
    s = add('Title only, dark', 'Layouts', 'Flare and Pivot', 'Mascots', 'Every picture of the mascots. Copy one onto your own slide, keep it small and away from the words, and delete this slide if you do not need it.');
    const fl = ['standing', 'happy', 'wink', 'thumbs-up', 'high-five', 'jump-for-joy', 'coffee', 'laptop'], fw = CW / 8;
    for (let i = 0; i < 8; i++) await mascot(s, 'Flare-' + fl[i], M + i * fw + (fw - 1.36) / 2, 2.0, 1.36);
    const row = ['Together-high-five', 'Pivot-waving', 'Pivot-presenting', 'Pivot-at-work', 'Pivot-flying'], rw = CW / 5;
    for (let i = 0; i < 5; i++) await mascot(s, row[i], M + i * rw + (rw - 2.5) / 2, 3.75, 2.5);
  }

  pres.addSection({ title: 'Closing' });
  s = add('Title only', 'Closing', 'Next steps', 'After this meeting', 'Numbered next steps. Each has a short name and a sentence that says what will happen.');
  for (let i = 0; i < 5; i++) { const y = 2.05 + i * 0.9; box(s, M, y, CW, 0.76);
    s.addText('0' + (i + 1), { shape: pres.ShapeType.roundRect, rectRadius: 0.08, x: M + 0.14, y: y + 0.13, w: 0.5, h: 0.5, fontSize: 13, bold: true, color: BR.onBlend || C.background1, fill: { color: AS_BLEND }, align: 'center', valign: 'middle', margin: 0, objectName: nm('Number') });
    tx(s, 'Name the step', { x: M + 0.9, y: y + 0.1, w: 3.2, h: 0.56, fontSize: 15, bold: true, valign: 'middle' }); tx(s, 'Say what will happen, who owns it and when it is due.', { x: M + 4.2, y: y + 0.1, w: CW - 4.5, h: 0.56, fontSize: 14, color: MUTED, valign: 'middle' }); }
  await mascot(s, 'Flare-thumbs-up', W - M - 1.2, 0.6, 1.2);
  s = add('Closing', 'Closing', 'Thank you', null, 'Closing slide.'); s.addText('Name, title and contact details', { placeholder: 'contact' }); await mascot(s, 'Pivot-waving', W - M - 1.5, 5.35, 1.5);

  }
  const zip = await JSZip.loadAsync(await pres.write({ outputType: 'arraybuffer' })); let swapped = 0;
  // pptxgenjs writes Office's stock colors into the theme; this puts the brand's colors and name there instead.
  const slots = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'], part = 'ppt/theme/theme1.xml';
  const tname = THEME.name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const scheme = `<a:clrScheme name="${tname}">` + slots.map((k) => `<a:${k}><a:srgbClr val="${THEME.colors[k]}"/></a:${k}>`).join('') + '</a:clrScheme>';
  zip.file(part, (await zip.file(part).async('string')).replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, () => scheme).replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, (_, head) => head + tname + '"'));
  const grad = (stops) => `<a:gradFill rotWithShape="1"><a:gsLst>${stops.map(([p, c]) => `<a:gs pos="${p}"><a:srgbClr val="${c}"/></a:gs>`).join('')}</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>`;
  for (const name of Object.keys(zip.files)) {
    if (/^ppt\/charts\/[^/]+\.xml$/.test(name)) { const xml = await zip.file(name).async('string'); if (xml.includes('<c:crossesAt val="autoZero"/>')) zip.file(name, xml.split('<c:crossesAt val="autoZero"/>').join('<c:crosses val="autoZero"/>')); }
    if (!/^ppt\/(slides|slideLayouts)\/[^/]+\.xml$/.test(name)) continue; const xml = await zip.file(name).async('string');
    const out = xml.replace(/<a:solidFill><a:srgbClr val="(FE0101|FE0303|FE0404)"\s*\/?>(?:<\/a:srgbClr>)?<\/a:solidFill>/g, (_, m) => { swapped++; return grad(m === AS_BLEND ? BLEND : m === AS_ICON ? ICON_BLEND : WARM); });
    if (out !== xml) { if (/FE0101|FE0303|FE0404/.test(out)) throw new Error('a stand-in color is left in ' + name); zip.file(name, out); } }
  for (const name of Object.keys(zip.files)) if (zip.files[name].dir) delete zip.files[name];      // entries that only name a folder trouble some co-editing services
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
return { build: build, BRANDS: BRANDS };
});
