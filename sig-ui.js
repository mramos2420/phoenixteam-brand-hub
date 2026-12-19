/* The email signature builder on each company page. A person types their details, sees both signatures (without a photo and with one), and copies either straight from the page into Outlook.
   Copying from the page keeps every picture at full quality, which copying out of a Word document on a Mac does not.
   SigUI.panel(B, h) returns the panel; h carries the page's own helpers { el, toast, file, makeBtn }. */
window.SigUI = (function () {
  'use strict';
  var SITE = { pt: 'www.phoenixoutcomes.com', burst: 'www.phoenixburst.ai', bluephx: 'www.bluphx.com', futures: 'www.aifutures.com' };
  // The office address is fixed for each company: people can include it or leave it out, but not change it.
  var HQ = '1010 N Glebe Rd Ste 610, Arlington, VA 22201';
  var ADDRESS = { pt: HQ, burst: HQ, futures: HQ, bluephx: '34189 Hourglass St, Temecula, CA 92592' };
  // Social icons, for the companies that have their own accounts: small and grey, on the same line as the website. One tick box includes them all or leaves them all out; the links are fixed.
  var SOCIAL = { pt: [['linkedin', 'LinkedIn', 'https://www.linkedin.com/company/phoenixoutcomes'], ['instagram', 'Instagram', 'https://www.instagram.com/phoenixoutcomes'], ['facebook', 'Facebook', 'https://www.facebook.com/phoenixoutcomes']] };
  var ICON = 13;
  var NAVY = '#0D1E40', BODY = '#1D2A44', RULE = '#C9D0DD', FONT = 'Arial,Helvetica,sans-serif';
  var LOGO_H = 26, PHOTO = 92, LINE_TALL = [3, 124];
  var cache = {};

  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
  function dataUrl(path) {
    if (!cache[path]) cache[path] = fetch(path).then(function (r) { if (!r.ok) throw { code: 'missing' }; return r.blob(); }).then(function (blob) {
      return new Promise(function (ok, no) { var fr = new FileReader(); fr.onload = function () { ok(fr.result); }; fr.onerror = no; fr.readAsDataURL(blob); }); }).catch(function (e) { cache[path] = null; throw e; });
    return cache[path];
  }
  // A photo of any shape becomes a round picture, cut from its middle, at twice the size it is shown.
  function roundPhoto(file) {
    return new Promise(function (ok, no) {
      var url = URL.createObjectURL(file), img = new Image();
      img.onload = function () {
        var n = PHOTO * 2, c = document.createElement('canvas'); c.width = n; c.height = n; var x = c.getContext('2d'), s = Math.min(img.naturalWidth, img.naturalHeight);
        x.beginPath(); x.arc(n / 2, n / 2, n / 2, 0, Math.PI * 2); x.closePath(); x.clip(); x.imageSmoothingQuality = 'high';
        x.drawImage(img, (img.naturalWidth - s) / 2, (img.naturalHeight - s) / 2, s, s, 0, 0, n, n); URL.revokeObjectURL(url); ok(c.toDataURL('image/png'));
      };
      img.onerror = function () { URL.revokeObjectURL(url); no({ code: 'photo' }); }; img.src = url;
    });
  }
  // A phone's mail app narrows a signature to fit the screen. The width is held with min-width and the height is left to follow it,
  // so a picture can never be narrowed while it keeps its full height, which is what squeezes a round photo into an oval.
  function img(src, w, h, alt) { return '<img src="' + src + '" width="' + w + '" height="' + h + '" alt="' + esc(alt) + '" style="display:block;width:' + w + 'px;min-width:' + w + 'px;max-width:' + w + 'px;height:auto;border:0">'; }
  function cell(w, pad, inner) { return '<td width="' + (w + pad * 2) + '" style="padding:0 ' + pad + 'px;vertical-align:middle;width:' + w + 'px;min-width:' + w + 'px">' + inner + '</td>'; }
  function p(style, inner) { return '<p style="margin:0;font-family:' + FONT + ';' + style + '">' + inner + '</p>'; }
  var gap = '<span style="color:' + RULE + '">&nbsp;&nbsp;|&nbsp;&nbsp;</span>';

  // The signature as plain email markup: one table, every style written on the element, so it survives the paste into a mail program.
  function markup(B, v, pics, photo) {
    var site = SITE[B.key], contact = [];
    if (v.phone) contact.push('<span style="white-space:nowrap">' + esc(v.phone) + '</span>');
    if (v.email) contact.push('<a href="mailto:' + esc(v.email) + '" style="color:' + BODY + ';text-decoration:none;white-space:nowrap">' + esc(v.email) + '</a>');
    var title = v.title ? '<span style="color:' + B.text + '">' + esc(v.title) + '</span>' : '';
    // The line on the left runs the full height of the text beside it, so it grows and shrinks as lines are added or left out.
    // Each part's height is known from its line height: name 24, title 19 plus 9 below, each contact line 19, the website 19, and the logo 26 plus 10 above.
    var tall = 24 + (v.title ? 19 : 0) + 9 + (contact.length ? 19 : 0) + (v.address ? 19 : 0) + 19 + 10 + LOGO_H;
    var line = '<img src="' + pics.tall + '" width="' + LINE_TALL[0] + '" height="' + tall + '" alt="" style="display:block;width:' + LINE_TALL[0] + 'px;min-width:' + LINE_TALL[0] + 'px;height:' + tall + 'px;border:0">';
    // The website line shows the brand's name, linked to its website, in place of the address written out.
    var web = '<a href="https://' + site + '" style="color:' + B.text + ';font-weight:bold;text-decoration:none">' + esc(B.name) + '</a>';
    // Both signatures end with the full logo. The one with a photo starts with the photo; the one without starts with the gradient line.
    var text = p('font-size:19px;line-height:24px;font-weight:bold;color:' + NAVY, esc(v.name)) +
      p('font-size:14px;line-height:19px;padding-bottom:9px;color:' + B.text, title) +
      (contact.length ? p('font-size:13px;line-height:19px;color:' + BODY, contact.join(gap)) : '') +
      (v.address ? p('font-size:13px;line-height:19px;color:' + BODY, esc(v.address)) : '') +
      (v.social && v.social.length
        ? '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:0"><tbody><tr><td style="padding:0;vertical-align:middle">' + p('font-size:13px;line-height:19px', web) + '</td>' +
          v.social.map(function (s, i) { return '<td style="padding:0 0 0 ' + (i ? 9 : 14) + 'px;vertical-align:middle"><a href="' + s[2] + '" style="text-decoration:none">' + img(pics['social-' + s[0]], ICON, ICON, s[1]) + '</a></td>'; }).join('') + '</tr></tbody></table>'
        : p('font-size:13px;line-height:19px', web)) +
      p('padding-top:10px', img(pics.logo, Math.round(LOGO_H * B.logoRatio), LOGO_H, B.name));
    var lead = photo ? cell(PHOTO, 0, img(photo, PHOTO, PHOTO, v.name)) + cell(LINE_TALL[0], 20, line)
      : '<td width="' + (LINE_TALL[0] + 20) + '" style="padding:0 20px 0 0;vertical-align:middle;width:' + LINE_TALL[0] + 'px;min-width:' + LINE_TALL[0] + 'px">' + line + '</td>';
    return '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:0"><tbody><tr>' + lead + '<td style="padding:0;vertical-align:middle">' + text + '</td></tr></tbody></table>';
  }
  function plain(B, v) { return [v.name, v.title, B.name, v.phone, v.email, v.address, SITE[B.key]].concat((v.social || []).map(function (s) { return s[1] + ': ' + s[2]; })).filter(Boolean).join('\n'); }

  function panel(B, h) {
    var el = h.el, pics = null, photo = null, fields = {}, shown = {};
    var sample = { name: 'Full Name', title: 'Job Title', phone: '000.000.0000', email: 'name@email.com' };
    var placeholder = h.file(B.slug + '/sig/headshot.png');
    function preview() { var v = el('div', { class: 'sigpv' }); v.addEventListener('click', function (e) { if (e.target.closest && e.target.closest('a')) e.preventDefault(); }); return v; }      // the links are for the email, not for this page
    var viewPlain = preview(), viewPhoto = preview();
    function values() { var v = {}; Object.keys(sample).forEach(function (k) { v[k] = shown[k] && !shown[k].checked ? '' : (fields[k].value.trim() || sample[k]); }); v.address = addrOn.checked ? ADDRESS[B.key] : ''; v.social = socialOn && socialOn.checked ? (SOCIAL[B.key] || []) : []; return v; }
    function draw() { if (!pics) return; viewPlain.innerHTML = markup(B, values(), pics, null); viewPhoto.innerHTML = markup(B, values(), pics, photo || placeholder); }
    // The phone number can be left out of the signature with the tick box beside it. The email address is required.
    function field(key, label, type, optional) {
      var i = el('input', { type: type || 'text', placeholder: sample[key], autocomplete: 'off', id: 'sig-' + B.key + '-' + key }); fields[key] = i; i.addEventListener('input', draw);
      if (!optional) return el('label', { for: i.id }, [label, i]);
      var box = el('input', { type: 'checkbox', checked: true, id: i.id + '-on' }); shown[key] = box;
      box.addEventListener('change', function () { i.disabled = !box.checked; draw(); });
      return el('div', { class: 'opt' }, [el('label', { for: i.id, text: label }), el('label', { class: 'tick', for: box.id }, [box, 'Include']), i]);
    }

    // the office address: shown as text, with only a tick box to include it or leave it out
    var addrOn = el('input', { type: 'checkbox', checked: true, id: 'sig-' + B.key + '-address-on' });
    var addrText = el('p', { class: 'addr', text: ADDRESS[B.key] });
    addrOn.addEventListener('change', function () { addrText.classList.toggle('off', !addrOn.checked); draw(); });
    var addrRow = el('div', { class: 'opt' }, [el('label', { text: 'Office address' }), el('label', { class: 'tick', for: addrOn.id }, [addrOn, 'Include']), addrText]);
    // the social icons: all of them or none, with one tick box and nothing to type
    var socialOn = null, socialRow = null;
    if (SOCIAL[B.key]) {
      socialOn = el('input', { type: 'checkbox', checked: true, id: 'sig-' + B.key + '-social-on' });
      var socialText = el('p', { class: 'addr', text: SOCIAL[B.key].map(function (s) { return s[1]; }).join(', ') });
      socialOn.addEventListener('change', function () { socialText.classList.toggle('off', !socialOn.checked); draw(); });
      socialRow = el('div', { class: 'opt' }, [el('label', { text: 'Social icons' }), el('label', { class: 'tick', for: socialOn.id }, [socialOn, 'Include']), socialText]);
    }
    function copier(view, withPhoto) {
      var b = el('button', { class: 'btn', type: 'button', text: 'Copy this signature', disabled: true });
      b.addEventListener('click', function () {
        // the email address is required: a signature is not copied until one is typed in
        if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(fields.email.value.trim())) { h.toast('Add your email address first. It is required in the signature.'); fields.email.focus(); return; }
        var html = markup(B, values(), pics, withPhoto ? photo : null), text = plain(B, values());
        function done() { h.toast('Copied. Paste it into your Outlook signature settings.'); }
        function bySelection() {
          var r = document.createRange(), s = window.getSelection(), ok = false; r.selectNodeContents(view); s.removeAllRanges(); s.addRange(r);
          try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
          if (ok) { s.removeAllRanges(); done(); } else h.toast('The signature is selected. Press Command C on a Mac, or Control C on Windows, to copy it.');
        }
        try {
          if (navigator.clipboard && navigator.clipboard.write && window.ClipboardItem) {
            navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]).then(done, bySelection); return;
          }
        } catch (e) { /* fall through to copying the selection */ }
        bySelection();
      });
      return b;
    }
    var copyPlain = copier(viewPlain, false), copyPhoto = copier(viewPhoto, true);

    var pick = el('input', { type: 'file', accept: 'image/*', hidden: true });
    var add = el('button', { class: 'btn alt sm', type: 'button', text: 'Add your photo' });
    add.addEventListener('click', function () { pick.click(); });
    pick.addEventListener('change', function () {
      var f = pick.files && pick.files[0]; pick.value = ''; if (!f) return;
      roundPhoto(f).then(function (url) { photo = url; add.textContent = 'Change the photo'; copyPhoto.disabled = !pics; draw(); }, function () { h.toast('That picture could not be opened. Try a JPG or PNG file.'); });
    });

    var base = h.file(B.slug + '/sig/');
    var socials = SOCIAL[B.key] || [];
    Promise.all([dataUrl(base + 'logo-2x.png'), dataUrl(base + 'divider-tall-2x.png')].concat(socials.map(function (s) { return dataUrl(base + 'social-' + s[0] + '-2x.png'); }))).then(function (u) {
      pics = { logo: u[0], tall: u[1] }; socials.forEach(function (s, i) { pics['social-' + s[0]] = u[2 + i]; }); copyPlain.disabled = false; copyPhoto.disabled = !photo; draw();
    }, function () { viewPlain.textContent = 'The signature could not be loaded. Reload the page and try again.'; });

    return el('div', { class: 'panel sigbox' }, [
      el('div', { class: 'sig' }, [
        el('div', {}, [field('name', 'Full name'), field('title', 'Job title'), field('phone', 'Phone', 'tel', true), field('email', 'Email (required)', 'email'), addrRow, socialRow,
          el('div', { class: 'photo' }, [el('label', { text: 'Photo, for the signature with a photo' }), el('div', { class: 'btnrow' }, [add, pick])])]),
        el('div', {}, [
          el('h4', { text: 'Without a photo' }), viewPlain, el('div', { class: 'btnrow' }, [copyPlain]),
          el('h4', { text: 'With a photo', style: 'margin-top:28px' }), viewPhoto, el('div', { class: 'btnrow' }, [copyPhoto])])])]);
  }
  return { panel: panel, markup: markup };
})();
