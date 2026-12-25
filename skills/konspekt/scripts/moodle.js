// Читає матеріали Moodle просто зі сторінки, під входом користувача, без збереження файлів на комп'ютер.
// Встав увесь текст у виконання JavaScript на відкритій сторінці Moodle, а в кінці додай один виклик:
//   await M.course(925)              перелік тем і матеріалів курсу
//   await M.text(43075)              текст .docx або .pptx з ресурсу (id з адреси mod/resource/view.php?id=)
//   await M.text(43075, 60000)       продовження з указаного символу, якщо текст довгий
// Нічого не надсилає й не змінює: лише запити GET до того самого сайту.
globalThis.M = {
  size: 60000,
  ent: s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&amp;/g, '&'),
  list(buf) {
    const v = new DataView(buf), u = new Uint8Array(buf), out = [];
    let e = u.length - 22;
    while (e > 0 && v.getUint32(e, true) !== 0x06054b50) e--;
    if (e <= 0) return out;
    let p = v.getUint32(e + 16, true);
    for (let i = v.getUint16(e + 10, true); i > 0; i--) {
      const nl = v.getUint16(p + 28, true);
      out.push({ name: new TextDecoder().decode(u.slice(p + 46, p + 46 + nl)), size: v.getUint32(p + 20, true),
        method: v.getUint16(p + 10, true), at: v.getUint32(p + 42, true) });
      p += 46 + nl + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    }
    return out;
  },
  async part(buf, f) {
    const v = new DataView(buf), st = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true);
    const raw = new Uint8Array(buf).slice(st, st + f.size);
    if (!f.method) return new TextDecoder().decode(raw);
    return new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
  },
  paras(xml, ns) {
    return (xml.match(new RegExp(`<${ns}:p[ >][\\s\\S]*?</${ns}:p>`, 'g')) || []).map(p =>
      M.ent((p.match(new RegExp(`<${ns}:t(?: [^>]*)?>[^<]*|<${ns}:tab/>|<${ns}:br/?>`, 'g')) || [])
        .map(t => t.startsWith(`<${ns}:t>`) || t.startsWith(`<${ns}:t `) ? t.replace(/^<[^>]*>/, '') : ' ').join(''))).filter(x => x.trim());
  },
  async office(buf) {
    const files = M.list(buf), num = f => +f.name.match(/(\d+)\.xml$/)[1];
    const doc = files.find(f => f.name === 'word/document.xml');
    if (doc) {
      const notes = files.find(f => f.name === 'word/footnotes.xml');
      return [...M.paras(await M.part(buf, doc), 'w'), ...(notes ? ['[Виноски]', ...M.paras(await M.part(buf, notes), 'w')] : [])].join('\n');
    }
    const slides = files.filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f.name)).sort((a, b) => num(a) - num(b));
    if (!slides.length) return null;
    const out = [];
    for (const s of slides) {
      const n = num(s), pics = files.find(f => f.name === `ppt/slides/_rels/slide${n}.xml.rels`);
      const rel = pics ? await M.part(buf, pics) : '';
      const images = (rel.match(/\/image"/g) || []).length;
      out.push(`[Слайд ${n}${images ? `, зображень: ${images}` : ''}]`, ...M.paras(await M.part(buf, s), 'a'));
      const link = rel.match(/notesSlides\/(notesSlide\d+\.xml)/);
      const note = link && files.find(f => f.name === 'ppt/notesSlides/' + link[1]);
      if (note) { const t = M.paras(await M.part(buf, note), 'a').filter(x => !/^\d+$/.test(x.trim())); if (t.length) out.push('[Нотатки]', ...t); }
    }
    return out.join('\n');
  },
  html: async u => new DOMParser().parseFromString(await (await fetch(u, { credentials: 'same-origin' })).text(), 'text/html'),
  async course(id) {
    const d = await M.html('/course/view.php?id=' + id);
    const secs = [...new Set([...d.querySelectorAll('a[href*="course/section.php?id="]')].map(a => a.href.split('#')[0]))];
    const rows = [d.title];
    for (const s of [d, ...await Promise.all(secs.map(M.html))])
      for (const a of s.querySelectorAll('li.activity')) {
        const l = a.querySelector('a[href*="/mod/"]'), t = (a.querySelector('.activityname, .instancename') || a).textContent.replace(/\s+/g, ' ').trim();
        rows.push((l ? l.getAttribute('href').replace(/^https?:\/\/[^/]+/, '') : 'текст') + ' | ' + t.slice(0, 160));
      }
    return [...new Set(rows)].join('\n');
  },
  async text(id, from = 0) {
    const r = await fetch('/mod/resource/view.php?id=' + id, { credentials: 'same-origin' });
    let url = r.url, buf;
    if (/html/.test(r.headers.get('content-type') || '')) {
      const d = new DOMParser().parseFromString(await r.text(), 'text/html');
      const a = d.querySelector('a[href*="pluginfile.php"],object[data*="pluginfile"],iframe[src*="pluginfile"]');
      if (!a) return 'На сторінці немає файла';
      url = a.href || a.data || a.src;
      buf = await (await fetch(url, { credentials: 'same-origin' })).arrayBuffer();
    } else buf = await r.arrayBuffer();
    const name = decodeURIComponent(url.split('/').pop().split('?')[0]);
    const t = await M.office(buf);
    if (t === null || !M.list(buf).length) return `${name}: це не .docx і не .pptx. Відкрий файл у браузері або попроси прикріпити його до чату.`;
    const end = Math.min(t.length, from + M.size);
    return `${name} | символи ${from}-${end} із ${t.length}${end < t.length ? ` | ДАЛІ: await M.text(${id}, ${end})` : ' | КІНЕЦЬ'}\n` + t.slice(from, end);
  },
};
