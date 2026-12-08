/* เติมสินค้าลงเทมเพลต Batch Upload ของ TikTok Shop (ไฟล์ .xlsx ที่ดาวน์โหลดจาก Seller Center)
   - อ่านคอลัมน์จากแถวที่ 1 (คีย์ระบบ เช่น product_name, price) จึงใช้ได้กับเทมเพลตทุกหมวด
   - เขียนข้อมูลเริ่มแถวที่ 7 (แถว 6 เป็นตัวอย่างของ TikTok) โดยไม่แตะชีตซ่อน/ดร็อปดาวน์/การตั้งค่า
   ต้องมี JSZip */
const TTX = (() => {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const colName = n => { let s = ''; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
  const colIdx = ref => { const L = ref.replace(/\d+/g, ''); let n = 0; for (const ch of L) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  const parse = s => new DOMParser().parseFromString(s, 'application/xml');
  const ser = d => new XMLSerializer().serializeToString(d);

  async function open(buf) {
    const z = await JSZip.loadAsync(buf);
    const wb = parse(await z.file('xl/workbook.xml').async('string'));
    const rels = parse(await z.file('xl/_rels/workbook.xml.rels').async('string'));
    const relMap = {};
    [...rels.getElementsByTagName('Relationship')].forEach(r => relMap[r.getAttribute('Id')] = r.getAttribute('Target'));
    const sheets = {};
    [...wb.getElementsByTagName('sheet')].forEach(s => {
      const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      let t = relMap[rid] || ''; t = t.replace(/^\/?xl\//, '').replace(/^\//, '');
      sheets[s.getAttribute('name')] = 'xl/' + t;
    });
    let ss = [];
    const sf = z.file('xl/sharedStrings.xml');
    if (sf) ss = [...parse(await sf.async('string')).getElementsByTagName('si')].map(si => [...si.getElementsByTagName('t')].map(t => t.textContent).join(''));
    return { z, sheets, ss };
  }
  const cellText = (c, ss) => {
    const t = c.getAttribute('t');
    if (t === 's') return ss[+((c.getElementsByTagName('v')[0] || {}).textContent)] || '';
    if (t === 'inlineStr') return [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
    return (c.getElementsByTagName('v')[0] || {}).textContent || '';
  };
  async function readCol(T, name, col) {
    const p = T.sheets[name]; if (!p || !T.z.file(p)) return [];
    const d = parse(await T.z.file(p).async('string'));
    return [...d.getElementsByTagName('c')].filter(c => colIdx(c.getAttribute('r')) === (col || 0)).map(c => cellText(c, T.ss)).filter(Boolean);
  }

  /* ---------- จับคู่หมวด ---------- */
  const big = s => { s = String(s || '').replace(/\s+/g, ''); const a = new Set(); for (let i = 0; i < s.length - 1; i++) a.add(s.slice(i, i + 2)); return a; };
  const dice = (a, b) => { if (!a.size || !b.size) return 0; let n = 0; a.forEach(x => b.has(x) && n++); return 2 * n / (a.size + b.size); };
  function matchCat(p, cats) {
    const want = String(p.cat_tiktok || p.category || '');
    if (cats.includes(want)) return want;
    const segs = want.split(/[>/]/).map(s => s.trim()).filter(Boolean);
    const leafP = big(segs[segs.length - 1] || want), allP = big(want), title = String(p.title_tiktok || p.name || '');
    let best = '', bs = 0;
    cats.forEach(c => {
      const cs = c.split('/'), leaf = cs[cs.length - 1];
      let s = Math.max(dice(leafP, big(leaf)), 0.8 * dice(allP, big(c)));
      if (leaf.length > 1 && title.includes(leaf)) s += 0.3;
      if (s > bs) { bs = s; best = c; }
    });
    return bs >= 0.5 ? best : '';
  }

  /* ---------- แปลงสินค้า -> แถว ---------- */
  const IMG = id => id ? 'https://lh3.googleusercontent.com/d/' + id + '=s1200' : '';
  function images(p) {
    let ord = String(p.img_order || '').split(',').map(s => s.trim()).filter(Boolean);
    if (!ord.length) ord = [p.img_frame, p.img_white, p.img_banner, p.img_scene].concat(p.extraArr || [], p.photosArr || []).filter(Boolean);
    return [...new Set(ord)].slice(0, 9).map(IMG);
  }
  const dims = p => { const m = String(p.size || '').match(/[\d.]+/g) || []; return [m[0] || '', m[1] || '', m[2] || '']; };
  function rowsFor(p, ctx) {
    const im = images(p), [l, w, h] = dims(p);
    const brand = ctx.brands.includes(p.brand) ? p.brand : (ctx.brands.includes('ไม่มีแบรนด์') ? 'ไม่มีแบรนด์' : '');
    const cat = matchCat(p, ctx.cats);
    const g = Math.round(Number(String(p.weight || '').replace(/[^\d.]/g, '')) || 0);
    const base = {
      category: cat, brand, product_name: String(p.title_tiktok || p.name || '').slice(0, 255),
      product_description: p.desc_tiktok || p.desc_shopee || '',
      main_image: im[0] || '', parcel_weight: g || '', parcel_length: l, parcel_width: w, parcel_height: h,
      price: p.price || '', quantity: p.qty || 1, seller_sku: p.sku || p.id
    };
    for (let i = 2; i <= 9; i++) base['image_' + i] = im[i - 1] || '';
    const warn = [];
    if (!cat) warn.push('ไม่มีหมวดที่ตรงในเทมเพลตนี้ (' + (p.cat_tiktok || p.category || '-') + ')');
    if (!g) warn.push('ไม่มีน้ำหนักพัสดุ');
    if (!base.price) warn.push('ไม่มีราคา');
    if (!im.length) warn.push('ไม่มีรูป');
    const vs = p.variantsArr || [];
    const rows = vs.length ? vs.map(v => Object.assign({}, base, {
      property_name_1: p.variation_name || 'ตัวเลือก', property_value_1: v.name, property_1_image: IMG(v.photo),
      price: v.price || base.price, quantity: v.qty || 1, seller_sku: v.sku || base.seller_sku
    })) : [base];
    return { rows, warn };
  }

  /* ---------- เขียนลงชีต ---------- */
  function setCell(doc, rowEl, ref, val) {
    let c = [...rowEl.getElementsByTagName('c')].find(x => x.getAttribute('r') === ref);
    if (!c) {
      c = doc.createElementNS(NS, 'c'); c.setAttribute('r', ref);
      const after = [...rowEl.getElementsByTagName('c')].find(x => colIdx(x.getAttribute('r')) > colIdx(ref));
      rowEl.insertBefore(c, after || null);
    }
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    if (val === '' || val == null) return;
    if (typeof val === 'number' || (/^\d+(\.\d+)?$/.test(String(val)) && String(val).length < 12)) {
      const v = doc.createElementNS(NS, 'v'); v.textContent = String(val); c.appendChild(v);
    } else {
      c.setAttribute('t', 'inlineStr');
      const is = doc.createElementNS(NS, 'is'), t = doc.createElementNS(NS, 't');
      t.setAttribute('xml:space', 'preserve'); t.textContent = String(val).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
      is.appendChild(t); c.appendChild(is);
    }
  }

  async function fill(buf, products) {
    const T = await open(buf);
    const sp = T.sheets['Template'] || Object.values(T.sheets)[0];
    const doc = parse(await T.z.file(sp).async('string'));
    const sd = doc.getElementsByTagName('sheetData')[0];
    const rowsEl = {}; [...sd.getElementsByTagName('row')].forEach(r => rowsEl[+r.getAttribute('r')] = r);
    const keys = {}; [...(rowsEl[1] ? rowsEl[1].getElementsByTagName('c') : [])].forEach(c => { const k = cellText(c, T.ss).trim(); if (k) keys[k] = colIdx(c.getAttribute('r')); });
    if (!('product_name' in keys)) throw new Error('ไฟล์นี้ไม่ใช่เทมเพลต Batch Upload ของ TikTok Shop');
    const ctx = { cats: await readCol(T, 'Category', 0), brands: await readCol(T, 'Brand', 0) };
    // ล้างข้อมูลเดิมตั้งแต่แถว 7
    Object.keys(rowsEl).filter(r => r >= 7).forEach(r => [...rowsEl[r].getElementsByTagName('c')].forEach(c => { while (c.firstChild) c.removeChild(c.firstChild); c.removeAttribute('t'); }));
    let rn = 7; const report = [];
    products.forEach(p => {
      const { rows, warn } = rowsFor(p, ctx);
      report.push({ id: p.id, name: p.title_tiktok || p.name, cat: rows[0].category, warn });
      rows.forEach(r => {
        let el = rowsEl[rn];
        if (!el) { el = doc.createElementNS(NS, 'row'); el.setAttribute('r', rn); sd.appendChild(el); rowsEl[rn] = el; }
        Object.keys(keys).forEach(k => { if (k in r) setCell(doc, el, colName(keys[k]) + rn, r[k]); });
        rn++;
      });
    });
    T.z.file(sp, ser(doc));
    const blob = await T.z.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    return { blob, report, rows: rn - 7, cats: ctx.cats };
  }
  return { fill, matchCat };
})();
