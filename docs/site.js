{
  const root = document.documentElement;
  const still = matchMedia('(prefers-reduced-motion: reduce)').matches;

  // Theme: dark by default, the visitor's choice is remembered.
  const themeBtn = document.getElementById('theme');
  const label = () => {
    themeBtn.title = root.dataset.theme === 'light' ? 'Koyu moda geç' : 'Açık moda geç';
    themeBtn.setAttribute('aria-label', themeBtn.title);
  };
  themeBtn.addEventListener('click', () => {
    root.dataset.theme = root.dataset.theme === 'light' ? 'dark' : 'light';
    try { localStorage.setItem('ab-theme', root.dataset.theme); } catch (e) {}
    label();
  });
  label();

  // Live demo: the button formats the list and takes it back.
  const xl = document.getElementById('xl');
  const button = document.getElementById('format');
  let touched = false;
  const format = on => {
    xl.classList.toggle('done', on);
    button.textContent = on ? 'Geri al' : 'Tabloyu Biçimle';
  };
  button.addEventListener('click', () => { touched = true; format(!xl.classList.contains('done')); });
  const swatches = [...document.querySelectorAll('.sw')];
  swatches.forEach(s => s.addEventListener('click', () => {
    touched = true;
    swatches.forEach(x => x.setAttribute('aria-pressed', x === s));
    xl.style.setProperty('--h', s.dataset.c);
    format(true);
  }));
  document.querySelectorAll('.chk input').forEach(box => {
    const set = () => xl.classList.toggle(box.dataset.k, box.checked);
    box.addEventListener('change', () => { touched = true; set(); format(true); });
    set(); // the browser may bring back an earlier choice
  });
  // Shows itself once when nobody touches it.
  if (still) format(true); else setTimeout(() => { if (!touched) format(true); }, 1800);

  // Typing: the column follows the text.
  const ty = document.getElementById('ty');
  const cells = [...ty.querySelectorAll('.cell')];
  const caption = document.getElementById('ty-cap');
  const texts = ['Kalem', 'Mekanik oyuncu klavyesi', 'Müşteri teslimattan önce aranacak, fatura şirket adına kesilecek'];
  const captions = ['Kısa metin: sütun olduğu gibi kalır.', 'Uzun metin: sütun genişler.', 'Çok uzun metin: alt satıra kayar, satır yükselir.'];
  const wait = ms => new Promise(done => setTimeout(done, ms));
  const width = i => i === 0 ? 110 : i === 1 ? Math.min(230, ty.clientWidth * 0.62) : Math.min(300, ty.clientWidth * 0.7);
  const enter = i => {
    cells[i].classList.remove('act');
    cells[i].classList.toggle('wrap', i === 2);
    ty.style.setProperty('--w', width(i) + 'px');
    caption.textContent = captions[i];
  };
  async function play() {
    for (;;) {
      cells.forEach(c => { c.textContent = ''; c.classList.remove('wrap', 'act'); });
      ty.style.setProperty('--w', '110px');
      caption.textContent = '';
      await wait(700);
      for (let i = 0; i < texts.length; i++) {
        cells[i].classList.add('act');
        for (let n = 1; n <= texts[i].length; n++) { cells[i].textContent = texts[i].slice(0, n); await wait(34); }
        await wait(350);
        enter(i);
        await wait(1900);
      }
      await wait(2600);
    }
  }
  if (still) { texts.forEach((t, i) => { cells[i].textContent = t; enter(i); }); caption.textContent = ''; }
  else new IntersectionObserver((seen, watcher) => { if (seen[0].isIntersecting) { watcher.disconnect(); play(); } }).observe(ty);

  // FAQ laid out as a sheet: the chosen row opens and its answer shows in the formula bar.
  const fqRows = [...document.querySelectorAll('.fq-row')];
  const fqRef = document.getElementById('fq-ref');
  const fqVal = document.getElementById('fq-val');
  function pickFaq(i, focus) {
    fqRows.forEach((r, j) => { r.classList.toggle('on', j === i); r.setAttribute('aria-expanded', j === i); });
    fqRef.textContent = 'B' + (i + 2);
    fqVal.textContent = fqRows[i].querySelector('.fq-a').textContent;
    if (focus) fqRows[i].focus();
  }
  fqRows.forEach((row, i) => {
    row.addEventListener('click', () => pickFaq(i));
    row.addEventListener('keydown', e => {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); pickFaq(i); }
      else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        pickFaq(Math.max(0, Math.min(fqRows.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1))), true);
      }
    });
  });
  pickFaq(0);
}

// Seasonal snow, 20 December to 10 January by the visitor's own date.
// ?snow=1 shows it on any date, ?snow=0 hides it. Off for visitors who ask for reduced motion.
{
  const q = new URLSearchParams(location.search).get('snow');
  const now = new Date(), m = now.getMonth() + 1, d = now.getDate();
  const season = (m === 12 && d >= 20) || (m === 1 && d <= 10);
  if ((q === '1' || (q !== '0' && season)) && !matchMedia('(prefers-reduced-motion: reduce)').matches) {
    const cv = document.createElement('canvas');
    cv.setAttribute('aria-hidden', 'true');
    cv.style.cssText = 'position:fixed;inset:0;width:100%;height:100%;pointer-events:none;z-index:40';
    document.body.append(cv);
    const cx = cv.getContext('2d');
    let W = 0, H = 0, flakes = [], t = 0;
    const flake = above => ({
      x: Math.random() * W, y: above ? -10 : Math.random() * H,
      r: 0.8 + Math.random() * 2.2, v: 0.35 + Math.random() * 0.9, ph: Math.random() * 6.3, sw: 0.3 + Math.random() * 0.7
    });
    function resize() {
      const dpr = Math.min(2, devicePixelRatio || 1);
      W = innerWidth; H = innerHeight;
      cv.width = W * dpr; cv.height = H * dpr;
      cx.setTransform(dpr, 0, 0, dpr, 0, 0);
      const want = Math.round(Math.min(150, W / 9));
      while (flakes.length < want) flakes.push(flake(false));
      flakes.length = want;
    }
    function frame() {
      requestAnimationFrame(frame);
      t++;
      const wind = Math.sin(t / 400) * 0.4;
      cx.clearRect(0, 0, W, H);
      cx.fillStyle = document.documentElement.dataset.theme === 'light' ? '#b9cadc' : 'rgba(255,255,255,.85)';
      cx.beginPath();
      for (const f of flakes) {
        f.y += f.v;
        f.x += wind + Math.sin(t / 60 + f.ph) * f.sw * 0.5;
        if (f.x < -5) f.x = W + 5; else if (f.x > W + 5) f.x = -5;
        if (f.y > H + 10) Object.assign(f, flake(true));
        cx.moveTo(f.x + f.r, f.y);
        cx.arc(f.x, f.y, f.r, 0, 6.2832);
      }
      cx.fill();
    }
    addEventListener('resize', resize);
    resize();
    requestAnimationFrame(frame);
  }
}
