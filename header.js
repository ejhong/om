// The header of every page on the site. Edit it here and it changes everywhere.
// Load relative to the project root. The generated Codex also calls this script on the main domain.
(() => {
  const title = 'The OM Project';
  const links = { Essay: 'essay/', Player: 'player.html', Films: 'films/', Codex: 'codex/', Paper: 'om_paper.html', Book: 'book/' };
  const quote = '“OM is this imperishable Word, OM is the Universe, and this is the exposition of OM. The past, the present and the future, all that was, all that is, all that will be, is OM. Likewise all else that may exist beyond the bounds of Time, that too is OM.”';
  const source = 'Mandukya Upanishad, translated by Sri Aurobindo';
  const hash = '0596850c00583efb79a01bb654dde987715f4ffdbfb83d5aa4f69e1f64112e4f';  // sha256
  const tx = 'fcf7aea57120849b99e3f2b272e6696620ed3f39877f8e2c9acf827237d8fe33';    // the Bitcoin transaction that records it

  const script = document.currentScript, root = new URL('.', script.src);
  // Also refresh cached icons on generated Codex pages that share this header.
  for (const icon of document.head.querySelectorAll('link[rel="icon"],link[rel="apple-touch-icon"]')) {
    const url = new URL(icon.href);
    url.searchParams.set('v', 'gold');
    icon.href = url.href;
  }
  const clean = url => url.pathname.replace(/(index)?\.html$/, '').replace(/\/$/, '');
  const here = clean(location);
  const nav = document.createElement('site-header');
  nav.toggleAttribute('dark', script.hasAttribute('data-dark'));
  nav.toggleAttribute('sky', script.hasAttribute('data-sky'));
  const shadow = nav.attachShadow({mode: 'open'});
  const heading = document.createElement('header');
  const anchor = (name, path, cls = '') => {
    const a = document.createElement('a');
    a.href = new URL(path, root);
    a.className = cls;
    a.textContent = name;
    return a;
  };
  shadow.innerHTML = `<style>
    :host{all:initial;display:block;flex:none;isolation:isolate;position:relative;z-index:10;
      --bar:#faf7f0;--ink:#2b241d;--quiet:#644f3e;--accent:#974027;--mark:#996437;--line:#61442133;
      --serif:'Sorts Mill Goudy','Iowan Old Style',Baskerville,Georgia,serif;
      color:var(--ink);background:var(--bar);font:400 18px/1.2 var(--serif);-webkit-font-smoothing:antialiased}
    :host([dark]),:host([sky]){--bar:#070d1d;--ink:#fff2db;--quiet:#d5c7b2;--accent:#efc389;--mark:#efc389;--line:#eec28d35}
    :host([sky]){background:transparent;position:absolute;inset:0 0 auto}
    *{box-sizing:border-box}
    header{height:76px;margin:auto;max-width:1680px;padding:0 clamp(24px,5vw,82px);display:grid;align-items:center;grid-template-columns:1fr auto 1fr;column-gap:18px}
    :host(:not([sky])) header{border-bottom:1px solid var(--line)}
    :host([sky]) header{height:86px}
    button,a{color:inherit;font:inherit;padding:0;background:none;border:0;cursor:pointer;text-decoration:none;touch-action:manipulation}
    button,header a,cite a{display:inline-flex;justify-content:center;align-items:center;min-height:44px}
    :focus-visible{outline:2px solid var(--accent);outline-offset:2px}
    .brand{justify-self:start;white-space:nowrap;gap:12px;line-height:1;letter-spacing:-.035em;font-size:clamp(22px,2vw,28px);padding-top:5px}
    .brand svg{width:30px;height:30px;margin:-5px 0 0;color:var(--mark);flex:none}
    nav{display:flex;gap:clamp(23px,3vw,49px)}
    nav a,.direct{position:relative;padding-top:5px;color:var(--quiet);font-size:clamp(17px,1.4vw,20px)}
    nav a:hover,.invocation:hover,.direct:hover{color:var(--accent)}
    a[aria-current]{color:var(--ink)}
    a[aria-current]::after{content:'';position:absolute;right:0;bottom:2px;left:0;height:1px;background:var(--accent)}
    .tools{display:flex;align-items:center;justify-self:end;gap:15px}
    .invocation{color:var(--accent);gap:10px}
    .syllable{font:400 23px/1 'Kohinoor Devanagari','Devanagari Sangam MN','Noto Sans Devanagari',serif}
    .invocation span:last-child{font:italic 17px/1.22 var(--serif);padding-top:4px}
    .menu,a.direct{display:none}
    dialog{margin:auto;color:#f7edda;background:radial-gradient(ellipse at 50% -30%,#423228,#171619 63%);border:1px solid #ab865955;
      width:min(92%,620px);padding:clamp(30px,5vw,56px) clamp(20px,6vw,62px) clamp(22px,5vw,48px);
      text-align:center;max-height:89dvh;overflow:auto;--accent:#f1be7a;overscroll-behavior:contain}
    dialog::backdrop{background:#070912c9;backdrop-filter:blur(9px)}
    .dismiss{position:absolute;top:7px;right:9px;font:300 27px/1 system-ui;color:#dfcfb4;width:44px}
    .verse{color:var(--accent);font:400 clamp(20px,3.4vw,28px)/1.6 'Kohinoor Devanagari','Noto Serif Devanagari',serif;margin:12px 0 24px}
    blockquote{font:400 clamp(20px,3.5vw,28px)/1.36 var(--serif);margin:0;text-wrap:pretty}
    cite{display:block;margin-top:16px;font:italic 17px/1.35 var(--serif);color:#d1c0a8}
    dialog a:hover{text-decoration:underline;text-underline-offset:4px}
    .record{display:block;max-width:34ch;margin:26px auto 0;border-top:1px solid #efbf7a45;padding-top:18px;
      color:#d2c3ac;font:clamp(12px,3.3vw,14px)/1.75 ui-monospace,Menlo,monospace;letter-spacing:.025em;
      overflow-wrap:anywhere;text-wrap:balance}
    .record:is(:hover,:focus-visible){color:var(--accent)}
    @media(max-width:990px){.invocation span:last-child{display:none}.invocation{min-width:44px}header{grid-template-columns:1fr auto auto;gap:24px}}
    @media(max-width:745px){
      header,:host([sky]) header{height:65px;padding:0 13px 0 18px;display:flex;justify-content:space-between;gap:6px}
      .brand{gap:9px;font-size:clamp(19px,5.5vw,24px)}
      .brand svg{width:25px;height:25px}
      .tools{gap:2px}
      .menu,a.direct{display:inline-flex;min-width:44px}
      .menu svg{width:22px;height:22px}
      .direct{font-size:17px;margin-right:5px}
      nav{display:none;position:absolute;top:100%;inset-inline:0;background:var(--bar);padding:8px 24px 18px;box-shadow:0 22px 30px #0002;
        max-height:calc(100dvh - 65px);overflow-y:auto;overscroll-behavior:contain}
      nav a{display:flex;justify-content:flex-start;font-size:22px;min-height:56px}
      nav a+a{border-top:1px solid var(--line)}
      nav [aria-current]:after{width:6px;height:6px;left:auto;right:5px;bottom:calc(50% - 3px);transform:rotate(45deg)}
      :host([expanded]) nav{display:block}
      :host([expanded]){background:var(--bar)}
      :host([expanded]) .menu path{d:path('M5 5L19 19M5 19L19 5')}
    }
    @media(max-width:359px){.record{letter-spacing:normal;max-width:32.5ch}.brand svg{display:none}header,:host([sky]) header{padding-inline:12px 7px}.tools{gap:0}.direct{margin-right:0}}
    @media print{:host{display:none}}
  </style>`;
  const brand = anchor(title, './', 'brand');
  brand.insertAdjacentHTML('afterbegin', `<svg viewBox="0 0 30 30" aria-hidden="true"><path fill="none" stroke="currentColor" stroke-width=".95" d="M5.5 5.5h19v19h-19Z M15 1.6 28.4 15 15 28.4 1.6 15Z"/><g fill="currentColor" transform="rotate(-39.5 15 15)"><path fill-rule="evenodd" d="M7.1 15a3.95 3.95 0 0 1 7.9 0a3.95 3.95 0 0 0 7.9 0a7.9 7.9 0 0 1 -15.8 0ZM9.7 15a1.35 1.35 0 1 0 2.7 0a1.35 1.35 0 1 0 -2.7 0Z"/><circle cx="18.95" cy="15" r="1.35"/><circle cx="15" cy="15" r="7.9" fill="none" stroke="currentColor" stroke-width="0.9"/></g></svg>`);
  const list = document.createElement('nav');
  list.id = 'pages';
  list.setAttribute('aria-label', 'The OM Project');
  for (const [name, path] of Object.entries(links)) {
    const a = anchor(name, path), page = clean(new URL(a.href));
    if (here === page || here.startsWith(page + '/')) a.setAttribute('aria-current','page');
    list.append(a);
  }
  const tools = document.createElement('div');
  tools.className = 'tools';
  tools.innerHTML = `<button class="invocation" type="button" aria-label="The invocation from the Mandukya Upanishad" aria-haspopup="dialog"><span class="syllable" lang="sa">ॐ</span><span>Invocation</span></button>
    <button type="button" class="menu" aria-expanded="false" aria-controls="pages" aria-label="Menu"><svg aria-hidden="true" viewBox="0 0 24 24"><path d="M2 8L22 8M2 16L22 16" stroke="currentColor" stroke-width="1.35"/></svg></button>`;
  const direct = list.querySelector('[aria-current]') || list.children[1];
  const shortcut = list.children[direct === list.children[1] ? 0 : 1].cloneNode(true);
  shortcut.className='direct';
  tools.prepend(shortcut);
  const box = document.createElement('dialog');
  box.setAttribute('aria-label','Invocation');
  box.innerHTML = `<button class="dismiss" type="button" aria-label="Close invocation">×</button>
    <div lang="sa" class="verse">ॐ इत्येतदक्षरमिदं सर्वम्</div>
    <blockquote>${quote}</blockquote><cite><a href="${root}codex/mandukya-1-2/">${source}</a></cite>
    <a class="record" href="https://blockstream.info/tx/${tx}?expand" rel="noreferrer" aria-description="Bitcoin transaction">${hash}</a>`;
  heading.append(brand,list,tools);
  shadow.append(heading,box);
  const menu = tools.querySelector('.menu');
  const expand = state => {
    nav.toggleAttribute('expanded',state);
    menu.setAttribute('aria-expanded',String(state));
  };
  menu.onclick = () => {
    expand(!nav.hasAttribute('expanded'));
    if (nav.hasAttribute('expanded')) list.querySelector('a').focus({preventScroll:true});
  };
  list.addEventListener('click', () => expand(false));
  shadow.addEventListener('keydown', e => {
    if (e.key === 'Escape' && nav.hasAttribute('expanded')) { expand(false); menu.focus(); }
  });
  document.addEventListener('pointerdown',e=>{if (e.target !== nav && nav.hasAttribute('expanded')) expand(false)});
  document.addEventListener('focusin',e=>{if (e.target !== nav && nav.hasAttribute('expanded')) expand(false)});
  tools.querySelector('.invocation').onclick = () => { expand(false); box.showModal(); };
  box.querySelector('.dismiss').onclick = () => box.close();
  box.onclick = e => {
    const b = box.getBoundingClientRect();
    if (e.target === box && (e.clientX<b.left || e.clientX>b.right || e.clientY<b.top || e.clientY>b.bottom)) box.close();
  };
  script.replaceWith(nav);
})();
