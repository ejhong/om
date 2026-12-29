// The header of every page on the site. Edit it here and it changes everywhere.
// A page shows it with one line, where the header goes:
//   <script src="https://theomproject.org/header.js"></script>
// and with data-dark after the address on a page that opens dark.
(() => {
  const title = 'The OM Project';
  const links = { Essay: 'essay/', Player: 'om_prj.html', Art: 'art/', Codex: 'codex/', Paper: 'om_paper.html' };
  const quote = '“OM is this imperishable Word, OM is the Universe, and this is the exposition of OM. The past, the present and the future, all that was, all that is, all that will be, is OM. Likewise all else that may exist beyond the bounds of Time, that too is OM.”';
  const source = 'Mandukya Upanishad, translated by Sri Aurobindo';
  const hash = '0596850c00583efb79a01bb654dde987715f4ffdbfb83d5aa4f69e1f64112e4f';  // sha256
  const tx = 'fcf7aea57120849b99e3f2b272e6696620ed3f39877f8e2c9acf827237d8fe33';    // the Bitcoin transaction that records it

  const css = `
:host{all:initial;display:block;flex:none;--bar:#e0dbd4;--ink:#3a3632;--link:#6b5d4d;--fine:#6b5d4d}
:host([dark]){--bar:#151311;--ink:#f1e8da;--link:#b8ab97;--fine:#a09380}
header{padding:12px 24px 13px;background:var(--bar);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif}
div{display:flex;flex-wrap:wrap;justify-content:space-between;gap:0 16px}
.a{align-items:baseline;flex-wrap:nowrap}
a{color:var(--link);text-decoration:none}
a:hover{color:var(--ink);text-decoration:underline;text-underline-offset:3px}
a:focus-visible{outline:2px solid var(--link);outline-offset:3px;border-radius:2px}
.t,.t:hover{color:inherit;font-size:20px;font-weight:700;letter-spacing:.5px;text-decoration:none}
nav{display:flex;gap:18px;font-size:14px;white-space:nowrap}
[aria-current]{color:var(--ink);font-weight:600}
p{flex:1 1 320px;max-width:700px;margin:4px 0 0;color:var(--fine);font:italic 10px/1.5 Georgia,'Times New Roman',serif}
span{font-style:normal;font-size:9px;white-space:nowrap}
.h{margin:4px 0 0 auto;color:var(--fine);font:10px/1.5 'SF Mono',Monaco,Inconsolata,'Fira Code',Menlo,Consolas,monospace}
@media (max-width:600px){
header{padding:8px 16px 9px}
.a{gap:0 8px}
.t,.t:hover{font-size:min(15px,4.1vw);white-space:nowrap}
nav{gap:min(13px,2.5vw);font-size:min(13px,3.6vw)}
.h{font-size:min(8px,2.1vw)}
}
@media (max-width:340px){.a{flex-wrap:wrap}}
@media print{:host{display:none}}`;

  const me = document.currentScript, root = new URL('.', me.src).href, bare = s => s.replace(/(index)?\.html$/, '');
  const here = bare(location.pathname), on = p => p.endsWith('/') ? here.includes('/' + p) : here.endsWith('/' + bare(p));
  const h = document.createElement('site-header');
  h.toggleAttribute('dark', 'dark' in me.dataset);
  h.attachShadow({ mode: 'open' }).innerHTML = `<style>${css}</style><header>
<div class="a"><a class="t" href="${root}">${title}</a><nav aria-label="Site">${Object.entries(links).map(([n, p]) => `<a href="${root}${p}"${on(p) ? ' aria-current="true"' : ''}>${n}</a>`).join('')}</nav></div>
<div><p>${quote} <span>— ${source}</span></p><a class="h" href="https://blockstream.info/tx/${tx}?expand">sha256:${hash}</a></div>
</header>`;
  me.replaceWith(h);
})();
