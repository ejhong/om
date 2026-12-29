// The header of every page on the site. Edit it here and it changes everywhere.
// A page shows it with one line, where the header goes:
//   <script src="https://theomproject.org/header.js"></script>
(() => {
  const title = 'The OM Project';
  const links = { Essay: 'essay/', Player: 'om_prj.html', Codex: 'codex/', Paper: 'om_paper.html' };
  const quote = '“Om is this imperishable word. Om is the universe, and this is the exposition of Om. The past, the present, and the future—all that was, all that is, all that will be—is Om. And whatever lies beyond in eternity, that too is Om.”';
  const source = 'Mandukya Upanishad';
  const hash = '0596850c00583efb79a01bb654dde987715f4ffdbfb83d5aa4f69e1f64112e4f';  // sha256
  const tx = 'fcf7aea57120849b99e3f2b272e6696620ed3f39877f8e2c9acf827237d8fe33';    // the Bitcoin transaction that records it

  const css = `
:host{all:initial;display:block;flex:none}
header{padding:12px 24px 13px;background:#e0dbd4;color:#3a3632;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif}
div{display:flex;flex-wrap:wrap;justify-content:space-between;gap:0 16px}
.a{align-items:baseline;flex-wrap:nowrap}
a{color:#6b5d4d;text-decoration:none}
a:hover{color:#3a3632;text-decoration:underline;text-underline-offset:3px}
a:focus-visible{outline:2px solid #6b5d4d;outline-offset:3px;border-radius:2px}
.t,.t:hover{color:inherit;font-size:20px;font-weight:700;letter-spacing:.5px;text-decoration:none}
nav{display:flex;gap:18px;font-size:14px;white-space:nowrap}
[aria-current]{color:#3a3632;font-weight:600}
p{flex:1 1 320px;max-width:600px;margin:4px 0 0;color:#6b5d4d;font:italic 10px/1.5 Georgia,'Times New Roman',serif}
span{font-style:normal;font-size:9px;white-space:nowrap}
.h{margin:4px 0 0 auto;font:10px/1.5 'SF Mono',Monaco,Inconsolata,'Fira Code',Menlo,Consolas,monospace}
@media (max-width:600px){
header{padding:8px 16px 9px}
.t,.t:hover{font-size:15px}
nav{gap:14px;font-size:13px}
.h{font-size:min(8px,2.1vw)}
}
@media print{:host{display:none}}`;

  const me = document.currentScript, root = new URL('.', me.src).href, bare = s => s.replace(/(index)?\.html$/, '');
  const here = bare(location.pathname), on = p => p.endsWith('/') ? here.includes('/' + p) : here.endsWith('/' + bare(p));
  const h = document.createElement('site-header');
  h.attachShadow({ mode: 'open' }).innerHTML = `<style>${css}</style><header>
<div class="a"><a class="t" href="${root}">${title}</a><nav aria-label="Site">${Object.entries(links).map(([n, p]) => `<a href="${root}${p}"${on(p) ? ' aria-current="true"' : ''}>${n}</a>`).join('')}</nav></div>
<div><p>${quote} <span>— ${source}</span></p><a class="h" href="https://blockstream.info/tx/${tx}?expand">sha256:${hash}</a></div>
</header>`;
  me.replaceWith(h);
})();
