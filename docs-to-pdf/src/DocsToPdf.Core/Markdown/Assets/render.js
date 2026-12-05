// 印刷の前に、コードの色分け・数式・図を描き、画像とフォントの読み込みを待つ。
// アプリは window.__docsToPdfReady が終わるのを待ってから PDF にする。
// 1 つが失敗しても残りは描く（描けなかったところは元の文字のまま残る）。
window.__docsToPdfReady = (async () => {
  if (window.hljs) {
    for (const el of document.querySelectorAll('pre > code[class*="language-"]')) {
      const language = [...el.classList].find(c => c.startsWith('language-'))?.slice('language-'.length);
      if (!language || !hljs.getLanguage(language)) continue; // 知らない言語は色を付けずに残す
      try { hljs.highlightElement(el); } catch { /* 元の文字のまま */ }
    }
  }

  if (window.katex) {
    for (const el of document.querySelectorAll('.math')) {
      const display = el.tagName === 'DIV';
      const tex = el.textContent.trim().replace(/^\\[([]/, '').replace(/\\[)\]]$/, '').trim();
      try { katex.render(tex, el, { displayMode: display, throwOnError: false }); } catch { /* 元の文字のまま */ }
    }
  }

  if (window.mermaid) {
    mermaid.initialize({ startOnLoad: false, securityLevel: 'strict', theme: 'default', fontFamily: '"Segoe UI", "Yu Gothic UI", sans-serif' });
    try { await mermaid.run({ querySelector: 'pre.mermaid', suppressErrors: true }); } catch { /* 描けない図は元の文字のまま */ }
  }

  // 折りたたみ（<details>）は開いて印刷する
  for (const el of document.querySelectorAll('details')) el.open = true;

  await Promise.all([...document.images].map(img => img.complete ? null
    : new Promise(resolve => { img.addEventListener('load', resolve); img.addEventListener('error', resolve); })));
  await document.fonts.ready;
  return true;
})();
