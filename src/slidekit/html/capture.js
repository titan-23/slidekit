/* 長い資料の確認用画像は、完成物の座標を画面内に移して撮る。 */
{
  const skOffset = Number(new URLSearchParams(location.search).get("sk-offset"));
  if (Number.isSafeInteger(skOffset) && skOffset > 0) {
    document.documentElement.style.translate = `0 -${skOffset}px`;
  }
  // 印刷では 1 ページを用紙 1 枚にする。ページの高さより伸びた表紙とページには、その高さに合わせた用紙を割り当てる。
  addEventListener("load", () => document.fonts.ready.then(() => {
    const root = getComputedStyle(document.documentElement);
    const width = parseFloat(root.getPropertyValue("--sk-sheet-width"));
    const margin = parseFloat(root.getPropertyValue("--sk-sheet-margin"));
    const standard = parseFloat(root.getPropertyValue("--sk-page-height"));
    if (!(width > 0 && margin >= 0 && standard > 0)) return;
    const rules = [];
    document.querySelectorAll('.sk-cover, .sk-section[data-sk-height="content"]').forEach((page, index) => {
      const height = Math.ceil(page.getBoundingClientRect().height);
      if (height <= standard) return;
      // PDF の用紙の上限（14400 pt）を超える高さは指定しない。
      rules.push(`@page sk-sheet-${index}{size:${width}px ${Math.min(height + 2 * margin, 19000)}px;margin:${margin}px;}`);
      page.style.page = `sk-sheet-${index}`;
    });
    if (rules.length) {
      const style = document.createElement("style");
      style.textContent = rules.join("");
      document.head.append(style);
    }
  }));
}
