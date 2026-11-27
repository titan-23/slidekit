/* 計測用の複製の head で、資料のスクリプトより先に実行する。 */
(() => {
  "use strict";
  const stacks = /*FONT_STACKS*/{};
  const assets = [], errors = [];
  const target = node => ({
    section: node?.closest?.("section.sk-section")?.id || null,
    element: node?.closest?.("[id]")?.id || null
  });
  addEventListener("error", event => {
    if (event.target instanceof Element) {
      assets.push({...target(event.target), url: event.target.currentSrc || event.target.src || event.target.href, tag: event.target.localName});
    } else {
      errors.push({...target(document.currentScript), message: event.message, file: event.filename?.split("/").pop(), line: event.lineno});
    }
  }, true);
  addEventListener("unhandledrejection", event => errors.push({message: String(event.reason)}));
  let seed = 1;
  Math.random = () => ((seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0) / 4294967296);
  const OriginalDate = Date;
  const fixed = Date.UTC(2000, 0, 1);
  globalThis.Date = new Proxy(OriginalDate, {
    apply: () => new OriginalDate(fixed).toString(),
    construct: (ctor, args) => new ctor(...(args.length ? args : [fixed])),
    get: (ctor, key) => key === "now" ? () => fixed : ctor[key]
  });

  const box = rect => ({x: rect.left + scrollX, y: rect.top + scrollY, w: rect.width, h: rect.height});
  const generics = new Set("serif sans-serif monospace cursive fantasy system-ui math emoji fangsong ui-serif ui-sans-serif ui-monospace ui-rounded".split(" "));
  // local() は書体の完全な名前で探すので、ファミリー名だけでは見つからない書体がある（Yu Gothic UI の完全な名前は
  // Yu Gothic UI Regular）。見つからないときは、候補を指定した文字列の幅が総称フォントだけの幅と違うかで判定する。
  const probe = document.createElement("canvas").getContext("2d");
  const probeWidth = family => {
    probe.font = "72px " + family;
    return probe.measureText("mmmmmmmmmmlli 永あいう漢字ABC123").width;
  };
  async function hasFont(name) {
    for (const face of [name, name + " Regular"]) {
      try {
        await new FontFace("sk-probe", "local(" + JSON.stringify(face) + ")").load();
        return true;
      } catch { /* この名前の書体はない。 */ }
    }
    return ["serif", "sans-serif", "monospace"].some(base => probeWidth(JSON.stringify(name) + "," + base) !== probeWidth(base));
  }
  async function availableFonts() {
    const fonts = {};
    for (const [role, names] of Object.entries(stacks)) {
      const available = [];
      for (const name of names) {
        if (generics.has(name.toLowerCase())) continue;
        if (await hasFont(name)) available.push(name);
      }
      fonts[role] = {candidates:names, available, generic:names.find(name => generics.has(name.toLowerCase())) || null};
    }
    return fonts;
  }

  function collect(fonts) {
    const sections = [], elements = [], texts = [], unchecked = [], paragraphs = [];
    const owners = new Map(), formulas = new Map(), paragraphMap = new Map(), geometry = new WeakMap();
    const root = document.documentElement;
    const palette = document.createElement("canvas");
    palette.width = palette.height = 1;
    const brush = palette.getContext("2d", {willReadFrequently: true});
    const colors = new Map();
    function textColor(node, style, opacity) {
      const svg = node instanceof SVGElement;
      const paint = svg ? style.fill : style.color;
      if (!CSS.supports("color", paint)) return null;
      if (!colors.has(paint)) {
        brush.clearRect(0, 0, 1, 1);
        brush.fillStyle = paint;
        brush.fillRect(0, 0, 1, 1);
        colors.set(paint, brush.getImageData(0, 0, 1, 1).data);
      }
      const [r, g, b, alpha] = colors.get(paint);
      return `rgba(${r}, ${g}, ${b}, ${(alpha / 255 * opacity * (svg ? Number(style.fillOpacity) : 1)).toFixed(5)})`;
    }
    const documentHeight = root.scrollHeight > innerHeight ? root.scrollHeight : Math.ceil(root.getBoundingClientRect().height);
    function metrics(node) {
      if (geometry.has(node)) return geometry.get(node);
      const parent = node.parentElement ? metrics(node.parentElement) : {clips:[], scroll:false, sy:1, opacity:1};
      const style = getComputedStyle(node), rect = box(node.getBoundingClientRect());
      let sy = parent.sy * (parseFloat(style.zoom) || 1);
      if (node instanceof SVGGraphicsElement) {
        const matrix = node.getScreenCTM();
        if (matrix) sy = Math.hypot(matrix.c, matrix.d);
      } else {
        if (style.scale && style.scale !== "none") {
          const axes = style.scale.split(/\s+/).map(Number);
          sy *= Math.abs(axes[1] ?? axes[0]);
        }
        if (style.transform !== "none") {
          const matrix = new DOMMatrixReadOnly(style.transform);
          sy *= Math.hypot(matrix.c, matrix.d);
        }
      }
      const clips = [...parent.clips];
      const svg = node.localName === "svg";
      const x = svg || ["hidden","clip"].includes(style.overflowX);
      const y = svg || ["hidden","clip"].includes(style.overflowY);
      if (x || y) clips.push({rect,x,y,element:target(node).element});
      const value = {rect,style,sy,clips,opacity:parent.opacity * Number(style.opacity),scroll:parent.scroll || ["auto","scroll"].includes(style.overflowX)};
      geometry.set(node,value);
      return value;
    }
    function paragraphPart(node, row) {
      const p = node.closest("p");
      if (!p) return;
      if (!paragraphMap.has(p)) paragraphMap.set(p,{...target(p),lines:[]});
      const lines = paragraphMap.get(p).lines, last = lines.at(-1);
      if (row === null) {
        if (last) last.explicit = true;
      } else if (last && !last.explicit && Math.abs(last.y-row.rect.y) < Math.max(2,row.rect.h*0.3)) {
        last.text += row.text;
        last.right = Math.max(last.right,row.rect.x+row.rect.w);
      } else {
        lines.push({text:row.text,x:row.rect.x,right:row.rect.x+row.rect.w,y:row.rect.y});
      }
    }
    function readText(node) {
      const owner = node.parentElement;
      if (!node.data.trim() || owner.closest("script,style,template,title,desc")) return;
      const {style,sy,clips,opacity,scroll} = metrics(owner);
      if (style.visibility !== "visible" || style.display === "none") return;
      const range = new Range(), lines = [];
      let offset = 0;
      for (const ch of node.data) {
        range.setStart(node,offset);
        offset += ch.length;
        range.setEnd(node,offset);
        const r = box(range.getBoundingClientRect());
        if (!r.h || !r.w) continue;
        let last = lines.at(-1);
        if (last && Math.abs(last.rect.y-r.y) < 1) {
          const left = Math.min(last.rect.x,r.x);
          last.rect.w = Math.max(last.rect.x+last.rect.w,r.x+r.w)-left;
          last.rect.x = left;
          last.rect.h = Math.max(last.rect.h,r.h);
          last.text += ch;
        } else {
          lines.push({text:ch, rect:r});
        }
      }
      if (!lines.length) return;
      if (!owners.has(owner)) owners.set(owner, owners.size);
      // 数式の添字は、本文の文字サイズから規則で縮小される。最小の文字サイズの検査の対象にしない。
      // 同じ数式の中の文字（上下の添字など）の位置は書体が定める。文字の重なりの検査の対象にしない。
      const math = owner.closest("math");
      if (math && !formulas.has(math)) formulas.set(math, formulas.size);
      const formula = math ? formulas.get(math) : null;
      const script = Boolean(math) && Number(style.mathDepth) > 0;
      texts.push({...target(owner),owner:owners.get(owner),size:parseFloat(style.fontSize)*sy,script,formula,
        scroll, weight:parseInt(style.fontWeight),color:textColor(owner,style,opacity),clips,lines});
      for (const line of lines) paragraphPart(owner,line);
    }
    for (const section of document.querySelectorAll("main > section.sk-section")) {
      // ページの高さは固定である。内容の下端が、枠の内側の余白より上に収まっているかを調べる。
      // 絶対配置などで子の外に出た内容は、scrollHeight が clientHeight を超えることで分かる。内容の高さを選んだページは対象外。
      const frame = getComputedStyle(section), outer = section.getBoundingClientRect();
      let contentBottom = outer.top;
      for (const child of section.children) contentBottom = Math.max(contentBottom, child.getBoundingClientRect().bottom);
      sections.push({id:section.id,rect:metrics(section).rect,free:section.dataset.skHeight === "content",
        client_height:section.clientHeight,scroll_height:section.scrollHeight,
        inner_bottom:outer.bottom + scrollY - parseFloat(frame.borderBottomWidth) - parseFloat(frame.paddingBottom),
        content_bottom:contentBottom + scrollY});
      const walker = document.createTreeWalker(section, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
      let node = section;
      do {
        if (node.nodeType === Node.TEXT_NODE) { readText(node); continue; }
        const {rect,style} = metrics(node);
        if (!rect.w && !rect.h || style.visibility !== "visible") continue;
        elements.push({...target(node),id:node.id || null,tag:node.localName,rect,scroll:node !== section && metrics(node.parentElement).scroll});
        if (node.localName === "br") paragraphPart(node,null);
        if (["img","canvas","video","iframe"].includes(node.localName)) unchecked.push({...target(node),tag:node.localName,rect});
      } while ((node=walker.nextNode()));
    }
    for (const value of paragraphMap.values()) paragraphs.push(value);
    for (const script of document.scripts) {
      if (script === document.head.firstElementChild || script.hasAttribute("data-sk-capture") || script.getAttribute("src") === "assets/slidekit.js") continue;
      if (script.type && !["text/javascript","application/javascript","module"].includes(script.type)) continue;
      const id = target(script);
      for (const section of sections) if (!id.section || id.section === section.id) unchecked.push({section:section.id,element:id.element || section.id,tag:"script"});
    }
    for (const img of document.images) if (!img.complete || !img.naturalWidth) assets.push({...target(img),tag:"img",url:img.getAttribute("src")});
    for (const font of document.fonts) if (font.status === "error") assets.push({tag:"font",url:font.family});
    const external = performance.getEntriesByType("resource").filter(e => /^(https?|wss?):/i.test(e.name)).map(e => ({url:e.name,initiator:e.initiatorType}));
    return {page:{width:innerWidth,height:innerHeight,document_height:documentHeight,body:box(document.body.getBoundingClientRect()),user_agent:navigator.userAgent},
      sections,elements,texts,paragraphs,fonts,assets,external,errors,unchecked};
  }

  addEventListener("load", async () => {
    await document.fonts.ready;
    const fonts = await availableFonts();
    // 読み込み直後のタスク、Promise の失敗、遅延した資源の読み込みも観測する。
    setTimeout(() => {
      const result = document.createElement("script");
      result.type="application/json";
      result.id="slidekit-measurement";
      result.textContent=JSON.stringify(collect(fonts)).replace(/</g,"\\u003c");
      document.body.append(result);
    }, 500);
  });
})();
