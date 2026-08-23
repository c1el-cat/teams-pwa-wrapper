const { contextBridge, ipcRenderer } = require('electron');

/*
 * ===== 通知(notification-wrapper)の監視 =====
 *
 * 調査の結果、Teams Webの通知トーストは以下の構造で描画されることが分かった:
 *
 *   [data-tid="slot-measurer"][data-app-name="toasts"]
 *     └─ (Reactがここに子要素を追加)
 *          └─ [data-testid="notification-wrapper"]  ← 個々の通知本体
 *               aria-labelledby="{id}-main-text-... {id}-subtitle-... {id}-toast-title-... ..."
 *
 * main-text     = 通知本文(メッセージ内容)
 * subtitle      = 補足(グループ名など。無い場合はundefined)
 * toast-title   = 送信者名
 *
 * 別ウィンドウ側ではTeams本来の見た目(スタイル込み)をそのまま再現したいため、
 * wrapper配下のDOMを丸ごとcloneNodeし、各要素にgetComputedStyle()の値を
 * inline styleとして焼き込んでから(=外部スタイルシートに依存しない静的HTML化)、
 * outerHTMLを文字列としてメインプロセス経由で別ウィンドウへ転送する。
 * <script>/<iframe>等の危険/不要なタグ、on*イベントハンドラ属性、
 * javascript:スキームのURLはクローン時点で除去するが、転送先の
 * notification-preload.js側でも念のため再度サニタイズをかけている(多層防御)。
 *
 * window.Notification(Web Notification API)のフックも試したが、
 * Teamsは常にこちらのDOMベースの通知UIを描画するため、そちらが本命だった。
 * OS標準通知が別途出ていたのはTeams側が独自に両方出しているため。
 * こちらのDOM監視だけを使い、Notificationのフックは行わない
 * (フックすると本来Teamsが期待する動作を壊す可能性があるため)。
 */

const NOTIFICATION_WRAPPER_SELECTOR = '[data-testid="notification-wrapper"]';

// 通知エリア全体。これをCSSで非表示にすることで、
// Reactの再描画タイミングに関係なく確実に画面に出さないようにする。
const NOTIFICATION_AREA_HIDE_SELECTOR =
  '[data-tid="app-layout-area--in-app-notifications"]';

function injectHideNotificationAreaCss() {
  const style = document.createElement('style');
  style.textContent = `
    ${NOTIFICATION_AREA_HIDE_SELECTOR} {
      visibility: hidden !important;
      pointer-events: none !important;
    }
  `;
  (document.head || document.documentElement).appendChild(style);
}

// aria-labelledbyに列挙されたid群から、末尾の役割名(main-text/subtitle/toast-title)で
// テキストを引き当てる。id自体はチャットのthread idを含み可変なので、
// 接尾辞のパターンマッチで役割を判定する。
// (別ウィンドウ側のログ/フォールバック用にtitleだけは引き続き使う)
function extractTitle(wrapper) {
  const labelledBy = wrapper.getAttribute('aria-labelledby') || '';
  const ids = labelledBy.split(' ').filter(Boolean);

  for (const id of ids) {
    if (!/-toast-title-/.test(id)) continue;
    const el = document.getElementById(id);
    const text = el?.textContent?.trim();
    if (text) return text;
  }
  return '';
}

// ルート要素で無効化/上書きするスタイルプロパティ。
// 元のトーストは画面右上などの絶対配置が前提になっているため、
// position/top/left/right/bottomの「画面上のどこに置くか」はリセットする。
// ただし position は 'static' ではなく 'relative' にする。
// (ホバー時操作バー等、内部の position:absolute な子要素は、この要素を
//  基準点として重ねて表示される設計になっているため、staticにすると
//  基準点を失い、重なるはずの要素が通常のフローに押し出されて
//  二重表示のように見えてしまう)
const ROOT_STYLE_OVERRIDES = {
  position: 'relative',
  top: 'auto',
  left: 'auto',
  right: 'auto',
  bottom: 'auto',
  boxSizing: 'border-box',
  margin: '0'
};

// 危険/不要なタグはクローン対象から除外する
const SKIP_TAGS = new Set(['script', 'iframe', 'object', 'embed', 'link', 'noscript']);

function sanitizeClonedAttributes(el) {
  for (const attr of Array.from(el.attributes)) {
    const name = attr.name.toLowerCase();
    // onClick等のイベントハンドラ属性は一切持ち込まない
    if (name.startsWith('on')) {
      el.removeAttribute(attr.name);
      continue;
    }
    // javascript: スキームのURLは無効化する
    if ((name === 'href' || name === 'src') && /^\s*javascript:/i.test(attr.value)) {
      el.removeAttribute(attr.name);
      continue;
    }
    // blob: URLはここでは削除しない。発行元のページ内でしか有効でないため
    // 別ウィンドウでは読み込めないが、後段の inlineBlobImages() で
    // 実データをBase64(data:)化して埋め込み直すので、それまでは保持する。
    // style属性値にjavascript:が紛れているケースへの念のための防御
    if (name === 'style' && /javascript:/i.test(attr.value)) {
      el.removeAttribute(attr.name);
    }
  }
}

// getComputedStyle(el).cssText はブラウザ実装によって空文字列/不完全な
// 文字列しか返らないことがある(有名な落とし穴)。確実に全プロパティを
// 焼き込むため、CSSStyleDeclarationをインデックスで走査し、
// getPropertyValue()で1つずつ値を取ってsetProperty()で書き込む。
function bakeComputedStyle(computed, targetStyle) {
  for (let i = 0; i < computed.length; i++) {
    const prop = computed[i];
    let value = computed.getPropertyValue(prop);
    const priority = computed.getPropertyPriority(prop);

    // このスクリプト自身が injectHideNotificationAreaCss() で
    // 元の通知エリアに visibility:hidden !important を当てているため、
    // そのままだと複製先の要素にも「非表示」が焼き込まれてしまい、
    // ウィンドウの中身が丸ごと見えなくなる。ここだけは常に上書きする。
    if (prop === 'visibility') {
      value = 'visible';
    }

    try {
      targetStyle.setProperty(prop, value, priority);
    } catch (err) {
      // 一部のプロパティ(ベンダー固有の特殊値など)はsetPropertyが
      // 例外を投げることがあるが、致命的ではないのでスキップする
    }
  }
}

// ::before / ::after は cloneNode では複製されないため、
// content が設定されている要素については computed style を専用の
// data属性セレクタ向けCSSルールとして別途書き出す。
// (ctx.rules に蓄積し、最終的に<style>タグとして出力HTMLの先頭に埋め込む)
function capturePseudoElements(sourceEl, clone, ctx) {
  for (const pseudo of ['::before', '::after']) {
    const style = window.getComputedStyle(sourceEl, pseudo);
    const content = style.content;
    if (!content || content === 'none' || content === 'normal') continue;

    const marker = `data-pseudo-${ctx.counter++}`;
    clone.setAttribute(marker, '');

    // ここも同様にcssTextへ頼らず、プロパティを1つずつ組み立てる
    // (visibilityは元通知を隠すためのvisibility:hidden!importantを
    //  引き継いでしまわないよう常にvisibleに上書きする)
    let ruleBody = '';
    for (let i = 0; i < style.length; i++) {
      const prop = style[i];
      const value = prop === 'visibility' ? 'visible' : style.getPropertyValue(prop);
      ruleBody += `${prop}:${value};`;
    }
    ctx.rules.push(`[${marker}]${pseudo}{${ruleBody}}`);
  }
}

// 要素ツリーを複製しつつ、各要素の getComputedStyle() の値をそのまま
// inline styleとして焼き込む。これにより外部スタイルシートに依存せず、
// 元の見た目(色・余白・フォント・角丸・影など)を別ウィンドウでも再現できる。
function cloneWithComputedStyle(sourceEl, isRoot, ctx) {
  const clone = sourceEl.cloneNode(false); // 属性はコピーされるがstyleは後で上書きする
  const computed = window.getComputedStyle(sourceEl);
  bakeComputedStyle(computed, clone.style);

  if (isRoot) {
    for (const [prop, value] of Object.entries(ROOT_STYLE_OVERRIDES)) {
      clone.style[prop] = value;
    }
  }

  capturePseudoElements(sourceEl, clone, ctx);
  sanitizeClonedAttributes(clone);

  for (const child of Array.from(sourceEl.childNodes)) {
    if (child.nodeType === Node.TEXT_NODE) {
      clone.appendChild(document.createTextNode(child.textContent));
    } else if (child.nodeType === Node.ELEMENT_NODE) {
      const tag = child.tagName.toLowerCase();
      if (SKIP_TAGS.has(tag)) continue;
      clone.appendChild(cloneWithComputedStyle(child, false, ctx));
    }
  }

  return clone;
}

// Fluent UIのアイコンは <svg><use href="#icon-xxx"/></svg> の形で、
// 実体(<symbol>)がwrapperの外(ドキュメント上部の共有スプライト)に
// 置かれていることが多い。それらをwrapper配下だけクローンしても
// 参照先が無く空白/崩れて見えるため、使われているidをdocument全体から
// 探して一緒に埋め込む。
function collectUsedSymbolDefs(clone) {
  const defs = [];
  const seenIds = new Set();

  clone.querySelectorAll('use').forEach((useEl) => {
    const hrefAttr = useEl.getAttribute('href') || useEl.getAttribute('xlink:href') || '';
    const match = hrefAttr.match(/^#(.+)/);
    if (!match) return;

    const id = match[1];
    if (seenIds.has(id)) return;
    seenIds.add(id);

    const sourceDef = document.getElementById(id);
    if (!sourceDef) return;

    // symbol定義はスタイルより属性(d, fill, viewBox等)が本体なので、
    // computed styleは焼き込まずそのまま構造をクローンする。
    defs.push(sourceDef.cloneNode(true));
  });

  return defs;
}

// blob: URLを実データ(Base64のdata:URL)に変換して埋め込む。
// 対象は <img src="blob:..."> と、style.backgroundImageに含まれるblob:参照。
// fetch()はpreload自身が動いているページ(=blobの発行元)と同じコンテキストで
// 実行されるため、blobレジストリを問題なく参照できる。
function collectBlobRefs(clone) {
  const refs = [];
  const urls = new Set();

  const visit = (el) => {
    if (el.tagName === 'IMG') {
      const src = el.getAttribute('src') || '';
      if (/^blob:/i.test(src)) {
        refs.push({ kind: 'src', el, url: src });
        urls.add(src);
      }
    }
    const bgImage = el.style.backgroundImage;
    if (bgImage && bgImage.includes('blob:')) {
      const match = bgImage.match(/url\(["']?(blob:[^"')]+)["']?\)/i);
      if (match) {
        refs.push({ kind: 'bg', el, url: match[1] });
        urls.add(match[1]);
      }
    }
    for (const child of Array.from(el.children)) visit(child);
  };

  visit(clone);
  return { refs, urls: Array.from(urls) };
}

function blobUrlToDataUrl(url) {
  return fetch(url)
    .then((res) => res.blob())
    .then((blob) => new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(blob);
    }));
}

async function inlineBlobImages(clone) {
  const { refs, urls } = collectBlobRefs(clone);
  if (!urls.length) return;

  const urlToDataUrl = new Map();
  await Promise.all(urls.map(async (url) => {
    try {
      urlToDataUrl.set(url, await blobUrlToDataUrl(url));
    } catch (err) {
      // 取得に失敗した分はdata:化されず、後段のimg onerrorフォールバックで非表示になる
    }
  }));

  for (const ref of refs) {
    const dataUrl = urlToDataUrl.get(ref.url);
    if (!dataUrl) {
      // 変換できなかったblob:参照は別ウィンドウでは読み込めないので除去しておく
      if (ref.kind === 'src') ref.el.removeAttribute('src');
      continue;
    }
    if (ref.kind === 'src') {
      ref.el.setAttribute('src', dataUrl);
    } else {
      ref.el.style.backgroundImage = ref.el.style.backgroundImage.replace(ref.url, dataUrl);
    }
  }
}

async function extractNotificationPayload(wrapper) {
  const title = extractTitle(wrapper);
  const ctx = { counter: 0, rules: [] };
  const styledClone = cloneWithComputedStyle(wrapper, true, ctx);
  const symbolDefs = collectUsedSymbolDefs(styledClone);

  await inlineBlobImages(styledClone);

  const pseudoStyleTag = ctx.rules.length ? `<style>${ctx.rules.join('\n')}</style>` : '';
  const defsMarkup = symbolDefs.length
    ? `<svg style="position:absolute;width:0;height:0;overflow:hidden" aria-hidden="true"><defs>${symbolDefs.map((d) => d.outerHTML).join('')}</defs></svg>`
    : '';

  // 実測幅をそのままウィンドウサイズへ反映するため、
  // wrapper自身のレンダリング幅(border含む)を計測して渡す。
  const width = Math.ceil(wrapper.getBoundingClientRect().width);

  return {
    id: `notif-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    width,
    html: `${pseudoStyleTag}${defsMarkup}${styledClone.outerHTML}`
  };
}

function findNotificationWrapper(node) {
  if (node.nodeType !== 1) return null;
  if (node.matches?.(NOTIFICATION_WRAPPER_SELECTOR)) return node;
  return node.querySelector?.(NOTIFICATION_WRAPPER_SELECTOR) || null;
}

// トースト出現時のスライドイン/フェードインアニメーションや、
// アイコンのバリアント切り替え(hover/regular⇔filledなど)が完了する前に
// getComputedStyle()を読むと、アニメーション途中の値(中途半端なopacity/
// transformや、切り替え途中で両方のアイコンが見えている状態など)を
// そのまま焼き込んでしまい、静止画として見ると崩れて見える。
// DOM追加を検知してから少し待ち、状態が落ち着いてから複製する。
const CAPTURE_DELAY_MS = 300;

function startNotificationWatcher() {
  const observer = new MutationObserver((mutations) => {
    for (const m of mutations) {
      for (const node of m.addedNodes) {
        const wrapper = findNotificationWrapper(node);
        if (!wrapper) continue;

        setTimeout(async () => {
          if (!wrapper.isConnected) return; // 待っている間に閉じられた場合はスキップ

          try {
            const payload = await extractNotificationPayload(wrapper);
            if (payload.html) {
              ipcRenderer.send('notification-detected', payload);
            }
          } catch (err) {
            console.error('[teams-pwa-wrapper] 通知の抽出に失敗しました', err);
          }
        }, CAPTURE_DELAY_MS);
      }
    }
  });

  observer.observe(document.body, { childList: true, subtree: true });
  console.log('[teams-pwa-wrapper] 通知の監視を開始しました');
}

window.addEventListener('DOMContentLoaded', () => {
  injectHideNotificationAreaCss();
  startNotificationWatcher();
});

contextBridge.exposeInMainWorld('teamsLinuxBridge', {
  // 現状は公開APIなし(preload内で完結)
});