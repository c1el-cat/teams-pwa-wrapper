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

// ボタンや入力欄など「操作できる要素」の集合。
// 通知をインタラクティブにするため、これらのクローンには
// data-notif-action-id という一意なIDを振り、同じIDで元要素(Teams本体側の、
// CSSで隠しているだけの本物のDOM)をctx.actionTargetsに記録しておく。
// 後で通知ウィンドウ側でクリック/Enterが起きたら、このIDを手掛かりに
// 元要素へ実際の操作(click()や値のセット+送信)を代理で行うことで、
// 「見た目はクローンだが、操作結果はTeams本体にそのまま反映される」を実現する。
const INTERACTIVE_SELECTOR = 'button, [role="button"], input, textarea, [contenteditable="true"], [role="textbox"]';

function tagInteractiveElement(sourceEl, clone, ctx) {
  if (!sourceEl.matches?.(INTERACTIVE_SELECTOR)) return;
  const actionId = `${ctx.actionPrefix || 'a'}${ctx.actionCounter++}`;
  clone.setAttribute('data-notif-action-id', actionId);
  ctx.actionTargets.set(actionId, sourceEl);

  // ホバー時だけ操作可能になるボタン(クイック返信送信/通話応答など)は、
  // 非ホバー状態でキャプチャすると pointer-events:none や opacity:0 が
  // 焼き込まれ、見た目はあってもクリックが素通りしてしまう。
  // 通知ウィンドウでは常に「操作可能な状態」として扱いたいので、
  // 対象要素自身には明示的にクリック可能な状態を強制する。
  clone.style.setProperty('pointer-events', 'auto', 'important');
  if (parseFloat(getComputedStyle(clone).opacity || '1') === 0) {
    clone.style.setProperty('opacity', '1', 'important');
  }
}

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
  tagInteractiveElement(sourceEl, clone, ctx);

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

// blob: URL、および http(s): の外部画像URL(ユーザーのアバター等)を
// 実データ(Base64のdata:URL)に変換して埋め込む。
// 対象は <img src="..."> と、style.backgroundImageに含まれる参照。
//
// アバター画像などは署名/トークン付きの一時URLであることが多く、かつ
// teams.microsoft.comのCookieやRefererが揃って初めて読み込めることがある。
// 通知は別ウィンドウ(file://から読み込むnotification.html)で表示するため、
// そのウィンドウが直接<img src="https://...">を読み込もうとしても
// Cookie/Refererが無く弾かれてしまい、アイコンが空白になってしまう。
// そのためfetch()はpreload自身が動いているページ(=Teams本体の認証済み
// コンテキスト)側で行い、Cookieも送った上でBase64化してからHTML文字列に
// 埋め込んで転送する。これで通知ウィンドウ側は自分では何も取得しに行かず、
// 埋め込み済みのdata:URLをそのまま表示するだけで済む。
const INLINABLE_URL_RE = /^(?:blob:|https?:)/i;

function collectBlobRefs(clone) {
  const refs = [];
  const urls = new Set();

  const visit = (el) => {
    if (el.tagName === 'IMG') {
      const src = el.getAttribute('src') || '';
      if (INLINABLE_URL_RE.test(src)) {
        refs.push({ kind: 'src', el, url: src });
        urls.add(src);
      }
    }
    const bgImage = el.style.backgroundImage;
    if (bgImage) {
      const match = bgImage.match(/url\(["']?((?:blob:|https?:)[^"')]+)["']?\)/i);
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
  // credentials: 'include' を付けることで、teams.microsoft.com向けの
  // Cookieが必要なアバター画像等も(同一オリジンである限り)取得できるようにする。
  // blob: URLに対してこのオプションは無害(単に無視される)。
  return fetch(url, { credentials: 'include' })
    .then((res) => {
      if (!res.ok) throw new Error(`image fetch failed: ${res.status}`);
      return res.blob();
    })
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
      // 変換できなかった参照(blob:/https:とも)は別ウィンドウでは
      // 読み込めない可能性が高いので除去しておく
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
  const ctx = { counter: 0, rules: [], actionCounter: 0, actionPrefix: 'a', actionTargets: new Map() };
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
    html: `${pseudoStyleTag}${defsMarkup}${styledClone.outerHTML}`,
    // actionTargetsはDOM要素そのものを値に持つMapなのでIPCでは送れない
    // (structured cloneできない)。preload.js内部だけで保持して使う。
    actionTargets: ctx.actionTargets
  };
}

// 「…」その他の操作メニューや、絵文字リアクションピッカーなど、
// クリック/ホバーで新たにポータル表示されるポップアップ要素を複製する。
// wrapper本体と同じ「computed styleを焼き込み、操作可能要素にはIDを振る」
// 処理を再利用しつつ、actionIdの名前空間だけ 's' プレフィックスで
// 通知本体側('a'プレフィックス)と衝突しないよう分離する。
async function extractPopupPayload(popupEl) {
  const ctx = { counter: 0, rules: [], actionCounter: 0, actionPrefix: 's', actionTargets: new Map() };
  const styledClone = cloneWithComputedStyle(popupEl, true, ctx);
  const symbolDefs = collectUsedSymbolDefs(styledClone);

  await inlineBlobImages(styledClone);

  const pseudoStyleTag = ctx.rules.length ? `<style>${ctx.rules.join('\n')}</style>` : '';
  const defsMarkup = symbolDefs.length
    ? `<svg style="position:absolute;width:0;height:0;overflow:hidden" aria-hidden="true"><defs>${symbolDefs.map((d) => d.outerHTML).join('')}</defs></svg>`
    : '';

  return {
    html: `${pseudoStyleTag}${defsMarkup}${styledClone.outerHTML}`,
    actionTargets: ctx.actionTargets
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

// id -> 元のwrapper要素。通知ウィンドウを表示している間、この要素が
// Teams側のDOMから消える(=isConnectedがfalseになる)タイミングを
// 監視するために保持しておく。
const trackedWrappers = new Map();

// id -> Map(actionId -> 元のインタラクティブ要素)。
// 通知ウィンドウ側からの操作(クリック/クイック返信の送信)を、
// 対応する本物の要素へ代理で反映させるために使う。
const notificationActionTargets = new Map();

// id -> Map(subActionId -> 元のインタラクティブ要素)。
// 「…」メニューや絵文字リアクションピッカーなど、後から複製したポップアップ内の
// ボタンに対応する本物の要素。notificationActionTargetsとは別に管理し、
// ポップアップが開き直すたびに丸ごと入れ替える。
const submenuActionTargets = new Map();

// id -> setIntervalのID。simulateHoverStart()が返すintervalを保持し、
// トラッキング終了時にclearIntervalできるようにする。
const trackedHoverIntervals = new Map();

// 既存のMutationObserverは新規トーストの追加を検知するために
// document.body配下を常時観測しているので、そのコールバックに相乗りする形で
// 「表示中としてトラッキングしている要素がまだDOM上に残っているか」も
// 毎回チェックする。追加検知用に専用のobserverを要素ごとに増やすよりも、
// 既存の一つのobserverで完結させたほうがシンプルで確実。
function checkTrackedWrapperRemovals() {
  for (const [id, wrapper] of trackedWrappers) {
    if (!wrapper.isConnected) {
      trackedWrappers.delete(id);
      notificationActionTargets.delete(id);
      submenuActionTargets.delete(id);
      const interval = trackedHoverIntervals.get(id);
      if (interval) clearInterval(interval);
      trackedHoverIntervals.delete(id);
      ipcRenderer.send('notification-source-removed', id);
    }
  }
}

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
              trackedWrappers.set(payload.id, wrapper);
              notificationActionTargets.set(payload.id, payload.actionTargets);
              // Teams本体の自動消去タイマーは実マウスのホバーでしか止まらないため、
              // 分離ウィンドウを表示している間、本物のwrapperへ疑似ホバーを
              // 送り続けて自動消去を止める。
              trackedHoverIntervals.set(payload.id, simulateHoverStart(wrapper));
              // actionTargetsはDOM要素参照を含むためIPCで送れない。
              // シリアライズ可能なフィールドだけを転送する。
              ipcRenderer.send('notification-detected', {
                id: payload.id,
                width: payload.width,
                html: payload.html
              });
            }
          } catch (err) {
            console.error('[teams-pwa-wrapper] 通知の抽出に失敗しました', err);
          }
        }, CAPTURE_DELAY_MS);
      }
    }

    // 通知の追加/削除に限らずDOM変化があるたびに、
    // トラッキング中の元要素がまだ残っているかを確認する。
    // (元要素自体の削除も上のmutationsループが検知したこのタイミングで
    //  既に反映されているため、isConnectedは正しくfalseになっている)
    checkTrackedWrapperRemovals();
  });

  observer.observe(document.body, { childList: true, subtree: true });
  console.log('[teams-pwa-wrapper] 通知の監視を開始しました');
}

window.addEventListener('DOMContentLoaded', () => {
  injectHideNotificationAreaCss();
  startNotificationWatcher();
});

// React管理下のinput/textareaは、単に.valueへ代入しただけでは
// Reactの内部状態と同期せず、送信ボタンが無効なままだったりする。
// ネイティブのvalueセッターを直接呼んでからinputイベントを発火させることで、
// 実際にユーザーが入力した場合と同じ経路でReactに変更を伝える。
function setNativeValue(el, value) {
  const tag = el.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA') {
    const proto = tag === 'INPUT' ? window.HTMLInputElement.prototype : window.HTMLTextAreaElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
    if (setter) {
      setter.call(el, value);
      return;
    }
  }
  el.value = value;
}

// クイック返信欄の正確な送信ボタンのセレクタは不明なため、
// 「同じフォーム内のsubmitボタン」→「input欄よりDOM順で後ろにあるボタン」の
// 順でヒューリスティックに探す。見つからなければ呼び出し側でEnterキー押下に
// フォールバックする。
function findAssociatedSendButton(inputEl, wrapperRoot) {
  const form = inputEl.closest('form');
  if (form) {
    const submitBtn = form.querySelector('button[type="submit"]');
    if (submitBtn) return submitBtn;
  }

  const scopeRoot = wrapperRoot && wrapperRoot.isConnected ? wrapperRoot : document.body;
  const candidates = Array.from(scopeRoot.querySelectorAll('button, [role="button"]'));
  return candidates.find((b) => inputEl.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) || null;
}

// 通知ウィンドウ(別プロセス/別ウィンドウ)側でボタンがクリックされたり、
// クイック返信でEnterが押された時、メインプロセス経由でここへ転送されてくる。
// 実際の送信/応答処理はTeams本体のReact実装にそのまま任せたいので、
// 対応するIDの「本物の(画面には出していないだけの)要素」に対して
// 実際の操作を代理で行う。
ipcRenderer.on('notification-action', (event, action) => {
  const { id, actionId, type, value } = action || {};
  const el = notificationActionTargets.get(id)?.get(actionId)
    || submenuActionTargets.get(id)?.get(actionId);
  if (!el || !el.isConnected) return;

  try {
    if (type === 'click') {
      // "..."(その他の操作)や絵文字リアクションなどは、クリック(または
      // ホバー)すると Fluent UI のメニュー/ピッカーがTeams本体側のDOM
      // (wrapperの外、document.body直下など)にポータルとして新規描画される。
      // これらは開くトリガーがhoverのみの実装もあるため、click前に
      // 疑似ホバーイベントも送っておく(通常のクリックで開く実装には無害)。
      const hoverOpts = { bubbles: true, cancelable: true, view: window };
      el.dispatchEvent(new MouseEvent('mouseenter', hoverOpts));
      el.dispatchEvent(new MouseEvent('mouseover', hoverOpts));

      const POPUP_SELECTOR = '[role="menu"], [role="dialog"], [role="listbox"], [role="tooltip"], [class*="allout"]';
      const before = new Set(document.querySelectorAll(POPUP_SELECTOR));

      el.click();

      setTimeout(async () => {
        const after = Array.from(document.querySelectorAll(POPUP_SELECTOR));
        const newPopup = after.find((candidate) => !before.has(candidate));
        if (!newPopup) return;

        // 小さいメニュー/ピッカー程度であれば通知ウィンドウ内に複製して
        // 表示を試みる。複製に失敗した場合はTeams本体を前面に出す
        // フォールバックへ回す。
        try {
          const submenuPayload = await extractPopupPayload(newPopup);
          submenuActionTargets.set(id, submenuPayload.actionTargets);
          ipcRenderer.send('notification-submenu', { id, html: submenuPayload.html });
        } catch (err) {
          ipcRenderer.send('notification-action-opened-popup', id);
        }
      }, 120);
    } else if (type === 'submit-text') {
      setNativeValue(el, value ?? '');
      el.dispatchEvent(new Event('input', { bubbles: true }));

      const wrapperRoot = trackedWrappers.get(id);
      const sendButton = findAssociatedSendButton(el, wrapperRoot);
      if (sendButton) {
        sendButton.click();
      } else {
        // 送信ボタンが特定できない場合はEnterキー押下をシミュレートする
        const opts = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true };
        el.dispatchEvent(new KeyboardEvent('keydown', opts));
        el.dispatchEvent(new KeyboardEvent('keyup', opts));
      }
    }
  } catch (err) {
    console.error('[teams-pwa-wrapper] 通知からの操作の反映に失敗しました', err);
  }
});

// 分離ウィンドウがクリックされた/アクション実行後などで閉じられた場合
// (main.jsの'closed'イベント経由で送られてくる)、元のwrapperがまだ
// DOM上に残っていても、もう追跡・疑似ホバーを続ける必要はないので掃除する。
ipcRenderer.on('notification-window-closed', (event, id) => {
  const interval = trackedHoverIntervals.get(id);
  if (interval) clearInterval(interval);
  trackedHoverIntervals.delete(id);
  trackedWrappers.delete(id);
  notificationActionTargets.delete(id);
  submenuActionTargets.delete(id);
});

contextBridge.exposeInMainWorld('teamsLinuxBridge', {
  // 現状は公開APIなし(preload内で完結)
});

// Teams本体のトースト自動消去は「実マウスがトースト上に乗っているか」で
// 一時停止される作りになっている。別ウィンドウ側で操作している間、
// 本物の(隠している)トースト要素には物理カーソルが乗らないため、
// 何もしないとTeams側の自動消去タイマーがそのまま進んでしまう。
// これを防ぐため、捕捉した瞬間から「ホバーされている」状態を
// 合成イベントで本物の要素へ送り続け、自動消去を止める。
function simulateHoverStart(el) {
  const opts = { bubbles: true, cancelable: true, view: window };
  const fire = () => {
    el.dispatchEvent(new MouseEvent('mouseover', opts));
    el.dispatchEvent(new MouseEvent('mousemove', opts));
    try {
      el.dispatchEvent(new PointerEvent('pointerover', { ...opts, pointerId: 1, pointerType: 'mouse' }));
      el.dispatchEvent(new PointerEvent('pointermove', { ...opts, pointerId: 1, pointerType: 'mouse' }));
    } catch (err) {}
  };
  el.dispatchEvent(new MouseEvent('mouseenter', opts));
  try {
    el.dispatchEvent(new PointerEvent('pointerenter', { ...opts, pointerId: 1, pointerType: 'mouse' }));
  } catch (err) {}
  fire();
  // タイマーのリセットが継続的なmousemove前提の実装の場合にも対応できるよう、
  // 追跡中は定期的に送り続ける
  return setInterval(fire, 2000);
}