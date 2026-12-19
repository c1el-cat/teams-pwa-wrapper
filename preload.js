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
  transform: 'none',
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
const INTERACTIVE_SELECTOR = 'button, [role="button"], [role="menuitem"], [role="menuitemradio"], [role="menuitemcheckbox"], [role="option"], [role="gridcell"][tabindex], input, textarea, [contenteditable="true"], [role="textbox"]';

function tagInteractiveElement(sourceEl, clone, ctx) {
  if (!sourceEl.matches?.(INTERACTIVE_SELECTOR)) return;
  const actionId = ctx.actionPrefix + nodeKey(sourceEl);
  clone.setAttribute('data-notif-action-id', actionId);
  ctx.actionTargets.set(actionId, sourceEl);

  // 非表示にした通知領域から継承した pointer-events だけを補正する。
  if (sourceEl.closest(NOTIFICATION_AREA_HIDE_SELECTOR)) {
    clone.style.setProperty('pointer-events', 'auto', 'important');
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

    // Fluent UIのメニュー/ピッカー等はFloating UIによってposition:fixedで
    // 画面全体の絶対座標に配置されていることが多い。元の(大きな)Teamsウィンドウ
    // での座標のままだと、小さい通知ウィンドウでは意図した位置に出ず、
    // 最悪ウィンドウ外に飛んでしまい何も見えなくなる。
    // ルート要素は別途ROOT_STYLE_OVERRIDESで明示的にリセットするが、
    // それ以外の(本来fixedであるべきでない)要素にまで焼き込まれてしまった
    // fixedもここで安全側のabsoluteに倒しておく。
    if (prop === 'position' && value === 'fixed') {
      value = 'absolute';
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

    const marker = `data-pseudo-${ctx.actionPrefix}${ctx.counter++}`;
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
const nodeKeys = new WeakMap();
let nextKey = 0;
function nodeKey(node) {
  if (!nodeKeys.has(node)) nodeKeys.set(node, String(++nextKey));
  return nodeKeys.get(node);
}

function cloneWithComputedStyle(sourceEl, isRoot, ctx) {
  const clone = sourceEl.cloneNode(false); // 属性はコピーされるがstyleは後で上書きする
  const computed = window.getComputedStyle(sourceEl);
  bakeComputedStyle(computed, clone.style);
  // 取得した途中フレームに複製先で再度トランジションをかけない。
  clone.style.transition = 'none';
  clone.style.animation = 'none';

  if (isRoot) {
    for (const [prop, value] of Object.entries(ROOT_STYLE_OVERRIDES)) {
      clone.style[prop] = value;
    }
  }

  capturePseudoElements(sourceEl, clone, ctx);
  sanitizeClonedAttributes(clone);
  clone.removeAttribute('data-notif-action-id');
  clone.setAttribute('data-mirror-key', nodeKey(sourceEl));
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
      // blob: は生成元のレンダラー(Teams本体)でしか有効ではないURLなので、
      // 別ウィンドウでは絶対に読み込めない → 表示を諦めて除去する。
      //
      // 一方 https: は、fetch(credentials:'include')が失敗した(例:絵文字素材の
      // CDNがCORSを許可しておらずfetchでは取得できない)だけの可能性があり、
      // 通常の<img src>としてなら通知ウィンドウ側で直接読み込めることがある
      // (実際、アバター画像はfetch経由で読み込めている一方、絵文字素材の
      // CDNだけ読み込めず壊れて見える、という事例で確認済み)。
      // そのため https: の場合は元のURLをそのまま残し、直接読み込みに
      // 再挑戦させる。それも失敗した場合は notification.html 側の
      // img onerror ハンドラで非表示にされる。
      if (ref.kind === 'src' && ref.url.startsWith('blob:')) {
        ref.el.removeAttribute('src');
      }
      continue;
    }
    if (ref.kind === 'src') {
      ref.el.setAttribute('src', dataUrl);
    } else {
      ref.el.style.backgroundImage = ref.el.style.backgroundImage.replace(ref.url, dataUrl);
    }
  }
}

async function snapshot(root, actionPrefix) {
  const ctx = { counter: 0, rules: [], actionPrefix, actionTargets: new Map() };
  const styledClone = cloneWithComputedStyle(root, true, ctx);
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

// 変更をまとめ、画像の変換中に次の更新が来ても同時に複製しない。
function follow(node, prefix, publish) {
  let stopped = false, busy = false, dirty = false, timer;
  let lastHtml;
  function schedule() {
    dirty = true;
    if (!stopped && !busy && !timer) timer = setTimeout(render, 32);
  }
  async function render() {
    timer = null;
    if (stopped || !node.isConnected) return;
    busy = true;
    dirty = false;
    try {
      const result = await snapshot(node, prefix);
      if (stopped || !node.isConnected) return;
      if (result.html !== lastHtml) {
        publish(result);
        lastHtml = result.html;
      }
    } catch (error) {
      console.warn('通知の同期に失敗しました', error);
    } finally {
      busy = false;
      if (!stopped && node.isConnected && (dirty || node.getAnimations({ subtree: true }).some(a =>
          a.playState === 'running' && Number.isFinite(a.effect?.getComputedTiming().endTime)))) schedule();
    }
  }
  const observer = new MutationObserver(schedule);
  observer.observe(node, { subtree: true, attributes: true, childList: true, characterData: true });
  const events = ['transitionrun', 'transitionend', 'animationstart', 'animationend', 'load'];
  for (const event of events) node.addEventListener(event, schedule, true);
  schedule();
  return () => {
    stopped = true;
    clearTimeout(timer);
    observer.disconnect();
    for (const event of events) node.removeEventListener(event, schedule, true);
  };
}

// トースト出現時のスライドイン/フェードインアニメーションや、
// アイコンのバリアント切り替え(hover/regular⇔filledなど)が完了する前に
// getComputedStyle()を読むと、アニメーション途中の値(中途半端なopacity/
// transformや、切り替え途中で両方のアイコンが見えている状態など)を
// そのまま焼き込んでしまい、静止画として見ると崩れて見える。
// DOM追加を検知してから少し待ち、状態が落ち着いてから複製する。
//
// 以前は固定300ms待ってから捕捉していたが、これだと「待っている間に
// 本物のトーストが消えてしまう」ケース(例: Teams本体ウィンドウが
// フォーカス/表示されている間はトーストの表示時間がかなり短くなる、など)
// で、300ms経つ前に要素が消えてしまい、エラーもログも無いままサイレントに
// 通知を取りこぼしていた。できるだけ早く安定を検知できるよう、
// 実際のアニメーション終了(あれば)を待つ方式にし、上限だけ保険で残す。
const CAPTURE_SETTLE_MAX_MS = 300;

// ウィンドウが最小化/非表示状態だとrequestAnimationFrameは発火しない
// (main.js側でbackgroundThrottling: falseを設定して回避しているが、
// OSの省電力機能など他要因で万一発火しなかった場合に備え、
// ここでも上限時間で必ず解決するようにしておく)。
const NEXT_FRAME_FALLBACK_MS = 300;

function nextAnimationFrame() {
  return new Promise((resolve) => {
    let done = false;
    const finish = () => {
      if (done) return;
      done = true;
      resolve();
    };
    requestAnimationFrame(finish);
    setTimeout(finish, NEXT_FRAME_FALLBACK_MS);
  });
}

// 要素の登場アニメーションが実際に終わるか、上限時間に達するかの
// どちらか早い方まで待つ。
async function waitForEntranceSettle(el) {
  // アニメーション開始がまだ反映されていない可能性があるので、
  // 最低1フレームは待ってから状態を見る
  await nextAnimationFrame();
  if (!el.isConnected) return;

  try {
    const anims = el.getAnimations ? el.getAnimations({ subtree: true }) : [];
    if (anims.length) {
      await Promise.race([
        Promise.all(anims.map((a) => a.finished.catch(() => {}))),
        new Promise((resolve) => setTimeout(resolve, CAPTURE_SETTLE_MAX_MS))
      ]);
      return;
    }
  } catch (err) {
    // getAnimations非対応/失敗時は下の固定待ちにフォールバック
  }

  // アニメーションが無い/取得できない場合の保険としての短い固定待ち
  await new Promise((resolve) => setTimeout(resolve, CAPTURE_SETTLE_MAX_MS));
}

// 1つの通知 DOM には1つのウィンドウを割り当て、内容変更では作り直さない。
const seenWrappers = new WeakSet();
const stopWrappers = new Map();
function scanForNewOrChangedWrappers() {
  for (const wrapper of document.querySelectorAll(NOTIFICATION_WRAPPER_SELECTOR)) {
    if (seenWrappers.has(wrapper) || !wrapper.textContent.trim()) continue;
    seenWrappers.add(wrapper);
    handleDetectedWrapper(wrapper);
  }
}

async function handleDetectedWrapper(wrapper) {
  await waitForEntranceSettle(wrapper);
  if (!wrapper.isConnected) {
    seenWrappers.delete(wrapper);
    return;
  }
  const id = `notif-${nodeKey(wrapper)}-${Date.now()}`;
  trackedWrappers.set(id, wrapper);
  let first = true;
  stopWrappers.set(id, follow(wrapper, 'a', ({ html, actionTargets }) => {
    notificationActionTargets.set(id, actionTargets);
    ipcRenderer.send(first ? 'notification-detected' : 'notification-update', {
      id, html, width: Math.ceil(wrapper.getBoundingClientRect().width)
    });
    first = false;
  }));
}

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

// 既存のMutationObserverは新規/変化した通知の検知のためにdocument.body配下を
// 常時観測しているので、そのコールバックに相乗りする形で「表示中として
// トラッキングしている要素がまだDOM上に残っているか」も毎回チェックする。
function stopTracking(id) {
  stopWrappers.get(id)?.();
  stopWrappers.delete(id);
  releasePopup(id);
  pendingPopups.delete(id);
  linkedTriggers.delete(id);
  stopTooltip(id);
  clearHoverPath(id);
  const interval = trackedHoverIntervals.get(id);
  if (interval) clearInterval(interval);
  trackedHoverIntervals.delete(id);
  trackedWrappers.delete(id);
  notificationActionTargets.delete(id);
}

function checkTrackedWrapperRemovals() {
  for (const [id, wrapper] of trackedWrappers) {
    if (!wrapper.isConnected) {
      seenWrappers.delete(wrapper);
      stopTracking(id);
      ipcRenderer.send('notification-source-removed', id);
    }
  }
}

function startNotificationWatcher() {
  const observer = new MutationObserver(() => {
    syncTooltips();
    syncOpenPopups();
    // 要素の追加/削除に限らず、中身の書き換え(同じ要素の使い回し)も
    // 見逃さないよう、mutationが起きるたびに現在の状態を丸ごと見直す。
    scanForNewOrChangedWrappers();
    checkTrackedWrapperRemovals();
  });

  scanForNewOrChangedWrappers();
  observer.observe(document.body, {
    childList: true,
    subtree: true,
    attributes: true,
    characterData: true
  });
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
// 「同じフォーム内のsubmitボタン」→「data-testid/aria-labelに送信らしき
// 手がかりを持つ要素」→「input欄よりDOM順で後ろにあるボタン」の順で
// ヒューリスティックに探す。見つからなければ呼び出し側でEnterキー押下に
// フォールバックする。
function findAssociatedSendButton(inputEl, wrapperRoot) {
  const form = inputEl.closest('form');
  if (form) {
    const submitBtn = form.querySelector('button[type="submit"]');
    if (submitBtn) return submitBtn;
  }

  const scopeRoot = wrapperRoot && wrapperRoot.isConnected ? wrapperRoot : document.body;

  // DOM順序に依存しない構造(アイコンが入力欄より前にある等)にも対応できるよう、
  // data-testidやaria-labelに「送信」らしき手がかりを持つ要素を優先的に探す。
  const HINT_SELECTOR = '[data-testid*="send" i], [aria-label*="送信"], [aria-label*="Send" i]';
  const hinted = scopeRoot.querySelector(HINT_SELECTOR);
  if (hinted) return hinted;

  const candidates = Array.from(scopeRoot.querySelectorAll('button, [role="button"]'));
  return candidates.find((b) => inputEl.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) || null;
}

// 送信ボタンが実際に押せる状態か(disabled/aria-disabledでない)を確認する。
// Reactの状態更新が終わる前に押しても無視されるだけなので、ここで
// 弾いてEnterキー押下側のフォールバックに回す。
function isButtonUsable(btn) {
  if (!btn) return false;
  if (btn.disabled) return false;
  if (btn.getAttribute('aria-disabled') === 'true') return false;
  return true;
}

const POPUP_SELECTOR = '[role="menu"], [role="dialog"], [role="listbox"], [role="toolbar"], [role="grid"], .fui-PopoverSurface, [class*="Callout-main"]';
const pendingPopups = new Map();
const linkedTriggers = new Map();
const hoveredActions = new Map();

function stopTooltip(id) {
  const state = hoveredActions.get(id);
  if (!state) return;
  state.stop?.();
  hoveredActions.delete(id);
  ipcRenderer.send('notification-tooltip-clear', { id, actionId: state.actionId });
}

// ホバー中は遅延表示・内容変更・削除をすべて元のツールチップに合わせる。
function syncTooltips() {
  for (const [id, state] of hoveredActions) {
    const { el, actionId, before } = state;
    if (!el.isConnected) { stopTooltip(id); updateHoverPath(id, null); continue; }
    const linked = (el.getAttribute('aria-describedby') || '').split(/\s+/)
      .map(key => document.getElementById(key)).find(n => n?.matches('[role="tooltip"]'));
    const visible = n => n.getClientRects().length && !n.closest('[aria-hidden="true"]') && getComputedStyle(n).visibility === 'visible';
    const node = linked ? (visible(linked) ? linked : null) :
      Array.from(document.querySelectorAll('[role="tooltip"]')).find(n => !before.has(n) && visible(n));
    if (node === state.node) continue;
    state.stop?.();
    state.node = node;
    if (node) {
      state.stop = follow(node, 't', ({ html }) => ipcRenderer.send('notification-tooltip', { id, actionId, html }));
    } else {
      ipcRenderer.send('notification-tooltip-clear', { id, actionId });
    }
  }
}

const openPopups = new Map();

function popupVisible(node) {
  return node.isConnected && node.getClientRects().length &&
    !node.closest('[hidden], [aria-hidden="true"], [role="tooltip"]') &&
    (node.closest(NOTIFICATION_AREA_HIDE_SELECTOR) || getComputedStyle(node).visibility === 'visible');
}

function releasePopup(id) {
  openPopups.get(id)?.stop();
  openPopups.delete(id);
  submenuActionTargets.delete(id);
}

// メニューを閉じる判断は Teams に任せる。削除と非表示の両方を検知する。
function syncOpenPopups() {
  for (const [id, trigger] of linkedTriggers) {
    if (!trigger.isConnected) {
      linkedTriggers.delete(id);
      continue;
    }
    const linked = document.getElementById(trigger.getAttribute('aria-controls') || '');
    if (linked && linked !== openPopups.get(id)?.node && !linked.contains(trigger) &&
        popupVisible(linked) && linked.querySelector(INTERACTIVE_SELECTOR)) {
      mirrorPopup(id, linked);
    }
  }
  for (const [id, state] of openPopups) {
    if (popupVisible(state.node)) continue;
    releasePopup(id);
    ipcRenderer.send('notification-submenu', { id, html: '' });
  }
}

function mirrorPopup(id, node) {
  pendingPopups.delete(id);
  if (openPopups.get(id)?.node === node) return;
  releasePopup(id);
  const stop = follow(node, 's', ({ html, actionTargets }) => {
    submenuActionTargets.set(id, actionTargets);
    const toast = trackedWrappers.get(id).getBoundingClientRect();
    const menu = node.getBoundingClientRect();
    const offset = { x: menu.left - toast.left, y: menu.top - toast.top };
    ipcRenderer.send('notification-submenu', { id, html, offset });
  });
  openPopups.set(id, { node, stop });
}

// Teams がポータルを遅延描画する場合や既存の非表示メニューを再利用する場合にも対応。
function watchPopup(id, trigger) {
  if (trackedWrappers.get(id)?.contains(trigger) && trigger.hasAttribute('aria-controls')) {
    linkedTriggers.set(id, trigger);
    pendingPopups.delete(id);
    return;
  }
  const before = new Set(Array.from(document.querySelectorAll(POPUP_SELECTOR)).filter(popupVisible));
  const initial = document.getElementById(trigger.getAttribute('aria-controls') || '');
  if (initial && popupVisible(initial)) before.add(initial);
  const token = {};
  pendingPopups.set(id, token);
  let attempts = 20;
  function check() {
    if (pendingPopups.get(id) !== token) return;
    const controlled = document.getElementById(trigger.getAttribute('aria-controls') || '');
    if (controlled && trackedWrappers.get(id)?.contains(trigger)) linkedTriggers.set(id, trigger);
    const candidates = controlled ? [controlled] : Array.from(document.querySelectorAll(POPUP_SELECTOR));
    const popup = candidates.find(node =>
      (!node.closest(NOTIFICATION_WRAPPER_SELECTOR) || node.closest(NOTIFICATION_WRAPPER_SELECTOR) === trackedWrappers.get(id)) &&
      !node.contains(trigger) && !node.closest('[role="tooltip"]') &&
      !before.has(node) && popupVisible(node) && node.querySelector(INTERACTIVE_SELECTOR));
    if (!popup) {
      if (--attempts) setTimeout(check, 50);
      else pendingPopups.delete(id);
      return;
    }
    pendingPopups.delete(id);
    mirrorPopup(id, popup);
  }
  setTimeout(check, 50);
}

// 通知ウィンドウ(別プロセス/別ウィンドウ)側でボタンがクリックされたり、
// クイック返信でEnterが押された時、メインプロセス経由でここへ転送されてくる。
// 実際の送信/応答処理はTeams本体のReact実装にそのまま任せたいので、
// 対応するIDの「本物の(画面には出していないだけの)要素」に対して
// 実際の操作を代理で行う。
ipcRenderer.on('notification-action', (event, action) => {
  const { id, actionId, type, value } = action || {};
  if (type === 'escape') {
    const menu = openPopups.get(id)?.node;
    if (menu) {
      const target = menu.contains(document.activeElement) ? document.activeElement : menu;
      target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true, cancelable: true }));
    }
    return;
  }
  const el = notificationActionTargets.get(id)?.get(actionId)
    || submenuActionTargets.get(id)?.get(actionId);
  if (!el || !el.isConnected) return;

  try {
    if (type === 'click') {
      if (el.matches(':disabled, [aria-disabled="true"]')) return;
      watchPopup(id, el);
      el.click();
    } else if (type === 'submit-text') {
      setNativeValue(el, value ?? '');
      el.dispatchEvent(new Event('input', { bubbles: true }));
      // 一部のReact実装はinputではなくchangeを見ているケースもあるため、
      // 念のため両方発火させておく
      el.dispatchEvent(new Event('change', { bubbles: true }));

      const wrapperRoot = trackedWrappers.get(id);

      // 値をセットした直後は、Reactが再レンダリングして送信ボタンの
      // disabledを解除するまでの間にタイミングのズレが生じることがある。
      // 1フレーム待ってから送信操作を行うことで、まだdisabledなボタンを
      // 押してしまい何も起きない、という事象を避ける。
      requestAnimationFrame(() => {
        const sendButton = findAssociatedSendButton(el, wrapperRoot);
        if (isButtonUsable(sendButton)) {
          sendButton.click();
        } else {
          // 送信ボタンが特定できない/まだ押せない場合はEnterキー押下を
          // シミュレートする
          const opts = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true };
          el.dispatchEvent(new KeyboardEvent('keydown', opts));
          el.dispatchEvent(new KeyboardEvent('keyup', opts));
        }
      });
    }
  } catch (err) {
    console.error('[teams-pwa-wrapper] 通知からの操作の反映に失敗しました', err);
  }
});

// 合成イベントだけでは :hover は変わらない。Teams のルールを元の要素に
// 限定して適用し、拡大率や隣接する絵文字の変化は Teams の CSS に任せる。
const hoverPaths = new Map();
const hoverMark = 'data-teams-popout-hover';
let hoverSheet;

function hoverRules(rules) {
  const result = [];
  for (const rule of rules) {
    if (rule instanceof CSSStyleRule) {
      if (!rule.selectorText.includes(':hover')) continue;
      // :not(:hover) などをページ全体に適用しない。
      const selectors = rule.selectorText.split(',').filter(selector =>
        selector.includes(':hover') && !selector.includes('(') && !selector.includes('[' + hoverMark));
      if (selectors.length) {
        result.push(selectors.join(',').replace(/:hover\b/g, '[' + hoverMark + ']') +
          ' {' + rule.style.cssText + '}');
      }
    } else if (rule instanceof CSSMediaRule || rule instanceof CSSSupportsRule || rule instanceof CSSLayerBlockRule) {
      const nested = hoverRules(rule.cssRules);
      if (nested) result.push(rule.cssText.split('{')[0] + '{' + nested + '}');
    }
  }
  return result.join('\n');
}

function updateHoverPath(id, target) {
  const wrapper = trackedWrappers.get(id);
  if (!wrapper) return;
  const next = new Set();
  if (trackedHoverIntervals.has(id)) next.add(wrapper);
  const menu = openPopups.get(id)?.node;
  const root = menu?.contains(target) ? menu : wrapper;
  if (target && root.contains(target)) {
    for (let node = target; node; node = node.parentElement) {
      next.add(node);
      if (node === root) break;
    }
  }
  if (!next.size) return clearHoverPath(id);
  if (!hoverSheet) {
    const css = [];
    for (const sheet of [...document.styleSheets, ...document.adoptedStyleSheets]) {
      if (sheet.disabled || (sheet.media.mediaText && !matchMedia(sheet.media.mediaText).matches)) continue;
      try { css.push(hoverRules(sheet.cssRules)); } catch { /* 外部 CSS は読み取り不可 */ }
    }
    hoverSheet = new CSSStyleSheet();
    hoverSheet.replaceSync(css.join('\n'));
    document.adoptedStyleSheets = [...document.adoptedStyleSheets, hoverSheet];
  }
  for (const node of hoverPaths.get(id) || []) {
    if (!next.has(node)) node.removeAttribute(hoverMark);
  }
  for (const node of next) node.toggleAttribute(hoverMark, true);
  hoverPaths.set(id, next);
}

function clearHoverPath(id) {
  for (const node of hoverPaths.get(id) || []) node.removeAttribute(hoverMark);
  hoverPaths.delete(id);
  if (!hoverPaths.size && hoverSheet) {
    document.adoptedStyleSheets = document.adoptedStyleSheets.filter(sheet => sheet !== hoverSheet);
    hoverSheet = null;
  }
}

function dispatchBoundary(el, relatedTarget, entering) {
  const rect = el.getBoundingClientRect();
  const opts = { view: window, relatedTarget, clientX: rect.left + rect.width / 2,
    clientY: rect.top + rect.height / 2, pointerId: 1, pointerType: 'mouse', isPrimary: true };
  for (const [prefix, EventType] of [['pointer', PointerEvent], ['mouse', MouseEvent]]) {
    el.dispatchEvent(new EventType(prefix + (entering ? 'over' : 'out'),
      { ...opts, bubbles: true, cancelable: true }));
    el.dispatchEvent(new EventType(prefix + (entering ? 'enter' : 'leave'), opts));
    if (entering) el.dispatchEvent(new EventType(prefix + 'move', { ...opts, bubbles: true }));
  }
}

ipcRenderer.on('notification-action-hover', (_, { id, actionId }) => {
  const el = notificationActionTargets.get(id)?.get(actionId)
    || submenuActionTargets.get(id)?.get(actionId);
  const next = el?.isConnected ? el : null;
  const previous = hoveredActions.get(id)?.el || null;
  if (previous === next) return;
  stopTooltip(id);
  const before = new Set(document.querySelectorAll('[role="tooltip"]'));
  if (next?.matches('[aria-haspopup], [aria-controls]')) watchPopup(id, next);
  updateHoverPath(id, next);
  if (previous?.isConnected) dispatchBoundary(previous, next, false);
  if (!next) return;
  hoveredActions.set(id, { el: next, actionId, before });
  dispatchBoundary(next, previous, true);
  syncTooltips();
});

ipcRenderer.on('notification-hover', (event, { id, hovered } = {}) => {
  const wrapper = trackedWrappers.get(id);
  if (!wrapper) return;

  if (hovered) {
    if (!trackedHoverIntervals.has(id)) {
      trackedHoverIntervals.set(id, simulateHoverStart(wrapper));
      updateHoverPath(id, hoveredActions.get(id)?.el);
    }
  } else {
    const interval = trackedHoverIntervals.get(id);
    if (interval) {
      clearInterval(interval);
      trackedHoverIntervals.delete(id);
      clearHoverPath(id);
      simulateHoverEnd(wrapper);
    }
  }
});

ipcRenderer.on('notification-window-closed', (_, id) => stopTracking(id));

contextBridge.exposeInMainWorld('teamsLinuxBridge', {
  // 現状は公開APIなし(preload内で完結)
});

// Teams本体のトースト自動消去は「実マウスがトースト上に乗っているか」で
// 一時停止される作りになっている。別ウィンドウ側で操作している間、
// 本物の(隠している)トースト要素には物理カーソルが乗らないため、
// 何もしないとTeams側の自動消去タイマーがそのまま進んでしまう。
// これを防ぐため、捕捉した瞬間から「ホバーされている」状態を
// 合成イベントで本物の要素へ送り続け、自動消去を止める。
// simulateHoverStart()の逆。疑似ホバーをやめる際、mouseleave/pointerleave等も
// きちんと発火させておく。Teamsの実装によっては、mouseleaveをトリガーに
// 「そこから改めて自動消去タイマーを開始する」ものもあるため、これを送らずに
// ただintervalを止めるだけだと消去タイマーがいつまでも再開しない可能性がある。
function simulateHoverEnd(el) {
  const opts = { bubbles: true, cancelable: true, view: window };
  el.dispatchEvent(new MouseEvent('mouseout', opts));
  el.dispatchEvent(new MouseEvent('mouseleave', opts));
  try {
    el.dispatchEvent(new PointerEvent('pointerout', { ...opts, pointerId: 1, pointerType: 'mouse' }));
    el.dispatchEvent(new PointerEvent('pointerleave', { ...opts, pointerId: 1, pointerType: 'mouse' }));
  } catch (err) {}
}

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