# Teams PWA Wrapper for Linux

Microsoft Teams (v2) Web PWA を Linux 上で快適に利用するための、軽量な Electron ベースのデスクトップラッパーです。

標準の Web / PWA 版 Teams では Linux 環境において通知が正常に機能しない、あるいはデザインが崩れる・操作しづらいといった課題を解決するために開発されました。

---

## 🌟 特長・主な機能

### 1. 独自実装によるデスクトップ通知システム
* **Teams 本来の見た目を完全に再現**
  Teams の Web 画面上に表示される通知トースト (DOM) をリアルタイムに監視・クローンし、計算済みスタイル (Computed Style) を直接焼き込んで別ウィンドウとして分離表示します。これにより、Teams 本来の美しいデザイン・フォント・角丸・シャドウを維持したままポップアップ通知を実現しています。
  <img width="490" height="257" alt="image" src="https://github.com/user-attachments/assets/f7737339-3f05-4433-b731-269d5a457fc5" />

* **画面外への自動リサイズ & トラッキング**
  通知のコンテンツサイズ（高さ）を動的に測定し、枠線や余白に合わせた最適なウィンドウサイズで自動的に描画します。
  
* **通知クリック時のシームレスな連携**
  分離通知ウィンドウをクリックすると、自動的に通知元の Teams ウィンドウが前面化（最小化時は復元）され、該当のメッセージ・チャットへ直接フォーカスします。

* **クイック返信の実装**
  通知からのクイック返信が可能です。
  <img width="481" height="247" alt="image" src="https://github.com/user-attachments/assets/c9024288-0e72-48ba-9c1f-52acb6e26c79" />


### 2. Linux デスクトップ環境への最適化
* **User-Agent の最適化**
  Microsoft Edge 相当の User-Agent を設定することで、Teams Web 側の「非対応ブラウザ警告」を回避します。
  
* **セッションの永続化**
  専用のセッションパーティション (`persist:teams`) を使用するため、アプリを再起動してもログイン状態が保持されます。
  
* **外部リンクの標準ブラウザ起動**
  チャット内の URL や会議招待リンクなどをクリックした際、Electron 内部ではなく OS 標準のデフォルトブラウザで開きます。
  
* **デフォルトメニューバーの非表示**
  File / Edit などの不必要なアプリケーションメニューを非表示にし、シンプルで洗練された UI を提供します。

### 3. セキュリティ & 堅牢性（多層防御）
* **コンテキスト分離 (Context Isolation)**
  メインプロセスとレンダラープロセスの安全な連携を実現。
  
* **強力なサニタイズ**
  分離ウィンドウへ DOM を転送する際、`<script>` や `<iframe>` などの危険なタグ、`onClick` などのイベントハンドラ属性、`javascript:` スキームを自動除去。`preload.js` と `notification-preload.js` の 2 段階（多層防御）で無効化を行います。
  
* **画像・アイコンのインライン化**
  blob URL の Base64 (data:) 変換処理や、SVG スプライト定義 (`<symbol>`) の同期埋め込みを行うことで、分離ウィンドウ側でもアイコンやアイコン画像が途切れることなく正確に表示されます。

---

## 📦 動作要件

* **OS**: Linux (Debian / Ubuntu / Fedora / Arch Linux など)
* **Node.js**: v18 以上推奨
* **npm** または **yarn**

---

## 🚀 使い方

### リポジトリのクローンと依存関係のインストール

```bash
git clone [https://github.com/your-username/teams-pwa-wrapper.git](https://github.com/your-username/teams-pwa-wrapper.git)
cd teams-pwa-wrapper
npm install
