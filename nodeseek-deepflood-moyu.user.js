// ==UserScript==
// @name         NodeSeek / DeepFlood Word 摸鱼版
// @namespace    https://codex.local/userscripts
// @version      2.6.0
// @description  隐藏头像，并把 NodeSeek / DeepFlood 伪装成 Microsoft Word 文档界面。
// @author       Codex
// @match        https://nodeseek.com/*
// @match        https://www.nodeseek.com/*
// @match        https://deepflood.com/*
// @match        https://www.deepflood.com/*
// @run-at       document-start
// @grant        GM_xmlhttpRequest
// @grant        unsafeWindow
// @connect      *
// @noframes
// ==/UserScript==

(() => {
  "use strict";

  /*
   * ===== Word 界面：三个脚本共用这一段，修改时三处保持一致 =====
   * 标题栏、选项卡、功能区和状态栏照 Word for Mac 画。窗口变窄时按 Word 的顺序逐级收缩：
   * 带 data-fit 的部件按数字从小到大收起（隐藏、只留图标、缩成小按钮，或整组折成一个按钮），
   * 直到这一行放得下，所以任何宽度下都不会溢出或互相遮挡。
   */
  const WORD_CHROME_CSS = `
    :root {
      --word-blue: #185abd;
      --word-ui-height: 148px;
      --word-status-height: 30px;
      --word-chrome-font: -apple-system, BlinkMacSystemFont, "PingFang SC", "Hiragino Sans GB",
        "Segoe UI", "Microsoft YaHei", sans-serif;
    }

    html.codex-word-ribbon-hidden {
      --word-ui-height: 38px;
      --word-status-height: 0px;
    }

    #codex-word-ui,
    #codex-word-status {
      position: fixed;
      z-index: 2147483646;
      right: 0;
      left: 0;
      box-sizing: border-box;
      margin: 0;
      color: #242424;
      font: 13px/1.2 var(--word-chrome-font);
      letter-spacing: normal;
      text-align: left;
      text-transform: none;
      -webkit-font-smoothing: antialiased;
      user-select: none;
    }

    #codex-word-ui *,
    #codex-word-status * {
      box-sizing: border-box;
    }

    #codex-word-ui :is(a, button),
    #codex-word-status :is(a, button) {
      margin: 0;
      color: inherit;
      font: inherit;
      letter-spacing: normal;
      text-decoration: none;
      text-transform: none;
      box-shadow: none;
    }

    #codex-word-ui svg,
    #codex-word-status svg {
      display: block;
      flex: none;
      width: 20px;
      height: 20px;
      overflow: visible;
      fill: none;
      stroke: currentColor;
      stroke-width: 1.25;
      stroke-linecap: round;
      stroke-linejoin: round;
    }

    #codex-word-ui svg text,
    #codex-word-status svg text {
      font-family: var(--word-chrome-font);
      fill: currentColor;
      stroke: none;
    }

    #codex-word-ui svg .is-accent {
      fill: #2f7bd6;
    }

    #codex-word-ui svg .is-card {
      fill: #fff;
    }

    #codex-word-ui {
      top: 0;
      height: var(--word-ui-height);
      overflow: hidden;
      background: #f5f5f5;
      transition: height 180ms ease;
    }

    .codex-word-titlebar {
      position: relative;
      display: flex;
      align-items: center;
      gap: 12px;
      height: 38px;
      padding: 0 10px 0 14px;
      overflow: hidden;
      color: #fff;
      background: var(--word-blue);
    }

    .codex-word-title-left {
      display: flex;
      flex: 0 1 auto;
      align-items: center;
      gap: 1px;
      min-width: 0;
      overflow: hidden;
    }

    .codex-word-title-right {
      display: flex;
      flex: none;
      align-items: center;
      gap: 6px;
      margin-left: auto;
    }

    .codex-word-traffic {
      display: flex;
      flex: none;
      gap: 8px;
      margin-right: 22px;
    }

    .codex-word-traffic i {
      width: 12px;
      height: 12px;
      border-radius: 50%;
      box-shadow: inset 0 0 0 0.5px rgb(0 0 0 / 18%);
    }

    .codex-word-traffic i:nth-child(1) { background: #ff5f57; }
    .codex-word-traffic i:nth-child(2) { background: #febc2e; }
    .codex-word-traffic i:nth-child(3) { background: #28c840; }

    .codex-word-autosave {
      display: flex;
      flex: none;
      align-items: center;
      gap: 6px;
      height: 28px;
      margin: 0 2px 0 -6px;
      padding: 0 6px;
      border-radius: 6px;
      font-size: 12px;
      font-weight: 600;
      white-space: nowrap;
      cursor: default;
    }

    .codex-word-switch {
      display: block;
      width: 30px;
      height: 17px;
      padding: 2px;
      border-radius: 999px;
      background: rgb(255 255 255 / 92%);
      transition: background-color 150ms ease;
    }

    .codex-word-switch::before {
      display: block;
      width: 13px;
      height: 13px;
      content: "";
      border-radius: 50%;
      background: #fff;
      box-shadow: 0 0 0 1px rgb(0 0 0 / 22%), 0 1px 1px rgb(0 0 0 / 18%);
      transition: transform 150ms ease, background-color 150ms ease;
    }

    /* 自动保存打开：圆点移到右边；蓝色标题栏上是白底蓝点，深色标题栏上是蓝底白点（见深色模式）。 */
    .codex-word-autosave.is-on .codex-word-switch {
      background: #fff;
    }

    .codex-word-autosave.is-on .codex-word-switch::before {
      background: var(--word-blue);
      box-shadow: 0 1px 1px rgb(0 0 0 / 18%);
      transform: translateX(13px);
    }

    :is(.codex-word-tb-btn, .codex-word-tb-split) {
      display: inline-flex;
      flex: none;
      align-items: center;
      justify-content: center;
      height: 28px;
      border-radius: 6px;
    }

    .codex-word-tb-btn {
      width: 28px;
    }

    .codex-word-tb-split {
      padding: 0 1px 0 4px;
    }

    #codex-word-ui .codex-word-tb-split .codex-word-caret svg {
      width: 11px;
      height: 11px;
    }

    :is(.codex-word-autosave, .codex-word-tb-btn, .codex-word-tb-split, .codex-word-doc-title, .codex-word-pill-edit, .codex-word-round):hover {
      background: rgb(255 255 255 / 14%);
    }

    :is(.codex-word-tb-btn, .codex-word-tb-split).is-disabled {
      opacity: 0.5;
    }

    .codex-word-overflow {
      display: none;
    }

    .codex-word-title-left:has(.is-folded) .codex-word-overflow,
    .codex-word-tabs:has(.is-folded) .codex-word-overflow {
      display: inline-flex;
    }

    .codex-word-doc-title {
      position: absolute;
      top: 50%;
      left: 50%;
      max-width: 36%;
      overflow: hidden;
      padding: 4px 10px;
      border: 0;
      border-radius: 6px;
      background: transparent;
      font-size: 13px;
      font-weight: 600;
      white-space: nowrap;
      text-overflow: ellipsis;
      cursor: default;
      transform: translate(-50%, -50%);
    }

    .codex-word-pill {
      display: inline-flex;
      flex: none;
      align-items: center;
      gap: 6px;
      height: 28px;
      padding: 0 9px 0 11px;
      border-radius: 999px;
      font-size: 13px;
      font-weight: 600;
      white-space: nowrap;
    }

    #codex-word-ui .codex-word-pill svg {
      width: 18px;
      height: 18px;
    }

    #codex-word-ui .codex-word-pill .codex-word-caret svg {
      width: 12px;
      height: 12px;
    }

    .codex-word-pill-edit {
      background: rgb(255 255 255 / 7%);
      box-shadow: inset 0 0 0 1px rgb(255 255 255 / 38%);
    }

    #codex-word-ui .codex-word-pill-share {
      border: 0;
      color: #183a70;
      background: #c9dcfb;
      cursor: default;
    }

    #codex-word-ui .codex-word-pill-share.is-share-ready {
      cursor: pointer;
    }

    #codex-word-ui .codex-word-pill-share.is-share-ready:hover {
      background: #d8e6fc;
    }

    .codex-word-round {
      display: inline-flex;
      flex: none;
      align-items: center;
      justify-content: center;
      width: 30px;
      height: 30px;
      border-radius: 50%;
      box-shadow: inset 0 0 0 1px rgb(255 255 255 / 38%);
    }

    .codex-word-tabs {
      display: flex;
      align-items: center;
      gap: 2px;
      height: 30px;
      padding: 0 8px;
      overflow: hidden;
    }

    .codex-word-tab {
      position: relative;
      display: inline-flex;
      flex: none;
      align-items: center;
      height: 26px;
      padding: 0 11px;
      border-radius: 6px;
      font-size: 13.5px;
      white-space: nowrap;
      cursor: default;
    }

    a.codex-word-tab {
      cursor: pointer;
    }

    .codex-word-tab:hover {
      background: #e8e8e8;
    }

    .codex-word-tab.is-active {
      font-weight: 600;
    }

    .codex-word-tab.is-active::after {
      position: absolute;
      right: 11px;
      bottom: 0;
      left: 11px;
      height: 3px;
      content: "";
      border-radius: 2px;
      background: var(--word-blue);
    }

    .codex-word-tabs .codex-word-overflow {
      flex: none;
      align-items: center;
      height: 26px;
      padding: 0 6px;
      color: #8a8a8a;
    }

    #codex-word-ui .codex-word-tabs .codex-word-overflow svg {
      width: 15px;
      height: 15px;
    }

    .codex-word-ribbon {
      height: 80px;
      padding: 1px 8px 3px;
    }

    .codex-word-card {
      display: flex;
      align-items: stretch;
      height: 100%;
      padding: 0 4px;
      overflow: hidden;
      border-radius: 10px;
      background: #fff;
      box-shadow: 0 0 0 0.5px rgb(0 0 0 / 7%), 0 1px 3px rgb(0 0 0 / 10%);
      scrollbar-width: none;
    }

    .codex-word-card.is-overflowing {
      overflow-x: auto;
    }

    .codex-word-group {
      position: relative;
      display: flex;
      flex: none;
      align-items: center;
      gap: 2px;
      padding: 0 7px;
    }

    .codex-word-group:not(.is-first)::before {
      position: absolute;
      top: 10px;
      bottom: 10px;
      left: 0;
      width: 1px;
      content: "";
      background: #e1e1e1;
    }

    .codex-word-more {
      display: none;
      flex: none;
      align-items: center;
      margin-left: auto;
      padding: 0 2px 0 6px;
      color: #9a9a9a;
    }

    .codex-word-card:has(.is-trailing.is-folded) .codex-word-more {
      display: flex;
    }

    #codex-word-ui .codex-word-more svg {
      width: 10px;
      height: 10px;
    }

    .codex-word-actions-group:has(#codex-word-actions:empty) {
      display: none;
    }

    #codex-word-actions {
      display: flex;
      align-items: center;
      gap: 2px;
    }

    .codex-word-stack {
      display: flex;
      flex-direction: column;
      justify-content: center;
      gap: 6px;
    }

    .codex-word-stack.is-mini {
      gap: 0;
    }

    .codex-word-line {
      display: flex;
      align-items: center;
      gap: 1px;
    }

    .codex-word-sep {
      flex: none;
      width: 1px;
      height: 18px;
      margin: 0 5px;
      background: #e1e1e1;
    }

    .codex-word-btn {
      display: inline-flex;
      flex: none;
      align-items: center;
      justify-content: center;
      min-width: 26px;
      height: 26px;
      padding: 0 3px;
      border-radius: 5px;
      color: #424242;
    }

    .codex-word-stack.is-mini .codex-word-btn {
      min-width: 24px;
      height: 22px;
    }

    #codex-word-ui .codex-word-stack.is-mini svg {
      width: 17px;
      height: 17px;
    }

    #codex-word-ui .codex-word-caret svg {
      width: 9px;
      height: 9px;
      stroke-width: 2;
    }

    #codex-word-ui .codex-word-btn .codex-word-caret svg {
      margin-left: 1px;
    }

    .codex-word-btn.is-on {
      background: #e6e6e6;
    }

    .codex-word-btn.is-disabled {
      opacity: 0.38;
    }

    :is(.codex-word-btn, .codex-word-big):hover {
      background: #f0f0f0;
    }

    .codex-word-glyph {
      display: inline-block;
      min-width: 12px;
      font-size: 15px;
      line-height: 1;
      text-align: center;
    }

    .codex-word-glyph sub,
    .codex-word-glyph sup {
      color: #2f7bd6;
      font-size: 9px;
      line-height: 0;
    }

    .codex-word-combo {
      display: inline-flex;
      flex: none;
      align-items: center;
      justify-content: space-between;
      gap: 4px;
      height: 26px;
      margin-right: 3px;
      padding: 0 4px 0 8px;
      border: 1px solid #c6c6c6;
      border-radius: 5px;
      background: #fff;
      font-size: 13px;
      white-space: nowrap;
    }

    #codex-word-ui .codex-word-combo .codex-word-caret svg {
      width: 11px;
      height: 11px;
    }

    .codex-word-big {
      display: inline-flex;
      flex: none;
      flex-direction: column;
      align-items: center;
      gap: 4px;
      min-width: 40px;
      height: 66px;
      padding: 6px 4px 2px;
      border: 0;
      border-radius: 6px;
      background: transparent;
      color: #3b3b3b;
      font-size: 11.5px;
      line-height: 1.2;
      text-align: center;
      white-space: nowrap;
      cursor: default;
    }

    .codex-word-big-top {
      position: relative;
      display: flex;
      align-items: center;
    }

    .codex-word-big-top .codex-word-caret {
      position: absolute;
      left: 100%;
      margin-left: 1px;
    }

    .codex-word-big.has-caret {
      padding-right: 14px;
    }

    #codex-word-ui .codex-word-big svg {
      width: 32px;
      height: 32px;
      stroke-width: 1.35;
    }

    #codex-word-ui .codex-word-big .codex-word-caret svg {
      width: 9px;
      height: 9px;
      stroke-width: 2;
    }

    .codex-word-big .codex-word-label {
      color: #242424;
    }

    .codex-word-cmd {
      cursor: pointer;
    }

    .codex-word-cmd:disabled {
      opacity: 0.4;
      cursor: default;
    }

    .codex-word-fold {
      display: none;
    }

    /* 逐级收缩：普通部件直接隐藏；icon 只留图标；fold 整组折成一个按钮；small 论坛操作改成三行小按钮。 */
    :is(#codex-word-ui, #codex-word-status) [data-fit]:not([data-fit-mode]).is-folded,
    :is(#codex-word-ui, #codex-word-status) .is-fit-hidden {
      display: none !important;
    }

    [data-fit-mode="icon"].is-folded .codex-word-label {
      display: none;
    }

    [data-fit-mode="fold"].is-folded > :not(.codex-word-fold) {
      display: none;
    }

    [data-fit-mode="fold"].is-folded > .codex-word-fold {
      display: inline-flex;
    }

    [data-fit-mode="small"].is-folded #codex-word-actions {
      display: grid;
      grid-template-rows: repeat(3, 22px);
      grid-auto-flow: column;
      gap: 0 2px;
      align-content: center;
    }

    [data-fit-mode="small"].is-folded .codex-word-cmd {
      flex-direction: row;
      justify-content: flex-start;
      gap: 5px;
      min-width: 0;
      height: 22px;
      padding: 0 6px 0 3px;
      border-radius: 4px;
      font-size: 12px;
    }

    #codex-word-ui [data-fit-mode="small"].is-folded .codex-word-cmd svg {
      width: 17px;
      height: 17px;
    }

    #codex-word-status {
      bottom: 0;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 18px;
      height: 30px;
      padding: 0 14px 0 22px;
      overflow: hidden;
      color: #616161;
      background: #f7f7f7;
      border-top: 1px solid #d6d6d6;
      font-size: 12px;
      transition: opacity 140ms ease, transform 180ms ease;
    }

    .codex-word-status-side {
      display: flex;
      flex: none;
      align-items: center;
      gap: 18px;
      white-space: nowrap;
    }

    .codex-word-status-side:last-child {
      margin-left: auto;
    }

    .codex-word-status-item {
      display: inline-flex;
      flex: none;
      align-items: center;
      gap: 6px;
    }

    #codex-word-status .codex-word-status-side svg {
      width: 17px;
      height: 17px;
    }

    .codex-word-views {
      display: flex;
      gap: 4px;
    }

    .codex-word-view {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 30px;
      height: 22px;
      border-radius: 4px;
    }

    .codex-word-view.is-active {
      color: #2b2b2b;
      background: #c4c4c4;
    }

    .codex-word-zoom {
      display: flex;
      flex: none;
      align-items: center;
      gap: 8px;
      font-size: 15px;
    }

    .codex-word-slider {
      position: relative;
      width: 96px;
      height: 3px;
      border-radius: 2px;
      background: #b0b0b0;
    }

    .codex-word-slider::after {
      position: absolute;
      top: 50%;
      left: 50%;
      width: 20px;
      height: 13px;
      content: "";
      border-radius: 7px;
      background: #fff;
      box-shadow: 0 0 0 0.5px rgb(0 0 0 / 22%), 0 1px 2px rgb(0 0 0 / 22%);
      transform: translate(-50%, -50%);
    }

    :is(.codex-word-tabs, .codex-word-ribbon) {
      transition: opacity 140ms ease, transform 180ms ease;
    }

    html.codex-word-ribbon-hidden :is(.codex-word-tabs, .codex-word-ribbon) {
      opacity: 0;
      transform: translateY(-6px);
      pointer-events: none;
    }

    html.codex-word-ribbon-hidden #codex-word-status {
      opacity: 0;
      transform: translateY(100%);
      pointer-events: none;
    }

    html.codex-word-dark #codex-word-ui {
      color: #e4e4e4;
      background: #1f1f1f;
    }

    html.codex-word-dark .codex-word-titlebar {
      background: #2b2b2b;
    }

    html.codex-word-dark #codex-word-ui .codex-word-pill-share {
      color: #0f2a55;
      background: #a8c7f7;
    }

    html.codex-word-dark #codex-word-ui .codex-word-pill-share.is-share-ready:hover {
      background: #bbd4fa;
    }

    html.codex-word-dark .codex-word-autosave.is-on .codex-word-switch {
      background: #5b9cf0;
    }

    html.codex-word-dark .codex-word-autosave.is-on .codex-word-switch::before {
      background: #fff;
    }

    html.codex-word-dark .codex-word-tab:hover,
    html.codex-word-dark :is(.codex-word-btn, .codex-word-big):hover {
      background: #3a3a3a;
    }

    html.codex-word-dark .codex-word-tab.is-active::after {
      background: #5b9cf0;
    }

    html.codex-word-dark .codex-word-card {
      background: #2c2c2c;
      box-shadow: 0 0 0 0.5px rgb(255 255 255 / 9%), 0 1px 3px rgb(0 0 0 / 45%);
    }

    html.codex-word-dark :is(.codex-word-btn, .codex-word-big, .codex-word-big .codex-word-label) {
      color: #dcdcdc;
    }

    html.codex-word-dark .codex-word-btn.is-on {
      background: #474747;
    }

    html.codex-word-dark .codex-word-combo {
      color: #e4e4e4;
      background: #1f1f1f;
      border-color: #555;
    }

    html.codex-word-dark :is(.codex-word-group:not(.is-first)::before, .codex-word-sep) {
      background: #454545;
    }

    html.codex-word-dark #codex-word-ui svg .is-card {
      fill: #2c2c2c;
    }

    html.codex-word-dark #codex-word-status {
      color: #b4b4b4;
      background: #1f1f1f;
      border-color: #353535;
    }

    html.codex-word-dark .codex-word-view.is-active {
      color: #fff;
      background: #4a4a4a;
    }

    html.codex-word-dark .codex-word-slider {
      background: #666;
    }

    @media print {
      #codex-word-ui,
      #codex-word-status,
      #codex-word-share-modal {
        display: none !important;
      }
    }

    html.codex-word-share-open {
      overflow: hidden !important;
    }

    #codex-word-share-modal {
      position: fixed;
      z-index: 2147483647;
      top: var(--word-ui-height);
      right: 0;
      bottom: var(--word-status-height);
      left: 0;
      display: flex;
      flex-direction: column;
      background: rgb(15 23 42 / 58%);
      backdrop-filter: blur(4px);
      color: #242424;
      font: 13px/1.4 var(--word-chrome-font);
      -webkit-font-smoothing: antialiased;
    }

    #codex-word-share-modal *,
    #codex-word-share-modal *::before,
    #codex-word-share-modal *::after {
      box-sizing: border-box;
    }

    .codex-share-bar {
      display: flex;
      flex: none;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px 12px;
      padding: 10px 16px;
      background: #ffffff;
      border-bottom: 1px solid #d6d6d6;
      box-shadow: 0 1px 4px rgb(0 0 0 / 8%);
    }

    .codex-share-controls,
    .codex-share-actions {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
    }

    .codex-share-group {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 2px;
      border: 1px solid #d4d4d4;
      border-radius: 7px;
      background: #f5f5f5;
    }

    .codex-share-group-label {
      padding: 0 5px;
      font-size: 12px;
      font-weight: 600;
      color: #616161;
    }

    .codex-share-opt {
      margin: 0;
      padding: 4px 9px;
      border: 0;
      border-radius: 5px;
      background: transparent;
      color: #424242;
      font: 12px/1.2 var(--word-chrome-font);
      cursor: pointer;
    }

    .codex-share-opt:hover {
      background: #e8e8e8;
    }

    .codex-share-opt.is-on {
      background: #185abd;
      color: #ffffff;
      font-weight: 600;
    }

    .codex-share-status {
      padding: 4px 10px;
      border-radius: 999px;
      background: #eef4fd;
      color: #185abd;
      font-size: 12px;
      white-space: nowrap;
    }

    .codex-share-status.is-error {
      background: #fdecec;
      color: #b91c1c;
    }

    .codex-share-btn {
      margin: 0;
      padding: 6px 13px;
      border: 1px solid #c6c6c6;
      border-radius: 6px;
      background: #ffffff;
      color: #242424;
      font: 600 12.5px/1.2 var(--word-chrome-font);
      cursor: pointer;
    }

    .codex-share-btn:hover:not(:disabled) {
      background: #f2f2f2;
    }

    .codex-share-btn.is-primary {
      border-color: #185abd;
      background: #185abd;
      color: #ffffff;
    }

    .codex-share-btn.is-primary:hover:not(:disabled) {
      background: #144ca1;
    }

    .codex-share-btn:disabled {
      opacity: 0.55;
      cursor: wait;
    }

    .codex-share-close {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 30px;
      height: 30px;
      margin: 0;
      padding: 0;
      border: 1px solid #d4d4d4;
      border-radius: 6px;
      background: transparent;
      color: #424242;
      font: 18px/1 var(--word-chrome-font);
      cursor: pointer;
    }

    .codex-share-close:hover {
      background: #f0f0f0;
    }

    .codex-share-stage {
      flex: 1 1 auto;
      min-height: 0;
      overflow: auto;
      padding: 20px;
      display: flex;
      justify-content: center;
      align-items: flex-start;
    }

    .codex-share-frame {
      flex: none;
      border-radius: 8px;
      overflow: hidden;
      box-shadow: 0 12px 38px rgb(0 0 0 / 34%);
    }

    .codex-share-msg {
      width: min(560px, 100%);
      margin: 40px auto;
      padding: 22px 24px;
      border-radius: 10px;
      background: #ffffff;
      border: 1px solid #d4d4d4;
      color: #242424;
      text-align: center;
      font-size: 14px;
    }

    html.codex-word-dark #codex-word-share-modal {
      color: #e4e4e4;
    }

    html.codex-word-dark .codex-share-bar {
      background: #252526;
      border-bottom-color: #3a3a3a;
    }

    html.codex-word-dark .codex-share-group {
      background: #1f1f1f;
      border-color: #454545;
    }

    html.codex-word-dark .codex-share-group-label {
      color: #b4b4b4;
    }

    html.codex-word-dark .codex-share-opt {
      color: #dcdcdc;
    }

    html.codex-word-dark .codex-share-opt:hover {
      background: #333333;
    }

    html.codex-word-dark .codex-share-opt.is-on {
      background: #5b9cf0;
      color: #0f172a;
    }

    html.codex-word-dark .codex-share-status {
      background: rgb(91 156 240 / 16%);
      color: #93c5fd;
    }

    html.codex-word-dark .codex-share-status.is-error {
      background: rgb(239 68 68 / 18%);
      color: #fca5a5;
    }

    html.codex-word-dark .codex-share-btn {
      background: #333333;
      border-color: #555555;
      color: #f3f3f3;
    }

    html.codex-word-dark .codex-share-btn:hover:not(:disabled) {
      background: #3f3f46;
    }

    html.codex-word-dark .codex-share-btn.is-primary {
      background: #5b9cf0;
      border-color: #5b9cf0;
      color: #0f172a;
    }

    html.codex-word-dark .codex-share-btn.is-primary:hover:not(:disabled) {
      background: #7ab0f5;
    }

    html.codex-word-dark .codex-share-close {
      border-color: #555555;
      color: #e4e4e4;
    }

    html.codex-word-dark .codex-share-close:hover {
      background: #3a3a3a;
    }

    html.codex-word-dark .codex-share-msg {
      background: #252526;
      border-color: #454545;
      color: #f3f3f3;
    }

    @media (prefers-reduced-motion: reduce) {
      #codex-word-ui,
      #codex-word-status,
      .codex-word-tabs,
      .codex-word-ribbon,
      .codex-word-switch,
      .codex-word-switch::before {
        transition: none !important;
      }
    }
  `;

  const wordSvg = (body, box = 20) =>
    `<svg viewBox="0 0 ${box} ${box}" aria-hidden="true" focusable="false">${body}</svg>`;
  const wordText = (x, y, size, text, extra = "") =>
    `<text x="${x}" y="${y}" font-size="${size}" ${extra}>${text}</text>`;
  const wordLines = (x1, x2, ys) => ys.map((y) => `M${x1} ${y}H${x2}`).join("");

  const WORD_ICONS = {
    caret: wordSvg('<path d="M6 8l4 4 4-4"/>'),
    chevrons: wordSvg('<path d="M5 6l4 4-4 4M10.5 6l4 4-4 4"/>'),
    arrowRight: wordSvg('<path d="M7 4.5l7 5.5-7 5.5z" fill="currentColor" stroke="none"/>'),
    home: wordSvg('<path d="M3.75 9.25 10 3.75l6.25 5.5"/><path d="M5.25 8v8.25h3.5v-4.5h2.5v4.5h3.5V8"/>'),
    save: wordSvg(
      '<path d="M4.25 3.75h9.5l2.5 2.5v10H4.25z"/><path d="M6.75 3.75v3.5h5.5v-3.5"/><path d="M6.75 16.25v-5h6.5v5"/>',
    ),
    undo: wordSvg('<path d="M7.75 4.75 4.5 8l3.25 3.25"/><path d="M5 8h6.5a4.25 4.25 0 0 1 0 8.5H9"/>'),
    redo: wordSvg('<path d="M16 10a6 6 0 1 1-1.76-4.24"/><path d="M14.6 2.9v3.2h-3.2"/>'),
    print: wordSvg(
      '<path d="M6.25 7V3.75h7.5V7"/><rect x="3.75" y="7" width="12.5" height="6.5" rx="1.5"/><path d="M6.25 11.25h7.5v5h-7.5z"/>',
    ),
    more: wordSvg(
      '<g fill="currentColor" stroke="none"><circle cx="4.5" cy="10" r="1.2"/><circle cx="10" cy="10" r="1.2"/><circle cx="15.5" cy="10" r="1.2"/></g>',
    ),
    comment: wordSvg(
      '<path d="M3.75 5.25a1.5 1.5 0 0 1 1.5-1.5h9.5a1.5 1.5 0 0 1 1.5 1.5v6.5a1.5 1.5 0 0 1-1.5 1.5H9.5l-3.75 3v-3h-.5a1.5 1.5 0 0 1-1.5-1.5z"/>',
    ),
    pencil: wordSvg('<path d="M12.75 4.25l3 3-8.5 8.5H4.25v-3z"/><path d="M11 6l3 3"/>'),
    share: wordSvg(
      '<path d="M9 4.25H5.75a1.5 1.5 0 0 0-1.5 1.5v8.5a1.5 1.5 0 0 0 1.5 1.5h8.5a1.5 1.5 0 0 0 1.5-1.5V11"/><path d="M12 3.75h4.25V8"/><path d="M16.25 3.75 10 10"/>',
    ),
    search: wordSvg('<circle cx="8.75" cy="8.75" r="5"/><path d="m12.5 12.5 3.75 3.75"/>'),
    paste: wordSvg(
      '<rect x="4.5" y="6.5" width="16" height="21" rx="2" stroke="#b86f2c" fill="#f9dcb8"/><rect x="9" y="4" width="7" height="4.5" rx="1.2" class="is-card"/><rect x="13" y="12.5" width="13.5" height="16" rx="1.5" class="is-card"/>',
      32,
    ),
    cut: wordSvg('<circle cx="6" cy="14.5" r="2.25"/><circle cx="14" cy="14.5" r="2.25"/><path d="M7.4 12.7 13.5 3.5M12.6 12.7 6.5 3.5"/>'),
    copy: wordSvg('<rect x="7.25" y="6.25" width="9" height="11" rx="1"/><path d="M4.75 13.5V4.25a1 1 0 0 1 1-1h7"/>'),
    painter: wordSvg(
      '<rect x="3.5" y="3.5" width="10.5" height="4.5" rx="1" stroke="#c77a2e" fill="#f3c48f"/><path d="M14 5.75h2.25v4.5H9.75v2.25"/><rect x="8.5" y="12.5" width="2.5" height="5" rx=".8" fill="currentColor" stroke="none"/>',
    ),
    grow: wordSvg(`${wordText(2, 16.5, 15, "A")}<path d="M13.5 6.5 15.5 4.5 17.5 6.5"/>`),
    shrink: wordSvg(`${wordText(3, 16.5, 12, "A")}<path d="M13.5 4.5 15.5 6.5 17.5 4.5"/>`),
    clear: wordSvg(
      `${wordText(2, 14.5, 14, "A")}<path d="M10.5 15.5 15 11l3 3-2.5 2.5h-3z" stroke="#a2479d" fill="#e9b3e6"/>`,
    ),
    phonetic: wordSvg(`${wordText(7, 6.5, 6.5, "abc")}${wordText(4.5, 18, 12.5, "A", 'class="is-accent"')}`),
    charBorder: wordSvg(`<rect x="3" y="3" width="14" height="14" rx=".5"/>${wordText(5.9, 14.8, 11.5, "A")}`),
    effects: wordSvg(wordText(3.5, 16.5, 16, "A", 'font-weight="700" style="fill:#fff;stroke:#2f7bd6;stroke-width:.9"')),
    highlight: wordSvg(
      '<path d="M6.5 12.5 12.75 4.5l2.5 2-6.25 8H6.5z"/><path d="M11.25 6.25l2.5 2"/><rect x="3" y="16" width="14" height="2.5" rx=".5" fill="#fff200" stroke="none"/>',
    ),
    fontColor: wordSvg(`${wordText(4.3, 14.2, 13.5, "A")}<rect x="3" y="16" width="14" height="2.5" rx=".5" fill="#e3222b" stroke="none"/>`),
    shading: wordSvg(`<rect x="3" y="3" width="14" height="14" fill="#c9c9c9" stroke="none"/>${wordText(5.7, 14.8, 11.5, "A")}`),
    enclosed: wordSvg(`<circle cx="10" cy="10" r="7.25"/>${wordText(5.4, 13.6, 9.5, "字")}`),
    bullets: wordSvg(
      `<g class="is-accent" stroke="none"><circle cx="4.5" cy="5" r="1.4"/><circle cx="4.5" cy="10" r="1.4"/><circle cx="4.5" cy="15" r="1.4"/></g><path d="${wordLines(8.5, 17, [5, 10, 15])}"/>`,
    ),
    numbering: wordSvg(
      `${wordText(2.4, 7, 5.5, "1", 'class="is-accent"')}${wordText(2.4, 12, 5.5, "2", 'class="is-accent"')}${wordText(2.4, 17, 5.5, "3", 'class="is-accent"')}<path d="${wordLines(8.5, 17, [5, 10, 15])}"/>`,
    ),
    multilevel: wordSvg(
      `${wordText(2.4, 7, 5.5, "1", 'class="is-accent"')}${wordText(5, 12, 5.5, "a", 'class="is-accent"')}${wordText(7.6, 17, 5.5, "i", 'class="is-accent"')}<path d="M7 5h10M10 10h7M11.5 15H17"/>`,
    ),
    outdent: wordSvg('<path d="M9 5h8M9 10h8M9 15h8M3 5h3M3 15h3"/><path d="M6 7.75 3.5 10 6 12.25" stroke="#2f7bd6"/>'),
    indent: wordSvg('<path d="M9 5h8M9 10h8M9 15h8M3 5h3M3 15h3"/><path d="M3.5 7.75 6 10l-2.5 2.25" stroke="#2f7bd6"/>'),
    cjk: wordSvg(`<path d="M3 4.5h14M5 3 3 4.5 5 6M15 3l2 1.5L15 6" stroke="#2f7bd6"/>${wordText(4.5, 18, 13, "A")}`),
    sort: wordSvg(
      `${wordText(2.5, 8.5, 7.5, "A", 'class="is-accent"')}${wordText(2.5, 17.5, 7.5, "Z")}<path d="M14 3.5v12.75M11.5 13.75 14 16.25l2.5-2.5"/>`,
    ),
    marks: wordSvg('<path d="M16.5 4v6H5"/><path d="M8 7 5 10l3 3"/><path d="M3 15.5h3.5M5.25 14l1.5 1.5-1.5 1.5" stroke="#2f7bd6"/>'),
    alignLeft: wordSvg('<path d="M3 4.5h14M3 8h9M3 11.5h14M3 15h9"/>'),
    alignCenter: wordSvg('<path d="M3 4.5h14M5.5 8h9M3 11.5h14M5.5 15h9"/>'),
    alignRight: wordSvg('<path d="M3 4.5h14M8 8h9M3 11.5h14M8 15h9"/>'),
    justify: wordSvg(`<path d="${wordLines(3, 17, [4.5, 8, 11.5, 15])}"/>`),
    distributed: wordSvg(
      `<path d="M3 3v14M17 3v14"/><path d="${wordLines(5.5, 14.5, [9.5, 12.5, 15.5])}"/><path d="M5.5 5.5h9M7 4 5.5 5.5 7 7M13 4l1.5 1.5L13 7" stroke="#2f7bd6"/>`,
    ),
    spacing: wordSvg(
      '<path d="M9 4.5h8M9 8h8M9 11.5h8M9 15h8"/><path d="M4.5 3.5v13M3 5.25l1.5-1.75L6 5.25M3 14.75l1.5 1.75L6 14.75" stroke="#2f7bd6"/>',
    ),
    fill: wordSvg(
      '<path d="M4 9.5 9.5 4l5.5 5.5-5.5 5.5z"/><path d="M4 9.5h11"/><path d="M16 12.25s1.5 1.8 1.5 2.8a1.5 1.5 0 0 1-3 0c0-1 1.5-2.8 1.5-2.8z" fill="#2f7bd6" stroke="none"/>',
    ),
    borders: wordSvg(
      '<path d="M3.5 3.5h13v13h-13zM3.5 10h13M10 3.5v13" stroke-dasharray="1.2 1.8"/><path d="M3 16.75h14" stroke-width="1.6"/>',
    ),
    styles: wordSvg(
      `${wordText(2, 25, 26, "A", 'font-weight="300"')}<path d="M29 7.5 17.5 21.5" stroke-width="1.6"/><path d="M17.5 21.5c-2.6-.6-4.6 1.1-4.4 3.3.1 1.2-.5 2.2-1.6 2.9 3.3.5 6.9-.8 7.4-3.4z" fill="#2f7bd6" stroke="#2f7bd6"/>`,
      32,
    ),
    stylePane: wordSvg(
      '<rect x="4.5" y="4.5" width="21" height="21" rx="2"/><path d="M28.5 12 18 24.5" stroke-width="1.6"/><path d="M18 24.5c-2.3-.4-4 1.2-3.8 3.1l-.1.9c2.6.5 5.6-.6 5.9-2.9z" fill="#2f7bd6" stroke="#2f7bd6"/>',
      32,
    ),
    dictate: wordSvg(
      '<rect x="12" y="4" width="8" height="15" rx="4" fill="#bcdcf6" stroke="#3b82d4"/><path d="M8.5 15a7.5 7.5 0 0 0 15 0M16 22.5V28"/>',
      32,
    ),
    addins: wordSvg(
      '<g stroke="#d96f55"><rect x="5.5" y="5.5" width="9.5" height="9.5"/><rect x="17" y="5.5" width="9.5" height="9.5"/><rect x="5.5" y="17" width="9.5" height="9.5"/><rect x="17" y="17" width="9.5" height="9.5"/></g>',
      32,
    ),
    editor: wordSvg(
      '<path d="M7.5 25.5 22 8.5l3.5 3L11 28.5H7.5z" stroke="#3b82d4" fill="#d6e7fb"/><path d="M13 27.5h14M17 23h10M21.5 18.5H27" stroke="#3b82d4"/>',
      32,
    ),
    fontGroup: wordSvg(wordText(5, 27, 30, "A", 'font-weight="300"'), 32),
    paragraphGroup: wordSvg(`<path d="${wordLines(4, 28, [8, 13, 18, 23])}"/>`, 32),
    compose: wordSvg(
      '<path d="M8.5 4.5h10l6 6v17h-16z"/><path d="M18.5 4.5v6h6"/><path d="M16.5 15v9M12 19.5h9" stroke="#2f7bd6" stroke-width="1.8"/>',
      32,
    ),
    like: wordSvg(
      '<path d="M16 26.5s-10-5.8-10-12.8a5.4 5.4 0 0 1 10-2.9 5.4 5.4 0 0 1 10 2.9c0 7-10 12.8-10 12.8z" stroke="#d13438" fill="#fbe3e4"/>',
      32,
    ),
    bookmark: wordSvg('<path d="M9.5 5h13v22l-6.5-4.75L9.5 27z" stroke="#2f7bd6" fill="#dcebfb"/>', 32),
    star: wordSvg(
      '<path d="m16 4.75 3.4 6.9 7.6 1.1-5.5 5.4 1.3 7.6L16 22.15l-6.8 3.6 1.3-7.6L5 12.75l7.6-1.1z" stroke="#c28a00" fill="#fdf0c2"/>',
      32,
    ),
    shareTopic: wordSvg(
      '<path d="M13 8.5H8a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-5"/><path d="M18 5.5h8v8M26 5.5 15 16.5" stroke="#2f7bd6" stroke-width="1.8"/>',
      32,
    ),
    reply: wordSvg(
      '<path d="M13 8.5 6 15.5l7 7" stroke="#2f7bd6" stroke-width="1.8"/><path d="M6.5 15.5H19a7 7 0 0 1 7 7V26"/>',
      32,
    ),
    quote: wordSvg(
      '<path d="M7 22v-5.5A7 7 0 0 1 14 9.5M7 22h5.5v-5.5H7M18.5 22v-5.5a7 7 0 0 1 7-7M18.5 22H24v-5.5h-5.5" stroke="#2f7bd6"/>',
      32,
    ),
    dislike: wordSvg(
      '<g transform="rotate(180 16 16)"><path d="M10.5 14v12.5H6V14z"/><path d="M10.5 14l5-8.5a2.2 2.2 0 0 1 3.8 2.1L17.75 12h6.5a2 2 0 0 1 2 2.3l-1.6 9.6a2 2 0 0 1-2 1.6H10.5" stroke="#5c6f8a" fill="#e4e9f0"/></g>',
      32,
    ),
    drumstick: wordSvg(
      '<path d="M19 5a8 8 0 0 1 6.6 12.5c-2.2 3.2-6.7 3.9-9.6 1.6L11.4 23.7l.3 1.7a2.2 2.2 0 1 1-2.7 2.7 2.2 2.2 0 1 1-2.5-3.5l1.7.3 4.6-4.6c-2.3-2.9-1.6-7.4 1.6-9.6A8 8 0 0 1 19 5z" stroke="#b86f2c" fill="#f6d7ae"/>',
      32,
    ),
    proofing: wordSvg(
      '<circle cx="7.5" cy="6.5" r="2.75"/><path d="M2.5 16.5c.4-3.2 2.4-5 5-5 1.1 0 2.1.3 2.9.9"/><path d="M11.5 16.75l.6-2.35 5-5 1.75 1.75-5 5z"/>',
    ),
    a11y: wordSvg(
      '<circle cx="9" cy="3.75" r="1.6"/><path d="M3.5 7 9 8.25 14.5 7M9 8.25v4.25L6.5 17.5M9 12.5l1.5 2.5"/><circle cx="14.75" cy="14.75" r="3.25" fill="currentColor" stroke="none"/><path d="m13.35 14.8.95.95 1.85-1.9" stroke="#f7f7f7"/>',
    ),
    focus: wordSvg('<path d="M11.5 3.5h5v5M16.5 3.5 11 9M8.5 16.5h-5v-5M3.5 16.5 9 11"/>'),
    printLayout: wordSvg(
      '<path d="M5 2.75h7l3.5 3.5v11H5z" fill="currentColor" stroke="none"/><path d="M7.5 9h5M7.5 11.5h5M7.5 14h3.5" stroke="#c4c4c4"/>',
    ),
    webLayout: wordSvg(
      '<circle cx="10" cy="10" r="7"/><path d="M3 10h14M10 3c1.9 2.1 2.8 4.4 2.8 7S11.9 14.9 10 17c-1.9-2.1-2.8-4.4-2.8-7S8.1 5.1 10 3z"/>',
    ),
    outline: wordSvg('<path d="M3.5 5.5h13M6.5 10h10M3.5 14.5h13"/>'),
    draft: wordSvg('<path d="M3.5 4h9M3.5 8h6M3.5 12h3.5"/><path d="M8.5 16.75l.5-2.5 6.75-6.75 2 2L11 16.25z"/>'),
  };

  const wordButton = (icon, title, extra = "") =>
    `<span class="codex-word-btn${extra}" title="${title}">${WORD_ICONS[icon]}</span>`;
  const wordDropdown = (icon, title, extra = "") =>
    `<span class="codex-word-btn${extra}" title="${title}">${WORD_ICONS[icon]}<span class="codex-word-caret">${WORD_ICONS.caret}</span></span>`;
  const wordBig = (icon, label, { caret = false, fold = false, attrs = "" } = {}) =>
    `<span class="codex-word-big${caret ? " has-caret" : ""}${fold ? " codex-word-fold" : ""}" title="${label.replace("<br>", "")}" ${attrs}><span class="codex-word-big-top">${WORD_ICONS[icon]}${caret ? `<span class="codex-word-caret">${WORD_ICONS.caret}</span>` : ""}</span><span class="codex-word-label">${label}</span></span>`;

  /* 功能区里的论坛操作：长成 Word 的大按钮（图标在上、文字在下），窄屏时缩成小按钮。 */
  const wordCommand = ({ icon, label, title = label, href }) => {
    const command = document.createElement(href ? "a" : "button");
    command.className = "codex-word-big codex-word-cmd";
    if (href) {
      command.href = href;
    } else {
      command.type = "button";
    }
    command.title = title;
    command.innerHTML = `${WORD_ICONS[icon] || ""}<span class="codex-word-label"></span>`;
    command.querySelector(".codex-word-label").textContent = label;
    return command;
  };

  /* 按 data-fit 的顺序逐级收缩，直到这一行不再溢出；实在放不下时这一行改为可横向滚动。 */
  const fitWordRow = (row, overflowing = () => row.scrollWidth > row.clientWidth + 1) => {
    const parts = [...row.querySelectorAll("[data-fit], [data-fit-hide]")];
    const levels = [
      ...new Set(parts.flatMap((part) => [part.dataset.fit, part.dataset.fitHide]).filter(Boolean).map(Number)),
    ].sort((a, b) => a - b);

    parts.forEach((part) => part.classList.remove("is-folded", "is-fit-hidden"));
    for (const level of levels) {
      if (!overflowing()) break;
      parts.forEach((part) => {
        if (Number(part.dataset.fit) === level) part.classList.add("is-folded");
        if (Number(part.dataset.fitHide) === level) part.classList.add("is-fit-hidden");
      });
    }

    const groups = [...row.children].filter((child) => child.classList.contains("codex-word-group"));
    const first = groups.find((group) => group.getClientRects().length > 0);
    groups.forEach((group) => group.classList.toggle("is-first", group === first));
    row.classList.toggle("is-overflowing", overflowing());
  };

  /* 标题栏另外要求居中的文档名不压到两侧按钮上。 */
  const titleOverflowing = (row) => () => {
    const left = row.querySelector(".codex-word-title-left");
    const right = row.querySelector(".codex-word-title-right");
    const title = row.querySelector(".codex-word-doc-title");
    if (left.scrollWidth > left.clientWidth + 1 || row.scrollWidth > row.clientWidth + 1) return true;
    if (!title.getClientRects().length) return false;
    const box = title.getBoundingClientRect();
    return box.left < left.getBoundingClientRect().right + 12 || box.right > right.getBoundingClientRect().left - 12;
  };

  const createWordChrome = ({ home = "/", insert = home, onToggle, onShare } = {}) => {
    const I = WORD_ICONS;
    const tabs = ["绘图", "设计", "布局", "引用", "邮件", "审阅", "视图"]
      .map((name, index, all) => `<span class="codex-word-tab" data-fit="${all.length - index}">${name}</span>`)
      .join("");

    document.body.insertAdjacentHTML(
      "afterbegin",
      `
        <div id="codex-word-ui" role="banner" aria-label="Word 摸鱼导航">
          <div class="codex-word-titlebar">
            <div class="codex-word-title-left" aria-hidden="true">
              <span class="codex-word-traffic"><i></i><i></i><i></i></span>
              <span class="codex-word-autosave" data-fit="22"><span class="codex-word-label">自动保存</span><i class="codex-word-switch"></i></span>
              <span class="codex-word-tb-btn" title="主页" data-fit="20">${I.home}</span>
              <span class="codex-word-tb-btn" title="保存" data-fit="18">${I.save}</span>
              <span class="codex-word-tb-split is-disabled" title="撤消" data-fit="16">${I.undo}<span class="codex-word-caret">${I.caret}</span></span>
              <span class="codex-word-tb-btn is-disabled" title="无法重复" data-fit="14">${I.redo}</span>
              <span class="codex-word-tb-btn" title="打印" data-fit="12">${I.print}</span>
              <span class="codex-word-tb-btn" title="自定义快速访问工具栏" data-fit="10">${I.more}</span>
              <span class="codex-word-tb-btn codex-word-overflow" title="更多命令">${I.chevrons}</span>
            </div>
            <button class="codex-word-doc-title" type="button" title="收起或展开功能区" data-fit="5">工作记录</button>
            <div class="codex-word-title-right">
              <span class="codex-word-tb-btn" title="批注" data-fit="34" aria-hidden="true">${I.comment}</span>
              <span class="codex-word-pill codex-word-pill-edit" title="编辑" data-fit="30" data-fit-mode="icon" data-fit-hide="36" aria-hidden="true">${I.pencil}<span class="codex-word-label">编辑</span><span class="codex-word-caret">${I.caret}</span></span>
              <button class="codex-word-pill codex-word-pill-share" type="button" title="共享" aria-disabled="true" data-fit="32" data-fit-mode="icon">${I.share}<span class="codex-word-label">共享</span><span class="codex-word-caret">${I.caret}</span></button>
              <span class="codex-word-round" title="搜索 (Cmd + Ctrl + U)" aria-hidden="true">${I.search}</span>
            </div>
          </div>
          <nav class="codex-word-tabs" aria-label="功能区选项卡">
            <a class="codex-word-tab is-active" href="${home}">开始</a>
            <a class="codex-word-tab" href="${insert}">插入</a>
            ${tabs}
            <span class="codex-word-overflow" aria-hidden="true">${I.chevrons}</span>
          </nav>
          <div class="codex-word-ribbon">
            <div class="codex-word-card">
              <div class="codex-word-group" data-fit-hide="48" aria-hidden="true">
                ${wordBig("paste", "粘贴", { caret: true })}
                <span class="codex-word-stack is-mini" data-fit="46">
                  ${wordButton("cut", "剪切", " is-disabled")}
                  ${wordButton("copy", "复制", " is-disabled")}
                  ${wordButton("painter", "格式刷")}
                </span>
              </div>
              <div class="codex-word-group" data-fit="14" data-fit-mode="fold" data-fit-hide="44" aria-hidden="true">
                <div class="codex-word-stack">
                  <div class="codex-word-line">
                    <span class="codex-word-combo" style="width: 104px">等线 (正文)<span class="codex-word-caret">${I.caret}</span></span>
                    <span class="codex-word-combo" style="width: 54px">11<span class="codex-word-caret">${I.caret}</span></span>
                    ${wordButton("grow", "增大字体")}${wordButton("shrink", "缩小字体")}
                    <span class="codex-word-sep"></span>
                    <span class="codex-word-btn" title="更改大小写"><span class="codex-word-glyph">Aa</span><span class="codex-word-caret">${I.caret}</span></span>
                    <span class="codex-word-sep"></span>
                    ${wordButton("clear", "清除格式")}${wordButton("phonetic", "拼音指南")}${wordButton("charBorder", "字符边框")}
                  </div>
                  <div class="codex-word-line">
                    <span class="codex-word-btn" title="加粗"><b class="codex-word-glyph">B</b></span>
                    <span class="codex-word-btn" title="倾斜"><i class="codex-word-glyph" style="font-family: Georgia, serif">I</i></span>
                    <span class="codex-word-btn" title="下划线"><u class="codex-word-glyph">U</u><span class="codex-word-caret">${I.caret}</span></span>
                    <span class="codex-word-btn" title="删除线"><s class="codex-word-glyph">ab</s></span>
                    <span class="codex-word-btn" title="下标"><span class="codex-word-glyph">x<sub>2</sub></span></span>
                    <span class="codex-word-btn" title="上标"><span class="codex-word-glyph">x<sup>2</sup></span></span>
                    <span class="codex-word-sep"></span>
                    ${wordDropdown("effects", "文本效果")}${wordDropdown("highlight", "文本突出显示颜色")}${wordDropdown("fontColor", "字体颜色")}
                    ${wordButton("shading", "字符底纹")}${wordButton("enclosed", "带圈字符")}
                  </div>
                </div>
                ${wordBig("fontGroup", "字体", { caret: true, fold: true })}
              </div>
              <div class="codex-word-group" data-fit="12" data-fit-mode="fold" data-fit-hide="42" aria-hidden="true">
                <div class="codex-word-stack">
                  <div class="codex-word-line">
                    ${wordDropdown("bullets", "项目符号")}${wordDropdown("numbering", "编号")}${wordDropdown("multilevel", "多级列表")}
                    <span class="codex-word-sep"></span>
                    ${wordButton("outdent", "减少缩进量")}${wordButton("indent", "增加缩进量")}
                    <span class="codex-word-sep"></span>${wordDropdown("cjk", "中文版式")}
                    <span class="codex-word-sep"></span>${wordButton("sort", "排序")}
                    <span class="codex-word-sep"></span>${wordButton("marks", "显示编辑标记")}
                  </div>
                  <div class="codex-word-line">
                    ${wordButton("alignLeft", "左对齐", " is-on")}${wordButton("alignCenter", "居中")}${wordButton("alignRight", "右对齐")}${wordButton("justify", "两端对齐")}${wordButton("distributed", "分散对齐")}
                    <span class="codex-word-sep"></span>
                    ${wordDropdown("spacing", "行和段落间距")}
                    <span class="codex-word-sep"></span>${wordDropdown("fill", "底纹")}${wordDropdown("borders", "边框")}
                  </div>
                </div>
                ${wordBig("paragraphGroup", "段落", { caret: true, fold: true })}
              </div>
              <div class="codex-word-group" data-fit-hide="40" aria-hidden="true">
                ${wordBig("styles", "样式", { caret: true })}
                ${wordBig("stylePane", "样式<br>窗格", { attrs: 'data-fit="10"' })}
              </div>
              <div class="codex-word-group codex-word-actions-group" data-fit="30" data-fit-mode="small">
                <div id="codex-word-actions" data-fit="50" data-fit-mode="icon" role="toolbar" aria-label="论坛快捷操作"></div>
              </div>
              <div class="codex-word-group is-trailing" data-fit="24" aria-hidden="true">${wordBig("dictate", "听写")}</div>
              <div class="codex-word-group is-trailing" data-fit="22" aria-hidden="true">${wordBig("addins", "加载项")}</div>
              <div class="codex-word-group is-trailing" data-fit="20" aria-hidden="true">${wordBig("editor", "编辑器")}</div>
              <span class="codex-word-more" aria-hidden="true">${I.arrowRight}</span>
            </div>
          </div>
        </div>
        <div id="codex-word-status" aria-hidden="true">
          <span class="codex-word-status-side">
            <span class="codex-word-status-item" data-fit="18">第 1 页，共 1 页</span>
            <span class="codex-word-status-item" id="codex-word-count" data-fit="16">0 个字</span>
            <span class="codex-word-status-item" title="校对" data-fit="14">${I.proofing}</span>
            <span class="codex-word-status-item" data-fit="12">简体中文(中国大陆)</span>
            <span class="codex-word-status-item" data-fit="10">${I.a11y}辅助功能: 一切就绪</span>
          </span>
          <span class="codex-word-status-side">
            <span class="codex-word-status-item" data-fit="20" data-fit-mode="icon" data-fit-hide="26">${I.focus}<span class="codex-word-label">专注</span></span>
            <span class="codex-word-views" data-fit="22">
              <span class="codex-word-view is-active" title="页面视图">${I.printLayout}</span>
              <span class="codex-word-view" title="Web 版式">${I.webLayout}</span>
              <span class="codex-word-view" title="大纲">${I.outline}</span>
              <span class="codex-word-view" title="草稿">${I.draft}</span>
            </span>
            <span class="codex-word-zoom" data-fit="24"><span>−</span><span class="codex-word-slider"></span><span>+</span></span>
            <span class="codex-word-status-item">100%</span>
          </span>
        </div>
      `,
    );

    const ui = document.getElementById("codex-word-ui");
    const status = document.getElementById("codex-word-status");
    const actions = document.getElementById("codex-word-actions");
    const wordCount = document.getElementById("codex-word-count");
    const titlebar = ui.querySelector(".codex-word-titlebar");
    const rows = [
      [titlebar, titleOverflowing(titlebar)],
      [ui.querySelector(".codex-word-tabs")],
      [ui.querySelector(".codex-word-card")],
      [status],
    ];

    let fitQueued = false;
    const fit = () => {
      if (fitQueued) return;
      fitQueued = true;
      requestAnimationFrame(() => {
        fitQueued = false;
        rows.forEach(([row, overflowing]) => fitWordRow(row, overflowing));
      });
    };

    let width = 0;
    new ResizeObserver(() => {
      if (ui.clientWidth === width) return;
      width = ui.clientWidth;
      fit();
    }).observe(ui);
    const contentObserver = new MutationObserver(fit);
    const watch = { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ["disabled", "hidden"] };
    contentObserver.observe(actions, watch);
    contentObserver.observe(wordCount, watch);
    document.fonts?.ready.then(fit);

    ui.querySelector(".codex-word-doc-title").addEventListener("click", () => {
      document.documentElement.classList.toggle("codex-word-ribbon-hidden");
      onToggle?.();
    });

    /* 自动保存开关只是样子，没有实际功能；开关状态按站点记在 localStorage，换页后保持。存储不可用时只在当前页切换。 */
    const autosave = ui.querySelector(".codex-word-autosave");
    try {
      autosave.classList.toggle("is-on", localStorage.getItem("codex-word-autosave") === "on");
    } catch {}
    autosave.addEventListener("click", () => {
      const on = autosave.classList.toggle("is-on");
      try {
        localStorage.setItem("codex-word-autosave", on ? "on" : "off");
      } catch {}
    });

    const shareButton = ui.querySelector(".codex-word-pill-share");
    const setShareReady = (ready) => {
      if (!shareButton) return;
      const enabled = Boolean(ready && onShare);
      shareButton.classList.toggle("is-share-ready", enabled);
      shareButton.title = enabled ? "生成主贴分享图" : "共享";
      shareButton.setAttribute("aria-label", shareButton.title);
      shareButton.setAttribute("aria-disabled", enabled ? "false" : "true");
    };
    setShareReady(false);
    shareButton?.addEventListener("click", () => {
      if (!shareButton.classList.contains("is-share-ready")) return;
      onShare?.();
    });

    return { actions, wordCount, setShareReady };
  };

  /* ===== Word 主贴分享图 ===== */
  const WORD_SHARE_CARD_CSS = `
    .ws-card {
      --ws-blue: #185abd;
      --ws-ui-bg: #f5f5f5;
      --ws-card-bg: #ffffff;
      --ws-card-shadow: 0 0 0 0.5px rgba(0, 0, 0, 0.08), 0 1px 3px rgba(0, 0, 0, 0.1);
      --ws-divider: #e1e1e1;
      --ws-btn-ink: #424242;
      --ws-btn-on: #e6e6e6;
      --ws-combo-bg: #ffffff;
      --ws-combo-border: #c6c6c6;
      --ws-workspace: #f5f5f5;
      --ws-paper: #ffffff;
      --ws-paper-border: #d0d0d0;
      --ws-paper-shadow: 0 1px 5px rgba(0, 0, 0, 0.18);
      --ws-ink: #242424;
      --ws-muted: #616161;
      --ws-line: #d7d7d7;
      --ws-status-bg: #f7f7f7;
      --ws-status-border: #d6d6d6;
      --ws-status-active: #c4c4c4;
      --ws-status-active-ink: #2b2b2b;
      --ws-pill-share-bg: #c9dcfb;
      --ws-pill-share-ink: #183a70;
      --ws-accent: #185abd;
      --ws-accent-soft: #eef4fd;
      --ws-code-bg: #f6f8fa;
      --ws-code-border: #e2e6ec;
      --ws-quote-bg: #f8fafc;
      --ws-spoiler-bg: #f4f8ff;
      --ws-spoiler-border: #7aa7eb;
      --ws-mask-bg: #1e2229;
      --ws-details-bg: #fafafa;
      --ws-details-head-bg: #f3f6fb;
      --ws-hljs-kw: #cf222e;
      --ws-hljs-str: #0a3069;
      --ws-hljs-num: #0550ae;
      --ws-hljs-com: #6e7781;
      --ws-hljs-fn: #8250df;
      --ws-hljs-attr: #116329;
      --ws-chrome-font: -apple-system, BlinkMacSystemFont, "PingFang SC", "Hiragino Sans GB", "Segoe UI", "Microsoft YaHei", sans-serif;
      --ws-doc-font: Aptos, Calibri, -apple-system, BlinkMacSystemFont, "PingFang SC", "Segoe UI", "Microsoft YaHei", sans-serif;
      --ws-mono-font: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", monospace;
      box-sizing: border-box;
      width: 860px;
      margin: 0;
      padding: 0;
      background: var(--ws-workspace);
      color: var(--ws-ink);
      font-family: var(--ws-chrome-font);
      font-size: 13px;
      line-height: 1.4;
      text-align: left;
      overflow: hidden;
      -webkit-font-smoothing: antialiased;
    }
    .ws-card *,
    .ws-card *::before,
    .ws-card *::after {
      box-sizing: border-box;
    }
    .ws-card[data-theme="dark"] {
      --ws-blue: #2b2b2b;
      --ws-ui-bg: #1f1f1f;
      --ws-card-bg: #2c2c2c;
      --ws-card-shadow: 0 0 0 0.5px rgba(255, 255, 255, 0.09), 0 1px 3px rgba(0, 0, 0, 0.45);
      --ws-divider: #454545;
      --ws-btn-ink: #dcdcdc;
      --ws-btn-on: #474747;
      --ws-combo-bg: #1f1f1f;
      --ws-combo-border: #555555;
      --ws-workspace: #1f1f1f;
      --ws-paper: #252526;
      --ws-paper-border: #454545;
      --ws-paper-shadow: 0 2px 10px rgba(0, 0, 0, 0.5);
      --ws-ink: #f3f3f3;
      --ws-muted: #b4b4b4;
      --ws-line: #454545;
      --ws-status-bg: #1f1f1f;
      --ws-status-border: #353535;
      --ws-status-active: #4a4a4a;
      --ws-status-active-ink: #ffffff;
      --ws-pill-share-bg: #a8c7f7;
      --ws-pill-share-ink: #0f2a55;
      --ws-accent: #5b9cf0;
      --ws-accent-soft: rgba(91, 156, 240, 0.14);
      --ws-code-bg: #1b1d21;
      --ws-code-border: #3a3f47;
      --ws-quote-bg: #2c2f34;
      --ws-spoiler-bg: rgba(91, 156, 240, 0.12);
      --ws-spoiler-border: #5b9cf0;
      --ws-mask-bg: #111317;
      --ws-details-bg: #2c2d30;
      --ws-details-head-bg: #31343b;
      --ws-hljs-kw: #ff7b72;
      --ws-hljs-str: #a5d6ff;
      --ws-hljs-num: #79c0ff;
      --ws-hljs-com: #8b949e;
      --ws-hljs-fn: #d2a8ff;
      --ws-hljs-attr: #7ee787;
    }
    .ws-chrome-top {
      background: var(--ws-ui-bg);
      color: var(--ws-ink);
    }
    .ws-chrome-top svg,
    .ws-status svg {
      display: block;
      flex: none;
      width: 18px;
      height: 18px;
      overflow: visible;
      fill: none;
      stroke: currentColor;
      stroke-width: 1.3;
      stroke-linecap: round;
      stroke-linejoin: round;
    }
    .ws-chrome-top svg text,
    .ws-status svg text {
      font-family: var(--ws-chrome-font);
      fill: currentColor;
      stroke: none;
    }
    .ws-chrome-top svg .is-accent {
      fill: #2f7bd6;
    }
    .ws-chrome-top svg .is-card {
      fill: #ffffff;
    }
    .ws-card[data-theme="dark"] .ws-chrome-top svg .is-card {
      fill: #2c2c2c;
    }
    .ws-titlebar {
      position: relative;
      display: flex;
      align-items: center;
      justify-content: space-between;
      height: 38px;
      padding: 0 10px 0 14px;
      background: var(--ws-blue);
      color: #ffffff;
      font-size: 13px;
    }
    .ws-title-left,
    .ws-title-right {
      display: flex;
      align-items: center;
      gap: 3px;
      flex: none;
    }
    .ws-traffic {
      display: flex;
      align-items: center;
      gap: 8px;
      margin-right: 10px;
    }
    .ws-traffic i {
      display: block;
      width: 12px;
      height: 12px;
      border-radius: 50%;
      box-shadow: inset 0 0 0 0.5px rgba(0, 0, 0, 0.22);
    }
    .ws-traffic-r { background: #ff5f57; }
    .ws-traffic-y { background: #febc2e; }
    .ws-traffic-g { background: #28c840; }
    .ws-autosave {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      height: 26px;
      padding: 0 5px;
      font-size: 12px;
      font-weight: 600;
      white-space: nowrap;
    }
    .ws-switch {
      display: inline-flex;
      align-items: center;
      width: 28px;
      height: 16px;
      padding: 2px;
      border-radius: 999px;
      background: rgba(255, 255, 255, 0.9);
    }
    .ws-switch-dot {
      display: block;
      width: 12px;
      height: 12px;
      border-radius: 50%;
      background: #ffffff;
      box-shadow: 0 0 0 1px rgba(0, 0, 0, 0.22);
    }
    .ws-autosave.is-on .ws-switch {
      background: #ffffff;
    }
    .ws-autosave.is-on .ws-switch-dot {
      background: #185abd;
      box-shadow: none;
      transform: translateX(12px);
    }
    .ws-card[data-theme="dark"] .ws-autosave.is-on .ws-switch {
      background: #5b9cf0;
    }
    .ws-card[data-theme="dark"] .ws-autosave.is-on .ws-switch-dot {
      background: #ffffff;
    }
    .ws-tb-btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 24px;
      height: 24px;
      border-radius: 5px;
    }
    .ws-doc-title {
      position: absolute;
      left: 50%;
      top: 50%;
      transform: translate(-50%, -50%);
      max-width: 370px;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      padding: 3px 10px;
      font-size: 13px;
      font-weight: 600;
      text-align: center;
    }
    .ws-pill {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      height: 26px;
      padding: 0 9px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 600;
      white-space: nowrap;
    }
    .ws-pill svg,
    .ws-round svg {
      width: 15px;
      height: 15px;
    }
    .ws-caret svg {
      width: 10px;
      height: 10px;
      stroke-width: 1.8;
    }
    .ws-pill-edit {
      background: rgba(255, 255, 255, 0.08);
      box-shadow: inset 0 0 0 1px rgba(255, 255, 255, 0.38);
    }
    .ws-pill-share {
      background: var(--ws-pill-share-bg);
      color: var(--ws-pill-share-ink);
    }
    .ws-round {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 26px;
      height: 26px;
      border-radius: 50%;
      box-shadow: inset 0 0 0 1px rgba(255, 255, 255, 0.38);
    }
    .ws-tabs {
      display: flex;
      align-items: center;
      gap: 2px;
      height: 30px;
      padding: 0 10px;
      font-size: 13px;
    }
    .ws-tab {
      position: relative;
      display: inline-flex;
      align-items: center;
      height: 26px;
      padding: 0 10px;
      border-radius: 6px;
      white-space: nowrap;
    }
    .ws-tab.is-active {
      font-weight: 600;
    }
    .ws-tab.is-active::after {
      content: "";
      position: absolute;
      left: 10px;
      right: 10px;
      bottom: 0;
      height: 3px;
      border-radius: 2px;
      background: var(--ws-accent);
    }
    .ws-ribbon {
      height: 80px;
      padding: 1px 8px 4px;
    }
    .ws-ribbon-card {
      display: flex;
      align-items: stretch;
      height: 100%;
      padding: 0 4px;
      border-radius: 10px;
      background: var(--ws-card-bg);
      box-shadow: var(--ws-card-shadow);
      overflow: hidden;
    }
    .ws-group {
      position: relative;
      display: flex;
      align-items: center;
      gap: 2px;
      padding: 0 7px;
      flex: none;
    }
    .ws-group:not(.is-first)::before {
      content: "";
      position: absolute;
      left: 0;
      top: 10px;
      bottom: 10px;
      width: 1px;
      background: var(--ws-divider);
    }
    .ws-stack {
      display: flex;
      flex-direction: column;
      justify-content: center;
      gap: 4px;
    }
    .ws-line {
      display: flex;
      align-items: center;
      gap: 2px;
    }
    .ws-btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 24px;
      height: 24px;
      padding: 0 3px;
      border-radius: 5px;
      color: var(--ws-btn-ink);
      font-size: 12.5px;
    }
    .ws-btn.is-on {
      background: var(--ws-btn-on);
    }
    .ws-btn.is-disabled {
      opacity: 0.4;
    }
    .ws-btn svg {
      width: 16px;
      height: 16px;
    }
    .ws-mini-stack {
      display: flex;
      flex-direction: column;
      gap: 1px;
    }
    .ws-mini-stack .ws-btn {
      min-width: 22px;
      height: 21px;
    }
    .ws-mini-stack svg {
      width: 15px;
      height: 15px;
    }
    .ws-combo {
      display: inline-flex;
      align-items: center;
      justify-content: space-between;
      height: 24px;
      padding: 0 6px;
      border: 1px solid var(--ws-combo-border);
      border-radius: 5px;
      background: var(--ws-combo-bg);
      color: var(--ws-ink);
      font-size: 12px;
      white-space: nowrap;
    }
    .ws-big {
      display: inline-flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      gap: 3px;
      min-width: 40px;
      height: 64px;
      padding: 4px;
      border-radius: 6px;
      color: var(--ws-btn-ink);
      font-size: 12px;
      line-height: 1.15;
      white-space: nowrap;
    }
    .ws-big svg {
      width: 28px;
      height: 28px;
    }
    .ws-sep {
      width: 1px;
      height: 16px;
      margin: 0 3px;
      background: var(--ws-divider);
    }
    .ws-card[data-frame="compact"] .ws-tabs,
    .ws-card[data-frame="compact"] .ws-ribbon {
      display: none;
    }
    .ws-workspace {
      padding: 24px 32px;
      background: var(--ws-workspace);
    }
    .ws-paper {
      padding: 30px 38px 26px;
      background: var(--ws-paper);
      color: var(--ws-ink);
      border: 1px solid var(--ws-paper-border);
      box-shadow: var(--ws-paper-shadow);
      font-family: var(--ws-doc-font);
      font-size: 14.5px;
      line-height: 1.72;
      word-break: break-word;
      overflow-wrap: anywhere;
    }
    .ws-header {
      padding-bottom: 14px;
      margin-bottom: 18px;
      border-bottom: 1px solid var(--ws-line);
    }
    .ws-title {
      margin: 0 0 10px;
      font-size: 22px;
      font-weight: 700;
      line-height: 1.38;
      color: var(--ws-ink);
    }
    .ws-meta {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px 10px;
      font-size: 12.5px;
      color: var(--ws-muted);
    }
    .ws-chip {
      display: inline-flex;
      align-items: center;
      padding: 2px 9px;
      border-radius: 999px;
      background: var(--ws-accent-soft);
      color: var(--ws-accent);
      font-size: 12px;
      font-weight: 600;
    }
    .ws-tag {
      display: inline-flex;
      align-items: center;
      padding: 1px 7px;
      border-radius: 5px;
      border: 1px solid var(--ws-line);
      font-size: 12px;
      color: var(--ws-muted);
    }
    .ws-body {
      color: var(--ws-ink);
      font-size: 14.5px;
      line-height: 1.72;
    }
    .ws-body > :first-child { margin-top: 0; }
    .ws-body > :last-child { margin-bottom: 0; }
    .ws-body h1, .ws-body h2, .ws-body h3, .ws-body h4, .ws-body h5, .ws-body h6 {
      margin: 18px 0 10px;
      color: var(--ws-ink);
      font-weight: 700;
      line-height: 1.38;
    }
    .ws-body h1 { font-size: 19px; padding-bottom: 4px; border-bottom: 1px solid var(--ws-line); }
    .ws-body h2 { font-size: 17px; padding-bottom: 3px; border-bottom: 1px solid var(--ws-line); }
    .ws-body h3 { font-size: 15.5px; }
    .ws-body h4, .ws-body h5, .ws-body h6 { font-size: 14.5px; }
    .ws-body p {
      margin: 0 0 12px;
    }
    .ws-body ul, .ws-body ol {
      margin: 0 0 12px;
      padding-left: 24px;
    }
    .ws-body li {
      margin: 4px 0;
    }
    .ws-body a {
      color: var(--ws-accent);
      text-decoration: underline;
      text-underline-offset: 2px;
      word-break: break-all;
    }
    .ws-body strong, .ws-body b { font-weight: 700; }
    .ws-body mark {
      padding: 0 4px;
      border-radius: 3px;
      background: rgba(250, 204, 21, 0.35);
      color: inherit;
    }
    .ws-body kbd {
      display: inline-block;
      padding: 1px 5px;
      border: 1px solid var(--ws-line);
      border-radius: 4px;
      background: var(--ws-code-bg);
      font-family: var(--ws-mono-font);
      font-size: 12px;
    }
    .ws-body hr {
      border: 0;
      height: 1px;
      margin: 16px 0;
      background: var(--ws-line);
    }
    .ws-body blockquote,
    .ws-body aside.quote {
      margin: 12px 0;
      padding: 10px 14px;
      border-left: 3.5px solid var(--ws-accent);
      background: var(--ws-quote-bg);
      border-radius: 0 6px 6px 0;
      color: var(--ws-ink);
    }
    .ws-body aside.quote .title {
      display: flex;
      align-items: center;
      gap: 6px;
      margin-bottom: 6px;
      font-size: 12.5px;
      font-weight: 600;
      color: var(--ws-muted);
    }
    .ws-body aside.quote blockquote {
      margin: 0;
      padding: 0;
      border: 0;
      background: transparent;
    }
    .ws-body code {
      padding: 1px 5px;
      border: 1px solid var(--ws-code-border);
      border-radius: 4px;
      background: var(--ws-code-bg);
      font-family: var(--ws-mono-font);
      font-size: 0.88em;
      word-break: break-word;
    }
    .ws-body pre {
      margin: 12px 0;
      padding: 11px 13px;
      border: 1px solid var(--ws-code-border);
      border-radius: 6px;
      background: var(--ws-code-bg);
      overflow: visible;
    }
    .ws-body pre[data-lang]::before {
      content: attr(data-lang);
      display: block;
      margin-bottom: 6px;
      padding-bottom: 4px;
      border-bottom: 1px solid var(--ws-code-border);
      font-family: var(--ws-mono-font);
      font-size: 12px;
      color: var(--ws-muted);
      text-transform: uppercase;
    }
    .ws-body pre code {
      display: block;
      padding: 0;
      border: 0;
      background: transparent;
      white-space: pre-wrap;
      word-break: break-word;
      overflow-wrap: anywhere;
      font-size: 12.5px;
      line-height: 1.55;
      color: var(--ws-ink);
    }
    .ws-body .hljs-keyword, .ws-body .token.keyword { color: var(--ws-hljs-kw); font-weight: 600; }
    .ws-body .hljs-string, .ws-body .token.string { color: var(--ws-hljs-str); }
    .ws-body .hljs-number, .ws-body .hljs-literal, .ws-body .token.number { color: var(--ws-hljs-num); }
    .ws-body .hljs-comment, .ws-body .token.comment { color: var(--ws-hljs-com); font-style: italic; }
    .ws-body .hljs-title, .ws-body .hljs-function, .ws-body .token.function { color: var(--ws-hljs-fn); }
    .ws-body .hljs-attr, .ws-body .hljs-built_in, .ws-body .token.attr-name { color: var(--ws-hljs-attr); }
    .ws-body .md-table {
      margin: 12px 0;
      overflow: visible;
    }
    .ws-body table {
      width: 100%;
      border-collapse: collapse;
      margin: 12px 0;
      font-size: 13px;
      table-layout: auto;
    }
    .ws-body th, .ws-body td {
      padding: 7px 10px;
      border: 1px solid var(--ws-line);
      text-align: left;
      vertical-align: top;
      word-break: break-word;
    }
    .ws-body th {
      background: var(--ws-quote-bg);
      font-weight: 600;
    }
    .ws-body .lightbox-wrapper {
      display: block;
      margin: 10px 0;
    }
    .ws-body .lightbox-wrapper a.lightbox {
      display: inline-block;
      max-width: 100%;
      text-decoration: none;
    }
    .ws-body img {
      display: block;
      max-width: 100%;
      height: auto;
      margin: 10px 0;
      border-radius: 6px;
      border: 1px solid var(--ws-line);
    }
    .ws-body td img,
    .ws-body th img {
      margin: 4px 0;
    }
    .ws-body img[data-codex-emoji="1"] {
      display: inline-block;
      width: 1.25em;
      height: 1.25em;
      max-width: none;
      margin: 0 0.1em;
      border: 0;
      border-radius: 0;
      vertical-align: -0.22em;
    }
    .ws-body .d-image-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
      gap: 8px;
      margin: 10px 0;
    }
    .ws-body .d-image-grid img {
      width: 100%;
      margin: 0;
    }
    .ws-body svg.d-icon,
    .ws-body svg.svg-icon {
      display: inline-block;
      flex: none;
      width: 1em;
      height: 1em;
      vertical-align: -0.14em;
      fill: currentColor;
    }
    .ws-body svg {
      max-width: 100%;
    }
    .ws-body aside.onebox {
      display: flow-root;
      margin: 12px 0;
      padding: 11px 14px;
      border: 1px solid var(--ws-line);
      border-radius: 8px;
      background: var(--ws-quote-bg);
    }
    .ws-body aside.onebox .onebox-header {
      display: flex;
      align-items: center;
      gap: 6px;
      margin-bottom: 6px;
      font-size: 12px;
      color: var(--ws-muted);
    }
    .ws-body aside.onebox .site-icon {
      display: inline-block;
      width: 16px;
      height: 16px;
      margin: 0;
      border: 0;
      border-radius: 3px;
    }
    .ws-body aside.onebox .onebox-body .thumbnail {
      float: right;
      max-width: 88px;
      max-height: 88px;
      margin: 0 0 6px 12px;
    }
    .ws-body aside.onebox h3,
    .ws-body aside.onebox h4 {
      margin: 0 0 4px;
      font-size: 14.5px;
    }
    .ws-body aside.onebox p {
      margin: 0;
      font-size: 13px;
      color: var(--ws-muted);
    }
    .ws-body .poll {
      margin: 12px 0;
      padding: 12px 14px;
      border: 1px solid var(--ws-line);
      border-radius: 8px;
      background: var(--ws-quote-bg);
    }
    .ws-body .poll-buttons {
      display: none;
    }
    .ws-body .chcklst-box {
      display: inline-block;
      width: 14px;
      height: 14px;
      margin-right: 5px;
      border: 1.5px solid var(--ws-muted);
      border-radius: 3px;
      font-size: 11px;
      line-height: 11px;
      text-align: center;
      vertical-align: middle;
    }
    .ws-body .chcklst-box.checked {
      background: var(--ws-accent);
      border-color: var(--ws-accent);
      color: #ffffff;
    }
    .ws-body .chcklst-box.checked::before {
      content: "✓";
    }
    .ws-body input[type="checkbox"] {
      vertical-align: middle;
      margin-right: 6px;
    }
    .ws-img-fallback,
    .ws-embed-placeholder {
      display: flex;
      align-items: center;
      gap: 8px;
      margin: 10px 0;
      padding: 9px 12px;
      border: 1px dashed var(--ws-line);
      border-radius: 6px;
      background: var(--ws-quote-bg);
      color: var(--ws-muted);
      font-size: 12.5px;
    }
    /* 打码 / 剧透双态 */
    .ws-card[data-spoiler="reveal"] [data-codex-spoiler] {
      border: 1px dashed var(--ws-spoiler-border);
      border-radius: 5px;
      background: var(--ws-spoiler-bg);
      color: var(--ws-ink);
      filter: none;
      text-shadow: none;
    }
    .ws-card[data-spoiler="reveal"] [data-codex-spoiler="inline"] {
      display: inline;
      padding: 1px 6px;
    }
    .ws-card[data-spoiler="reveal"] [data-codex-spoiler="inline"]::before {
      content: "打码 ";
      font-size: 12px;
      font-weight: 600;
      color: var(--ws-accent);
    }
    .ws-card[data-spoiler="reveal"] [data-codex-spoiler="block"] {
      display: block;
      margin: 10px 0;
      padding: 10px 14px;
    }
    .ws-card[data-spoiler="reveal"] [data-codex-spoiler="block"]::before {
      content: "原为打码内容";
      display: inline-block;
      margin-bottom: 6px;
      padding: 1px 8px;
      border-radius: 999px;
      background: var(--ws-accent-soft);
      color: var(--ws-accent);
      font-size: 12px;
      font-weight: 600;
    }
    .ws-card[data-spoiler="reveal"] [data-codex-spoiler] img {
      border: 1px dashed var(--ws-spoiler-border);
    }
    .ws-card[data-spoiler="mask"][data-spoiler-style="blur"] [data-codex-spoiler] {
      filter: blur(5px);
    }
    .ws-card[data-spoiler="mask"][data-spoiler-style="blur"] [data-codex-spoiler="block"] {
      display: block;
      margin: 10px 0;
      padding: 8px 12px;
      background: var(--ws-quote-bg);
      border-radius: 6px;
    }
    .ws-card[data-spoiler="mask"][data-spoiler-style="bar"] [data-codex-spoiler] {
      background: var(--ws-mask-bg);
      color: transparent;
      border-radius: 4px;
      padding: 1px 5px;
    }
    .ws-card[data-spoiler="mask"][data-spoiler-style="bar"] [data-codex-spoiler="block"] {
      display: block;
      margin: 10px 0;
      padding: 10px 12px;
    }
    .ws-card[data-spoiler="mask"][data-spoiler-style="bar"] [data-codex-spoiler] * {
      color: transparent;
      background: transparent;
      border-color: transparent;
      text-shadow: none;
    }
    .ws-card[data-spoiler="mask"][data-spoiler-style="bar"] [data-codex-spoiler] img {
      filter: blur(8px) brightness(0.35);
    }
    /* 折叠次级项（支持多级嵌套） */
    .ws-details {
      margin: 10px 0;
      border: 1px solid var(--ws-line);
      border-left: 3px solid var(--ws-accent);
      border-radius: 6px;
      background: var(--ws-details-bg);
      overflow: hidden;
    }
    .ws-details .ws-details {
      margin: 8px 0 0;
    }
    .ws-details-summary {
      display: flex;
      align-items: flex-start;
      gap: 6px;
      padding: 8px 12px;
      background: var(--ws-details-head-bg);
      font-size: 13.5px;
      font-weight: 600;
      line-height: 1.5;
    }
    .ws-details-caret {
      flex: none;
      font-family: var(--ws-chrome-font);
    }
    .ws-details-caret::before {
      content: "▾";
    }
    .ws-card[data-details="collapse"] .ws-details[data-orig-open="0"] > .ws-details-summary .ws-details-caret::before {
      content: "▸";
    }
    .ws-details-title {
      flex: 1 1 auto;
      min-width: 0;
    }
    .ws-details-tag {
      display: none;
      flex: none;
      padding: 1px 8px;
      border-radius: 999px;
      background: var(--ws-accent-soft);
      color: var(--ws-accent);
      font-size: 12px;
      font-weight: 600;
    }
    .ws-card[data-details="expand"] .ws-details[data-orig-open="0"] > .ws-details-summary .ws-details-tag {
      display: inline-block;
    }
    .ws-details-body {
      padding: 10px 12px;
      border-top: 1px solid var(--ws-line);
    }
    .ws-details-body > :first-child { margin-top: 0; }
    .ws-details-body > :last-child { margin-bottom: 0; }
    .ws-card[data-details="collapse"] .ws-details[data-orig-open="0"] > .ws-details-body {
      display: none;
    }
    /* V2EX 附言与来源页脚 */
    .ws-supplements {
      margin-top: 18px;
      padding-top: 14px;
      border-top: 1px dashed var(--ws-line);
    }
    .ws-card[data-supplements="hide"] .ws-supplements {
      display: none;
    }
    .ws-subtle {
      margin-bottom: 10px;
      padding: 10px 14px;
      border: 1px solid var(--ws-line);
      border-radius: 6px;
      background: var(--ws-quote-bg);
    }
    .ws-subtle:last-child {
      margin-bottom: 0;
    }
    .ws-subtle-head {
      margin-bottom: 6px;
      font-size: 12px;
      font-weight: 600;
      color: var(--ws-muted);
    }
    .ws-footer {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 6px 12px;
      margin-top: 18px;
      padding-top: 12px;
      border-top: 1px solid var(--ws-line);
      font-size: 12px;
      color: var(--ws-muted);
    }
    .ws-card[data-footer="hide"] .ws-footer {
      display: none;
    }
    .ws-status {
      display: flex;
      align-items: center;
      justify-content: space-between;
      height: 30px;
      padding: 0 12px;
      background: var(--ws-status-bg);
      border-top: 1px solid var(--ws-status-border);
      color: var(--ws-muted);
      font-size: 12px;
    }
    .ws-status-side {
      display: flex;
      align-items: center;
      gap: 10px;
      white-space: nowrap;
    }
    .ws-status-item {
      display: inline-flex;
      align-items: center;
      gap: 5px;
    }
    .ws-status svg {
      width: 15px;
      height: 15px;
    }
    .ws-status-views {
      display: flex;
      gap: 3px;
    }
    .ws-view-btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 26px;
      height: 20px;
      border-radius: 4px;
    }
    .ws-view-btn.is-active {
      background: var(--ws-status-active);
      color: var(--ws-status-active-ink);
    }
    .ws-slider {
      position: relative;
      display: inline-block;
      width: 60px;
      height: 3px;
      border-radius: 2px;
      background: #9f9f9f;
    }
    .ws-slider::after {
      content: "";
      position: absolute;
      left: 50%;
      top: 50%;
      width: 16px;
      height: 11px;
      border-radius: 6px;
      background: #ffffff;
      box-shadow: 0 0 0 0.5px rgba(0, 0, 0, 0.25);
      transform: translate(-50%, -50%);
    }
  `;

  const wordEscapeHtml = (str) =>
    String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");

  const extractTextWithEmoji = (el) => {
    if (!el) return "";
    const out = [];
    const walk = (node) => {
      if (node.nodeType === Node.TEXT_NODE) {
        out.push(node.nodeValue || "");
        return;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) return;
      if (node.tagName === "IMG") {
        if (node.alt) out.push(node.alt);
        return;
      }
      node.childNodes.forEach(walk);
    };
    walk(el);
    return out.join("").replace(/\s+/g, " ").trim();
  };

  const formatShareTime = (raw) => {
    const text = String(raw ?? "").trim();
    if (!text) return "";
    let date = null;
    if (/^\d{10,13}$/.test(text)) {
      const ms = text.length === 10 ? Number(text) * 1000 : Number(text);
      date = new Date(ms);
    } else {
      const normalized = /^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}/.test(text)
        ? text.replace(/\s+/, "T").replace(/\s+([+-]\d{2}:?\d{2}|Z)$/i, "$1")
        : text;
      const parsed = Date.parse(normalized);
      if (!Number.isNaN(parsed)) date = new Date(parsed);
    }
    if (!date || Number.isNaN(date.getTime())) return text.replace(/\s+/g, " ");
    const y = date.getFullYear();
    const m = String(date.getMonth() + 1).padStart(2, "0");
    const d = String(date.getDate()).padStart(2, "0");
    const hh = String(date.getHours()).padStart(2, "0");
    const mm = String(date.getMinutes()).padStart(2, "0");
    return `${y}-${m}-${d} ${hh}:${mm}`;
  };

  const SPOILER_SELECTOR =
    ".spoiled, .spoiler, .spoiler-blurred, .spoiler-revealed, .nsk-spoiler, .heimu, .mask-text, .spoiler-text, [data-spoiler], [data-spoiled]";
  const SPOILER_STRIP_CLASSES = [
    "spoiled",
    "spoiler",
    "spoiler-blurred",
    "spoiler-revealed",
    "nsk-spoiler",
    "heimu",
    "mask-text",
    "spoiler-text",
  ];
  const NOISE_SELECTOR = [
    "script",
    "style",
    "noscript",
    "template",
    ".linuxdoscripts-btn",
    ".codeblock-button-wrapper",
    ".copy-code-btn",
    ".copy-cmd",
    ".fullscreen-code-btn",
    ".open-popup-link",
    ".lightbox-wrapper .meta",
    "a.anchor",
    ".quote-controls",
    "img.avatar",
    ".spoiler-overlay",
    ".d-image-grid-toolbar",
    ".cooked-selection-barrier",
    ".widget-button",
  ].join(", ");

  const isPlaceholderImgSrc = (src) => {
    if (!src) return true;
    const lower = src.trim().toLowerCase();
    return (
      lower === "about:blank" ||
      lower.startsWith("data:image/gif;base64,r0lgodlh") ||
      lower.startsWith("data:image/svg+xml") && lower.includes("viewbox") && lower.length < 240 ||
      /transparent|placeholder|spacer|blank\.gif/.test(lower)
    );
  };

  const resolveImgBestUrl = (origImg, baseUrl) => {
    const candidates = [
      origImg.getAttribute("data-orig-src"),
      origImg.getAttribute("data-src"),
      origImg.getAttribute("data-original"),
      origImg.getAttribute("data-actualsrc"),
      origImg.getAttribute("data-lazy-src"),
      origImg.currentSrc,
      origImg.getAttribute("src"),
    ];
    const picture = origImg.closest("picture");
    if (picture) {
      picture.querySelectorAll("source[srcset]").forEach((s) => {
        const first = (s.getAttribute("srcset") || "").split(",")[0]?.trim().split(/\s+/)[0];
        if (first) candidates.push(first);
      });
    }
    const lightboxHref = origImg.closest("a.lightbox")?.getAttribute("href");
    if (lightboxHref) candidates.push(lightboxHref);

    const pick =
      candidates.find((c) => c && !isPlaceholderImgSrc(c) && !c.startsWith("data:")) ||
      candidates.find((c) => c && !isPlaceholderImgSrc(c)) ||
      candidates.find(Boolean);
    if (!pick) return "";
    try {
      return new URL(pick.trim(), baseUrl || location.href).href;
    } catch {
      return pick.trim();
    }
  };

  const isInlineEmojiImg = (origImg, cloneImg, isLiveDom) => {
    if (origImg.classList.contains("emoji") || origImg.hasAttribute("data-emoji")) return true;
    const src = (cloneImg.dataset.codexImgSrc || origImg.getAttribute("src") || "").toLowerCase();
    if (/\/images\/emoji\/|\/emoji\/|\/smilies\/|twemoji/.test(src)) return true;
    if (isLiveDom) {
      const w = origImg.clientWidth || origImg.naturalWidth || Number(origImg.getAttribute("width")) || 0;
      const h = origImg.clientHeight || origImg.naturalHeight || Number(origImg.getAttribute("height")) || 0;
      if (w > 0 && h > 0 && w <= 40 && h <= 40 && !origImg.closest("a.lightbox, .lightbox-wrapper")) {
        return true;
      }
    }
    return false;
  };

  const isComputedSpoiler = (el) => {
    const tag = el.tagName;
    if (tag === "DETAILS" || tag === "SUMMARY" || tag === "IMG" || tag === "SVG") return false;
    const cs = getComputedStyle(el);
    if (cs.filter && /blur\((?!0(?:px)?\))/i.test(cs.filter)) return true;
    if (
      (cs.color === "transparent" || cs.color === "rgba(0, 0, 0, 0)") &&
      cs.textShadow &&
      cs.textShadow !== "none"
    ) {
      return true;
    }
    if (["SPAN", "A", "CODE", "EM", "STRONG", "DEL", "S", "B", "I"].includes(tag)) {
      if (cs.backgroundColor && cs.backgroundColor !== "rgba(0, 0, 0, 0)" && cs.backgroundColor === cs.color) {
        return true;
      }
    }
    return false;
  };

  const inlineSvgSprites = (rootEl) => {
    const SVG_NS = "http://www.w3.org/2000/svg";
    rootEl.querySelectorAll("svg use").forEach((useEl) => {
      const svgEl = useEl.closest("svg");
      const href = useEl.getAttribute("href") || useEl.getAttribute("xlink:href") || "";
      const id = href.startsWith("#") ? href.slice(1) : "";
      const symbol = id ? document.getElementById(id) : null;
      if (!svgEl || !symbol) {
        useEl.remove();
        if (svgEl && !svgEl.querySelector("path, circle, rect, line, polygon, polyline, g")) {
          svgEl.remove();
        }
        return;
      }
      if (!svgEl.getAttribute("viewBox") && symbol.getAttribute("viewBox")) {
        svgEl.setAttribute("viewBox", symbol.getAttribute("viewBox"));
      }
      const g = document.createElementNS(SVG_NS, "g");
      symbol.childNodes.forEach((child) => {
        g.appendChild(child.cloneNode(true));
      });
      useEl.replaceWith(g);
    });
  };

  const convertDetailsToWs = (rootEl) => {
    const convertOne = (detailsEl) => {
      // 先递归转换嵌套的内部 details
      [...detailsEl.children].forEach((child) => {
        if (child.tagName === "DETAILS") convertOne(child);
      });
      detailsEl.querySelectorAll("details").forEach((nested) => {
        if (nested.parentNode) convertOne(nested);
      });

      const wasOpen = detailsEl.hasAttribute("open");
      const wrap = document.createElement("div");
      wrap.className = "ws-details";
      wrap.dataset.origOpen = wasOpen ? "1" : "0";

      const head = document.createElement("div");
      head.className = "ws-details-summary";
      const caret = document.createElement("span");
      caret.className = "ws-details-caret";
      caret.setAttribute("aria-hidden", "true");
      const titleSpan = document.createElement("span");
      titleSpan.className = "ws-details-title";
      const summaryEl = [...detailsEl.children].find((c) => c.tagName === "SUMMARY");
      if (summaryEl) {
        while (summaryEl.firstChild) titleSpan.appendChild(summaryEl.firstChild);
        summaryEl.remove();
      } else {
        titleSpan.textContent = "详细信息";
      }
      const tagSpan = document.createElement("span");
      tagSpan.className = "ws-details-tag";
      tagSpan.textContent = "已展开";
      head.append(caret, titleSpan, tagSpan);

      const body = document.createElement("div");
      body.className = "ws-details-body";
      while (detailsEl.firstChild) body.appendChild(detailsEl.firstChild);

      wrap.append(head, body);
      detailsEl.replaceWith(wrap);
    };

    while (rootEl.querySelector("details")) {
      convertOne(rootEl.querySelector("details"));
    }
  };

  const createPlaceholderCard = (text) => {
    const box = document.createElement("div");
    box.className = "ws-embed-placeholder";
    box.textContent = text;
    return box;
  };

  const prepareShareContent = (sourceEl, { isLiveDom = false, baseUrl = location.href } = {}) => {
    const wrapper = document.createElement("div");
    if (!sourceEl) return wrapper;

    const cloned = sourceEl.cloneNode(true);
    const origWalk = [sourceEl];
    const cloneWalk = [cloned];
    const spoilerRoots = [];

    while (origWalk.length) {
      const orig = origWalk.shift();
      const clone = cloneWalk.shift();
      if (!orig || !clone) continue;

      if (orig.tagName === "IMG") {
        const bestUrl = resolveImgBestUrl(orig, baseUrl);
        if (bestUrl) {
          if (bestUrl.startsWith("data:")) {
            clone.src = bestUrl;
            delete clone.dataset.codexImgSrc;
          } else {
            clone.dataset.codexImgSrc = bestUrl;
            clone.removeAttribute("src");
          }
        }
        if (isInlineEmojiImg(orig, clone, isLiveDom)) clone.dataset.codexEmoji = "1";
      } else if (orig.tagName === "CANVAS") {
        try {
          const dataUrl = orig.toDataURL("image/png");
          const img = document.createElement("img");
          img.src = dataUrl;
          img.dataset.codexImgSrc = dataUrl;
          clone.replaceWith(img);
          continue;
        } catch {}
      } else if (
        orig !== sourceEl &&
        orig.tagName !== "DETAILS" &&
        orig.tagName !== "SUMMARY" &&
        (orig.matches?.(SPOILER_SELECTOR) ||
          (orig.style?.filter && /blur\((?!0(?:px)?\))/i.test(orig.style.filter)) ||
          (isLiveDom && isComputedSpoiler(orig)))
      ) {
        spoilerRoots.push(clone);
      }

      const oChildren = orig.children || [];
      const cChildren = clone.children || [];
      for (let i = 0; i < oChildren.length && i < cChildren.length; i += 1) {
        origWalk.push(oChildren[i]);
        cloneWalk.push(cChildren[i]);
      }
    }

    // 保留最外层命中为打码容器，避免嵌套重复标注
    const spoilerSet = new Set(spoilerRoots);
    spoilerRoots.forEach((node) => {
      let p = node.parentElement;
      while (p) {
        if (spoilerSet.has(p)) return;
        p = p.parentElement;
      }
      const isBlock = ["DIV", "P", "BLOCKQUOTE", "SECTION", "ARTICLE", "UL", "OL"].includes(node.tagName);
      node.dataset.codexSpoiler = isBlock ? "block" : "inline";
      node.classList.remove(...SPOILER_STRIP_CLASSES);
      node.removeAttribute("data-spoiler");
      node.removeAttribute("data-spoiled");
      const clearSpoilerStyle = (el) => {
        el.style?.removeProperty("filter");
        el.style?.removeProperty("text-shadow");
        el.style?.removeProperty("color");
        el.style?.removeProperty("background");
        el.style?.removeProperty("background-color");
        el.style?.removeProperty("opacity");
      };
      clearSpoilerStyle(node);
      node.querySelectorAll("*").forEach((desc) => {
        desc.classList.remove(...SPOILER_STRIP_CLASSES);
        clearSpoilerStyle(desc);
        if (desc.tagName === "IMG") desc.dataset.codexSpoilerImg = "1";
      });
    });

    while (cloned.firstChild) wrapper.appendChild(cloned.firstChild);

    inlineSvgSprites(wrapper);
    wrapper.querySelectorAll(NOISE_SELECTOR).forEach((el) => el.remove());
    convertDetailsToWs(wrapper);

    // 媒体与嵌入降级处理
    wrapper.querySelectorAll(".lazy-video-container").forEach((box) => {
      const thumb = box.querySelector("img");
      if (thumb?.dataset.codexImgSrc) {
        const card = document.createElement("div");
        card.appendChild(thumb);
        const note = createPlaceholderCard("▶ 视频内容（已保留封面预览）");
        card.appendChild(note);
        box.replaceWith(card);
      } else {
        box.replaceWith(createPlaceholderCard("▶ 嵌入式视频（导出长图已转为占位卡）"));
      }
    });

    wrapper.querySelectorAll("video").forEach((video) => {
      const poster = video.getAttribute("poster");
      if (poster) {
        const box = document.createElement("div");
        const img = document.createElement("img");
        try {
          img.dataset.codexImgSrc = new URL(poster, baseUrl || location.href).href;
        } catch {
          img.dataset.codexImgSrc = poster;
        }
        box.appendChild(img);
        box.appendChild(createPlaceholderCard("▶ 视频封面"));
        video.replaceWith(box);
      } else {
        video.replaceWith(createPlaceholderCard("▶ 视频内容（静态长图占位）"));
      }
    });

    wrapper.querySelectorAll("audio").forEach((audio) => {
      audio.replaceWith(createPlaceholderCard("🔊 音频内容（静态长图占位）"));
    });

    wrapper.querySelectorAll("iframe").forEach((frame) => {
      let host = "外部页面";
      try {
        host = new URL(frame.getAttribute("src") || "", baseUrl || location.href).hostname || host;
      } catch {}
      frame.replaceWith(createPlaceholderCard(`🔗 嵌入内容：${host}`));
    });

    wrapper.querySelectorAll("pre").forEach((pre) => {
      const code = pre.querySelector("code");
      const cls = `${pre.className || ""} ${code?.className || ""}`;
      const match = cls.match(/(?:^|\s)(?:lang|language)-([a-zA-Z0-9_+-]+)/);
      if (match?.[1] && match[1] !== "auto") pre.dataset.lang = match[1];
    });

    // 统一清理属性与内联外部 URL，保证 XMLSerializer 与 foreignObject 安全
    wrapper.querySelectorAll("*").forEach((el) => {
      [...el.attributes].forEach((attr) => {
        const name = attr.name;
        if (
          /^on/i.test(name) ||
          ["srcset", "sizes", "loading", "decoding", "contenteditable"].includes(name.toLowerCase()) ||
          !/^[A-Za-z_][A-Za-z0-9_.:-]*$/.test(name)
        ) {
          el.removeAttribute(name);
        }
      });
      const styleVal = el.getAttribute("style");
      if (styleVal && /url\(\s*['"]?https?:/i.test(styleVal)) {
        el.setAttribute("style", styleVal.replace(/url\([^)]*https?:[^)]*\)/gi, "none"));
      }
      if (el.tagName === "A") {
        const href = el.getAttribute("href");
        if (href && !href.startsWith("#") && !/^javascript:/i.test(href)) {
          try {
            el.setAttribute("href", new URL(href, baseUrl || location.href).href);
          } catch {}
        }
      }
    });

    return wrapper;
  };

  const detectImageMime = async (blob, headerType) => {
    const cleaned = (headerType || blob.type || "").split(";")[0].trim().toLowerCase();
    if (cleaned === "text/html" || cleaned === "application/xhtml+xml") {
      throw new Error("HTML response");
    }
    const headBytes = new Uint8Array(await blob.slice(0, 128).arrayBuffer());
    const textHead = new TextDecoder("utf-8", { fatal: false }).decode(headBytes).trimStart().toLowerCase();
    if (textHead.startsWith("<!doctype") || textHead.startsWith("<html")) {
      throw new Error("HTML body");
    }
    if (cleaned.startsWith("image/")) return cleaned;
    if (headBytes[0] === 0x89 && headBytes[1] === 0x50 && headBytes[2] === 0x4e && headBytes[3] === 0x47) {
      return "image/png";
    }
    if (headBytes[0] === 0xff && headBytes[1] === 0xd8 && headBytes[2] === 0xff) {
      return "image/jpeg";
    }
    if (textHead.startsWith("gif8")) return "image/gif";
    if (
      headBytes[0] === 0x52 &&
      headBytes[1] === 0x49 &&
      headBytes[2] === 0x46 &&
      headBytes[3] === 0x46 &&
      headBytes[8] === 0x57 &&
      headBytes[9] === 0x45 &&
      headBytes[10] === 0x42 &&
      headBytes[11] === 0x50
    ) {
      return "image/webp";
    }
    if (headBytes[0] === 0x42 && headBytes[1] === 0x4d) return "image/bmp";
    if (
      headBytes[4] === 0x66 &&
      headBytes[5] === 0x74 &&
      headBytes[6] === 0x79 &&
      headBytes[7] === 0x70 &&
      (textHead.includes("avif") || textHead.includes("avis"))
    ) {
      return "image/avif";
    }
    if (textHead.startsWith("<svg") || (textHead.startsWith("<?xml") && textHead.includes("<svg"))) {
      return "image/svg+xml";
    }
    return "image/png";
  };

  const blobToDataUrl = (blob) =>
    new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(new Error("FileReader failed"));
      reader.readAsDataURL(blob);
    });

  const downscaleImageDataUrl = async (dataUrl, mime, blobSize) => {
    if (mime === "image/svg+xml" || mime === "image/gif") return dataUrl;
    const needSizeShrink = blobSize > 1.5 * 1024 * 1024;
    return await new Promise((resolve) => {
      const img = new Image();
      img.onload = () => {
        if (!needSizeShrink && img.naturalWidth <= 1600) {
          resolve(dataUrl);
          return;
        }
        try {
          const maxW = 1600;
          const scale = img.naturalWidth > maxW ? maxW / img.naturalWidth : 1;
          const w = Math.max(1, Math.round(img.naturalWidth * scale));
          const h = Math.max(1, Math.round(img.naturalHeight * scale));
          const canvas = document.createElement("canvas");
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext("2d");
          ctx.drawImage(img, 0, 0, w, h);
          const outMime = mime === "image/jpeg" ? "image/jpeg" : "image/png";
          const quality = outMime === "image/jpeg" ? 0.92 : undefined;
          resolve(canvas.toDataURL(outMime, quality));
        } catch {
          resolve(dataUrl);
        }
      };
      img.onerror = () => resolve(dataUrl);
      img.src = dataUrl;
    });
  };

  const gmFetchBlob = (url, headers, anonymous = false) =>
    new Promise((resolve, reject) => {
      if (typeof GM_xmlhttpRequest !== "function") {
        reject(new Error("GM_xmlhttpRequest unavailable"));
        return;
      }
      GM_xmlhttpRequest({
        method: "GET",
        url,
        responseType: "blob",
        timeout: 12000,
        anonymous,
        headers,
        onload: (res) => {
          if (res.status >= 200 && res.status < 300 && res.response) {
            const ct = res.responseHeaders?.match(/^content-type:\s*(.+)$/im)?.[1] || "";
            resolve({ blob: res.response, contentType: ct });
          } else {
            const err = new Error(`HTTP ${res.status}`);
            err.status = res.status;
            reject(err);
          }
        },
        onerror: () => reject(new Error("Network error")),
        ontimeout: () => reject(new Error("Timeout")),
      });
    });

  const fetchImageAsDataUrl = async (url) => {
    if (url.startsWith("data:")) return url;
    let sameOrigin = false;
    try {
      sameOrigin = url.startsWith("blob:") || new URL(url, location.href).origin === location.origin;
    } catch {}

    let blob = null;
    let contentType = "";

    if (sameOrigin) {
      try {
        const res = await fetch(url, { credentials: "include" });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        contentType = res.headers.get("content-type") || "";
        blob = await res.blob();
      } catch {}
    }

    if (!blob) {
      if (typeof GM_xmlhttpRequest === "function") {
        try {
          const out = await gmFetchBlob(url, { Referer: `${location.origin}/` }, false);
          blob = out.blob;
          contentType = out.contentType;
        } catch (err) {
          if (err?.status === 403) {
            const out = await gmFetchBlob(url, {}, true);
            blob = out.blob;
            contentType = out.contentType;
          } else {
            throw err;
          }
        }
      } else {
        const res = await fetch(url, { mode: "cors", credentials: "omit" });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        contentType = res.headers.get("content-type") || "";
        blob = await res.blob();
      }
    }

    const mime = await detectImageMime(blob, contentType);
    const typedBlob = blob.type === mime ? blob : new Blob([blob], { type: mime });
    const rawDataUrl = await blobToDataUrl(typedBlob);
    return await downscaleImageDataUrl(rawDataUrl, mime, typedBlob.size);
  };

  const inlineShareImages = async (cardRoot, cache, onProgress) => {
    cardRoot.querySelectorAll("img[data-codex-img-src]").forEach((img) => {
      const raw = img.dataset.codexImgSrc || "";
      if (raw.startsWith("data:")) {
        img.src = raw;
        img.removeAttribute("data-codex-img-src");
      }
    });
    const imgs = [...cardRoot.querySelectorAll("img[data-codex-img-src], img[src]")].filter((img) => {
      const raw = img.dataset.codexImgSrc || img.getAttribute("src") || "";
      return raw && !raw.startsWith("data:");
    });
    const total = imgs.length;
    if (!total) {
      onProgress?.(0, 0, 0);
      return;
    }

    let done = 0;
    let failed = 0;
    let cursor = 0;
    onProgress?.(0, total, 0);

    const worker = async () => {
      while (cursor < imgs.length) {
        const img = imgs[cursor++];
        const url = img.dataset.codexImgSrc || img.getAttribute("src") || "";
        if (!cache.has(url)) {
          cache.set(
            url,
            fetchImageAsDataUrl(url).then(
              (dataUrl) => ({ ok: true, dataUrl }),
              (err) => ({ ok: false, error: err?.message || "load failed" }),
            ),
          );
        }
        const result = await cache.get(url);
        if (result.ok) {
          img.src = result.dataUrl;
          img.removeAttribute("data-codex-img-src");
        } else {
          failed += 1;
          if (img.dataset.codexEmoji === "1") {
            img.replaceWith(document.createTextNode(img.alt || ""));
          } else {
            let host = "";
            try {
              host = new URL(url).hostname;
            } catch {}
            const label = img.alt ? `${img.alt} (${host || "图片"})` : host || "图片";
            img.replaceWith(createPlaceholderCard(`🖼 图片加载失败：${label}`));
          }
        }
        done += 1;
        onProgress?.(done, total, failed);
      }
    };

    const pool = Array.from({ length: Math.min(4, total) }, worker);
    await Promise.all(pool);
  };

  const svgToDataUrl = (svgStr) => {
    try {
      const bytes = new TextEncoder().encode(svgStr);
      let binary = "";
      const chunk = 0x8000;
      for (let i = 0; i < bytes.length; i += chunk) {
        binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
      }
      return `data:image/svg+xml;base64,${btoa(binary)}`;
    } catch {
      return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgStr)}`;
    }
  };

  const exportCardToPngBlob = async (cardEl) => {
    const cardClone = cardEl.cloneNode(true);
    cardClone.querySelectorAll("img").forEach((img) => {
      const src = img.getAttribute("src") || "";
      if (!src.startsWith("data:")) {
        if (img.dataset.codexEmoji === "1") {
          img.replaceWith(document.createTextNode(img.alt || ""));
        } else {
          img.replaceWith(createPlaceholderCard("🖼 图片未加载"));
        }
      }
    });

    // 在隔离 Shadow DOM 中精确测量与 foreignObject 一致的宽高，避免受宿主样式影响
    let width = Math.max(1, Math.round(cardEl.offsetWidth || 860));
    let height = Math.max(1, Math.ceil(cardEl.scrollHeight || 400));
    const measureHost = document.createElement("div");
    measureHost.style.cssText =
      "position:fixed;left:-99999px;top:0;width:860px;margin:0;padding:0;visibility:hidden;pointer-events:none;";
    const measureShadow = measureHost.attachShadow({ mode: "closed" });
    const measureStyle = document.createElement("style");
    measureStyle.textContent = WORD_SHARE_CARD_CSS;
    measureShadow.append(measureStyle, cardClone);
    (document.body || document.documentElement).appendChild(measureHost);
    try {
      const rect = cardClone.getBoundingClientRect();
      width = Math.max(1, Math.round(rect.width || 860));
      height = Math.max(1, Math.ceil(Math.max(rect.height, cardClone.scrollHeight) || 400));
    } finally {
      measureHost.remove();
    }

    let scale = 2;
    const maxEdge = 30000;
    const maxArea = 180000000;
    if (height * scale > maxEdge) scale = maxEdge / height;
    if (width * scale > maxEdge) scale = Math.min(scale, maxEdge / width);
    if (width * height * scale * scale > maxArea) {
      scale = Math.min(scale, Math.sqrt(maxArea / (width * height)));
    }
    scale = Math.max(1, scale);

    const XHTML_NS = "http://www.w3.org/1999/xhtml";
    const rootDiv = document.createElementNS(XHTML_NS, "div");
    rootDiv.setAttribute("xmlns", XHTML_NS);
    rootDiv.setAttribute("style", `width:${width}px;margin:0;padding:0;`);
    const styleEl = document.createElementNS(XHTML_NS, "style");
    styleEl.textContent = WORD_SHARE_CARD_CSS;
    rootDiv.append(styleEl, cardClone);

    const serialized = new XMLSerializer()
      .serializeToString(rootDiv)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "");
    const svgStr = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}"><foreignObject x="0" y="0" width="${width}" height="${height}">${serialized}</foreignObject></svg>`;
    const svgUrl = svgToDataUrl(svgStr);

    const img = await new Promise((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error("SVG render failed"));
      el.src = svgUrl;
    });

    const canvas = document.createElement("canvas");
    canvas.width = Math.round(width * scale);
    canvas.height = Math.round(height * scale);
    const ctx = canvas.getContext("2d");
    ctx.scale(scale, scale);
    ctx.drawImage(img, 0, 0, width, height);

    const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
    if (!blob) throw new Error("Canvas PNG export failed");
    return blob;
  };

  const countShareCardWords = (cardEl) => {
    const chunks = [];
    const titleEl = cardEl.querySelector(".ws-title");
    if (titleEl) chunks.push(titleEl.textContent || "");

    const countVisibleText = (container) => {
      if (!container) return;
      const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT, {
        acceptNode(node) {
          const el = node.parentElement;
          if (!el) return NodeFilter.FILTER_REJECT;
          if (el.closest(".ws-details-tag, .ws-details-caret")) return NodeFilter.FILTER_REJECT;
          if (cardEl.dataset.details === "collapse") {
            const collapsedBody = el.closest('.ws-details[data-orig-open="0"] > .ws-details-body');
            if (collapsedBody) return NodeFilter.FILTER_REJECT;
          }
          return NodeFilter.FILTER_ACCEPT;
        },
      });
      let n;
      while ((n = walker.nextNode())) chunks.push(n.nodeValue || "");
    };

    countVisibleText(cardEl.querySelector(".ws-body"));
    if (cardEl.dataset.supplements !== "hide") {
      countVisibleText(cardEl.querySelector(".ws-supplements"));
    }
    return [...chunks.join("").replace(/\s+/g, "")].length;
  };

  const buildWordShareCard = (post, state) => {
    const I = WORD_ICONS;
    let autosaveOn = false;
    try {
      autosaveOn = localStorage.getItem("codex-word-autosave") === "on";
    } catch {}

    const ribbonActions = post.ribbonActions?.length
      ? post.ribbonActions
      : [
          { icon: "compose", label: "发帖" },
          { icon: "like", label: "点赞" },
          { icon: "star", label: "收藏" },
          { icon: "reply", label: "回复" },
        ];
    const ribbonButtonsHtml = ribbonActions
      .map((a) => `<span class="ws-big">${I[a.icon] || ""}<span>${wordEscapeHtml(a.label)}</span></span>`)
      .join("");

    const card = document.createElement("div");
    card.className = "ws-card";
    card.dataset.theme = state.theme;
    card.dataset.frame = state.frame;
    card.dataset.spoiler = state.spoiler;
    card.dataset.spoilerStyle = post.spoilerStyle || "bar";
    card.dataset.details = state.details;
    card.dataset.supplements = state.supplements;
    card.dataset.footer = state.footer;

    const tabsHtml = ["开始", "插入", "绘图", "设计", "布局", "引用", "邮件", "审阅", "视图"]
      .map((t, i) => `<span class="ws-tab${i === 0 ? " is-active" : ""}">${t}</span>`)
      .join("");

    card.innerHTML = `
      <div class="ws-chrome-top">
        <div class="ws-titlebar">
          <div class="ws-title-left">
            <span class="ws-traffic"><i class="ws-traffic-r"></i><i class="ws-traffic-y"></i><i class="ws-traffic-g"></i></span>
            <span class="ws-autosave${autosaveOn ? " is-on" : ""}"><span>自动保存</span><span class="ws-switch"><span class="ws-switch-dot"></span></span></span>
            <span class="ws-tb-btn">${I.home}</span>
            <span class="ws-tb-btn">${I.save}</span>
            <span class="ws-tb-btn">${I.print}</span>
          </div>
          <div class="ws-doc-title">${wordEscapeHtml(post.title || "工作记录")}</div>
          <div class="ws-title-right">
            <span class="ws-tb-btn">${I.comment}</span>
            <span class="ws-pill ws-pill-edit">${I.pencil}<span>编辑</span><span class="ws-caret">${I.caret}</span></span>
            <span class="ws-pill ws-pill-share">${I.share}<span>共享</span><span class="ws-caret">${I.caret}</span></span>
            <span class="ws-round">${I.search}</span>
          </div>
        </div>
        <div class="ws-tabs">${tabsHtml}</div>
        <div class="ws-ribbon">
          <div class="ws-ribbon-card">
            <div class="ws-group is-first">
              <span class="ws-big">${I.paste}<span>粘贴</span></span>
              <span class="ws-mini-stack">
                <span class="ws-btn is-disabled">${I.cut}</span>
                <span class="ws-btn is-disabled">${I.copy}</span>
                <span class="ws-btn">${I.painter}</span>
              </span>
            </div>
            <div class="ws-group">
              <div class="ws-stack">
                <div class="ws-line">
                  <span class="ws-combo" style="width:90px"><span>等线 (正文)</span><span class="ws-caret">${I.caret}</span></span>
                  <span class="ws-combo" style="width:40px"><span>11</span><span class="ws-caret">${I.caret}</span></span>
                  <span class="ws-btn">${I.grow}</span>
                  <span class="ws-btn">${I.shrink}</span>
                </div>
                <div class="ws-line">
                  <span class="ws-btn"><b>B</b></span>
                  <span class="ws-btn"><i style="font-family:Georgia,serif">I</i></span>
                  <span class="ws-btn"><u>U</u></span>
                  <span class="ws-btn"><s>ab</s></span>
                  <span class="ws-sep"></span>
                  <span class="ws-btn">${I.highlight}</span>
                  <span class="ws-btn">${I.fontColor}</span>
                </div>
              </div>
            </div>
            <div class="ws-group">
              <div class="ws-stack">
                <div class="ws-line">
                  <span class="ws-btn">${I.bullets}</span>
                  <span class="ws-btn">${I.numbering}</span>
                  <span class="ws-btn">${I.outdent}</span>
                  <span class="ws-btn">${I.indent}</span>
                </div>
                <div class="ws-line">
                  <span class="ws-btn is-on">${I.alignLeft}</span>
                  <span class="ws-btn">${I.alignCenter}</span>
                  <span class="ws-btn">${I.alignRight}</span>
                  <span class="ws-btn">${I.spacing}</span>
                </div>
              </div>
            </div>
            <div class="ws-group">
              <span class="ws-big">${I.styles}<span>样式</span></span>
            </div>
            <div class="ws-group">${ribbonButtonsHtml}</div>
            <div class="ws-group" style="margin-left:auto">
              <span class="ws-big">${I.dictate}<span>听写</span></span>
              <span class="ws-big">${I.editor}<span>编辑器</span></span>
            </div>
          </div>
        </div>
      </div>
      <div class="ws-workspace">
        <div class="ws-paper">
          <div class="ws-header">
            <h1 class="ws-title">${wordEscapeHtml(post.title || "")}</h1>
            <div class="ws-meta"></div>
          </div>
          <div class="ws-body"></div>
          <div class="ws-footer">
            <span class="ws-footer-link"></span>
            <span>Generated by ForumTouchFish</span>
          </div>
        </div>
      </div>
      <div class="ws-status">
        <div class="ws-status-side">
          <span>第 1 页，共 1 页</span>
          <span class="ws-word-count">0 个字</span>
          <span class="ws-status-item">${I.proofing}<span>简体中文(中国大陆)</span></span>
          <span class="ws-status-item">${I.a11y}<span>辅助功能: 一切就绪</span></span>
        </div>
        <div class="ws-status-side">
          <span class="ws-status-item">${I.focus}<span>专注</span></span>
          <span class="ws-status-views">
            <span class="ws-view-btn is-active">${I.printLayout}</span>
            <span class="ws-view-btn">${I.webLayout}</span>
            <span class="ws-view-btn">${I.outline}</span>
            <span class="ws-view-btn">${I.draft}</span>
          </span>
          <span class="ws-status-item"><span>−</span><span class="ws-slider"></span><span>+</span><span>100%</span></span>
        </div>
      </div>
    `;

    const metaEl = card.querySelector(".ws-meta");
    const siteCat = [post.siteName, post.category].filter(Boolean).join(" · ");
    if (siteCat) {
      const chip = document.createElement("span");
      chip.className = "ws-chip";
      chip.textContent = siteCat;
      metaEl.appendChild(chip);
    }
    if (post.author) {
      const authorEl = document.createElement("span");
      authorEl.textContent = `作者：${post.author}`;
      metaEl.appendChild(authorEl);
    }
    const timeStr = formatShareTime(post.time);
    if (timeStr) {
      const timeEl = document.createElement("span");
      timeEl.textContent = timeStr;
      metaEl.appendChild(timeEl);
    }
    (post.tags || []).forEach((tag) => {
      const tagEl = document.createElement("span");
      tagEl.className = "ws-tag";
      tagEl.textContent = `# ${tag}`;
      metaEl.appendChild(tagEl);
    });

    const bodyEl = card.querySelector(".ws-body");
    const prepared = prepareShareContent(post.contentEl, {
      isLiveDom: Boolean(post.isLiveDom),
      baseUrl: post.baseUrl || location.href,
    });
    if (prepared.childNodes.length && (prepared.textContent.trim() || prepared.querySelector("img, svg, pre, table"))) {
      while (prepared.firstChild) bodyEl.appendChild(prepared.firstChild);
    } else {
      const emptyNote = document.createElement("p");
      emptyNote.style.color = "var(--ws-muted)";
      emptyNote.textContent = "（该主题仅包含标题，无正文内容）";
      bodyEl.appendChild(emptyNote);
    }

    if (post.supplements?.length) {
      const supWrap = document.createElement("div");
      supWrap.className = "ws-supplements";
      post.supplements.forEach((item) => {
        const sub = document.createElement("div");
        sub.className = "ws-subtle";
        const head = document.createElement("div");
        head.className = "ws-subtle-head";
        head.textContent = item.label || "附言";
        const subBody = prepareShareContent(item.contentEl, {
          isLiveDom: Boolean(post.isLiveDom),
          baseUrl: post.baseUrl || location.href,
        });
        sub.append(head, subBody);
        supWrap.appendChild(sub);
      });
      card.querySelector(".ws-footer").before(supWrap);
    }

    card.querySelector(".ws-footer-link").textContent = [post.siteName, post.url].filter(Boolean).join(" · ");
    const wordCountEl = card.querySelector(".ws-word-count");
    if (wordCountEl) wordCountEl.textContent = `${countShareCardWords(card)} 个字`;

    return card;
  };

  const openWordShareModal = async (extractPost) => {
    const existing = document.getElementById("codex-word-share-modal");
    if (existing) existing.remove();

    const state = {
      frame: "compact",
      theme: document.documentElement.classList.contains("codex-word-dark") ? "dark" : "light",
      spoiler: "reveal",
      details: "expand",
      supplements: "show",
      footer: "show",
    };

    const modal = document.createElement("div");
    modal.id = "codex-word-share-modal";
    modal.setAttribute("role", "dialog");
    modal.setAttribute("aria-modal", "true");
    modal.setAttribute("aria-label", "生成主贴分享图");
    modal.innerHTML = `
      <div class="codex-share-bar">
        <div class="codex-share-controls">
          <div class="codex-share-group" data-group="frame">
            <span class="codex-share-group-label">外框</span>
            <button type="button" class="codex-share-opt" data-val="compact">精简</button>
            <button type="button" class="codex-share-opt" data-val="full">完整</button>
          </div>
          <div class="codex-share-group" data-group="theme">
            <span class="codex-share-group-label">主题</span>
            <button type="button" class="codex-share-opt" data-val="light">浅色</button>
            <button type="button" class="codex-share-opt" data-val="dark">深色</button>
          </div>
          <div class="codex-share-group" data-group="spoiler">
            <span class="codex-share-group-label">打码</span>
            <button type="button" class="codex-share-opt" data-val="reveal">揭开</button>
            <button type="button" class="codex-share-opt" data-val="mask">遮罩</button>
          </div>
          <div class="codex-share-group" data-group="details">
            <span class="codex-share-group-label">折叠</span>
            <button type="button" class="codex-share-opt" data-val="expand">展开</button>
            <button type="button" class="codex-share-opt" data-val="collapse">收起</button>
          </div>
          <div class="codex-share-group" data-group="supplements" style="display:none">
            <span class="codex-share-group-label">附言</span>
            <button type="button" class="codex-share-opt" data-val="show">含</button>
            <button type="button" class="codex-share-opt" data-val="hide">不含</button>
          </div>
          <div class="codex-share-group" data-group="footer">
            <span class="codex-share-group-label">来源</span>
            <button type="button" class="codex-share-opt" data-val="show">显示</button>
            <button type="button" class="codex-share-opt" data-val="hide">隐藏</button>
          </div>
        </div>
        <div class="codex-share-actions">
          <span class="codex-share-status">正在提取主贴...</span>
          <button type="button" class="codex-share-btn" data-act="copy" disabled>复制图片</button>
          <button type="button" class="codex-share-btn is-primary" data-act="download" disabled>下载 PNG</button>
          <button type="button" class="codex-share-close" title="关闭 (Esc)" aria-label="关闭">×</button>
        </div>
      </div>
      <div class="codex-share-stage">
        <div class="codex-share-msg">正在提取主贴内容并准备预览...</div>
      </div>
    `;

    const close = () => {
      document.removeEventListener("keydown", onKeydown);
      document.documentElement.classList.remove("codex-word-share-open");
      modal.remove();
    };
    const onKeydown = (e) => {
      if (e.key === "Escape") {
        e.preventDefault();
        close();
      }
    };

    document.documentElement.classList.add("codex-word-share-open");
    document.addEventListener("keydown", onKeydown);
    document.body.appendChild(modal);

    const statusEl = modal.querySelector(".codex-share-status");
    const stageEl = modal.querySelector(".codex-share-stage");
    const copyBtn = modal.querySelector('[data-act="copy"]');
    const downloadBtn = modal.querySelector('[data-act="download"]');
    const supGroup = modal.querySelector('[data-group="supplements"]');
    let cardEl = null;
    let postTitle = "word-share";
    let pendingImages = Promise.resolve();
    const imageCache = new Map();

    const setStatus = (text, isError = false) => {
      statusEl.textContent = text;
      statusEl.classList.toggle("is-error", isError);
    };

    const syncControls = () => {
      modal.querySelectorAll("[data-group]").forEach((group) => {
        const key = group.dataset.group;
        group.querySelectorAll(".codex-share-opt").forEach((btn) => {
          btn.classList.toggle("is-on", btn.dataset.val === state[key]);
        });
      });
      if (cardEl) {
        Object.entries(state).forEach(([k, v]) => {
          cardEl.dataset[k] = v;
        });
        const wc = cardEl.querySelector(".ws-word-count");
        if (wc) wc.textContent = `${countShareCardWords(cardEl)} 个字`;
      }
    };

    syncControls();
    modal.querySelector(".codex-share-close").addEventListener("click", close);
    modal.addEventListener("click", (e) => {
      if (e.target === modal || e.target === stageEl) close();
    });
    modal.querySelector(".codex-share-controls").addEventListener("click", (e) => {
      const btn = e.target.closest(".codex-share-opt");
      const group = btn?.closest("[data-group]");
      if (!btn || !group) return;
      state[group.dataset.group] = btn.dataset.val;
      syncControls();
    });

    let post = null;
    try {
      post = await extractPost();
    } catch (err) {
      if (!modal.isConnected) return;
      setStatus("提取失败", true);
      stageEl.innerHTML = `<div class="codex-share-msg">无法获取主贴内容：${wordEscapeHtml(err?.message || "请刷新页面后重试")}</div>`;
      return;
    }

    if (!modal.isConnected) return;
    if (!post) {
      setStatus("未找到主贴", true);
      stageEl.innerHTML = '<div class="codex-share-msg">当前页面未检测到主贴内容，请在帖子详情页重试。</div>';
      return;
    }

    postTitle = post.title || "word-share";
    if (post.supplements?.length) supGroup.style.display = "inline-flex";

    cardEl = buildWordShareCard(post, state);
    const frame = document.createElement("div");
    frame.className = "codex-share-frame";
    const frameShadow = frame.attachShadow({ mode: "open" });
    const frameStyle = document.createElement("style");
    frameStyle.textContent = WORD_SHARE_CARD_CSS;
    frameShadow.append(frameStyle, cardEl);
    stageEl.innerHTML = "";
    stageEl.appendChild(frame);
    syncControls();

    copyBtn.disabled = false;
    downloadBtn.disabled = false;
    setStatus("正在准备图片...");

    pendingImages = inlineShareImages(cardEl, imageCache, (done, total, failed) => {
      if (!modal.isConnected) return;
      if (total === 0) {
        setStatus("已就绪");
      } else if (done < total) {
        setStatus(`图片加载中 ${done}/${total}...`);
      } else if (failed > 0) {
        setStatus(`已就绪（${failed} 张图片用占位替代）`);
      } else {
        setStatus(`已就绪（${total} 张图片已内联）`);
      }
    });

    copyBtn.addEventListener("click", () => {
      if (!cardEl) return;
      const wordPageWin = typeof unsafeWindow !== "undefined" ? unsafeWindow : window;
      const ClipboardItemCtor = window.ClipboardItem || wordPageWin.ClipboardItem;
      if (!ClipboardItemCtor || !navigator.clipboard?.write) {
        setStatus("当前浏览器不支持剪贴板写图，请点「下载 PNG」", true);
        return;
      }

      copyBtn.disabled = true;
      downloadBtn.disabled = true;
      setStatus("正在生成并复制...");

      const makePng = async () => {
        await pendingImages;
        return await exportCardToPngBlob(cardEl);
      };

      const finish = (ok, err) => {
        if (!modal.isConnected) return;
        copyBtn.disabled = false;
        downloadBtn.disabled = false;
        if (ok) {
          setStatus("已复制图片到剪贴板");
        } else {
          setStatus(`复制失败（${err?.message || "权限受限"}），请点「下载 PNG」`, true);
        }
      };

      try {
        navigator.clipboard
          .write([new ClipboardItemCtor({ "image/png": makePng() })])
          .then(() => finish(true), async (err) => {
            try {
              const blob = await makePng();
              await navigator.clipboard.write([new ClipboardItemCtor({ "image/png": blob })]);
              finish(true);
            } catch (e2) {
              finish(false, e2 || err);
            }
          });
      } catch (err) {
        makePng()
          .then((blob) => navigator.clipboard.write([new ClipboardItemCtor({ "image/png": blob })]))
          .then(() => finish(true), (e2) => finish(false, e2 || err));
      }
    });

    downloadBtn.addEventListener("click", async () => {
      if (!cardEl) return;
      copyBtn.disabled = true;
      downloadBtn.disabled = true;
      setStatus("正在导出 PNG...");
      try {
        await pendingImages;
        const blob = await exportCardToPngBlob(cardEl);
        const safeName =
          postTitle
            .replace(/[\\/:*?"<>|\r\n]+/g, "_")
            .replace(/\s+/g, " ")
            .trim()
            .slice(0, 60) || "word-share";
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${safeName}.png`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 10000);
        if (modal.isConnected) setStatus("已开始下载 PNG");
      } catch (err) {
        if (modal.isConnected) setStatus(`导出失败：${err?.message || "未知错误"}`, true);
      } finally {
        if (modal.isConnected) {
          copyBtn.disabled = false;
          downloadBtn.disabled = false;
        }
      }
    });
  };
  /* ===== Word 界面结束 ===== */

  const home = "/";
  const create = "/new-discussion";
  let manualToggleUntil = 0;
  let shareController = null;

  document.documentElement.classList.add("codex-word-theme", "codex-word-nodeseek");

  const style = document.createElement("style");
  style.id = "codex-nsk-moyu-style";
  style.textContent = `${WORD_CHROME_CSS}
    /*
     * 两站头像地址统一包含 /avatar/；类名选择器兼容首页、帖子和侧栏。
     * 只包含头像的外层一并收起，正文图片与站点图标不受影响。
     */
    :where(
      img.avatar-normal,
      img.avatar-small,
      img.avatar-large,
      img[src*="/avatar/"]
    ),
    :where(
      .post-list-item > a:has(> img[src*="/avatar/"]),
      .post-list-item > a:has(> img[class*="avatar"]),
      .user-head > a:has(> img[src*="/avatar/"]),
      .user-head > a:has(> img[class*="avatar"]),
      .avatar-wrapper:has(img[src*="/avatar/"]),
      .avatar-wrapper:has(img[class*="avatar"])
    ) {
      display: none !important;
    }

    :root {
      --word-link: #0563c1;
      --word-ink: #242424;
      --word-line: #dedede;
      --word-workspace: #f5f5f5;
      --word-paper: #fff;
    }

    html.codex-word-theme {
      background: var(--word-workspace) !important;
    }

    html.codex-word-theme body {
      box-sizing: border-box !important;
      margin: 0 !important;
      padding-top: var(--word-ui-height) !important;
      padding-bottom: var(--word-status-height) !important;
      background: var(--word-workspace) !important;
      background-image: none !important;
      color: var(--word-ink) !important;
      font-family: Aptos, Calibri, "Segoe UI", "Microsoft YaHei", sans-serif !important;
      transition: padding-top 180ms ease;
    }

    html.codex-word-theme img {
      max-width: 100%;
      height: auto;
    }

    /* NodeSeek / DeepFlood：保留原生入口，只把它们排进 Word 工作区。 */
    html.codex-word-nodeseek body > footer,
    html.codex-word-nodeseek #fast-nav-button-group {
      display: none !important;
    }

    html.codex-word-nodeseek body > header {
      position: sticky !important;
      z-index: 2 !important;
      top: var(--word-ui-height) !important;
      right: auto !important;
      left: auto !important;
      display: block !important;
      width: 100% !important;
      height: 44px !important;
      background: #fff !important;
      border-bottom: 1px solid #d2d2d2 !important;
      box-shadow: none !important;
      transition: top 180ms ease;
    }

    html.codex-word-nodeseek body > header #nsk-head {
      display: flex !important;
      align-items: center !important;
      width: min(1320px, calc(100% - 32px)) !important;
      max-width: none !important;
      height: 44px !important;
      margin: 0 auto !important;
      gap: 12px;
    }

    html.codex-word-nodeseek body > header .site-title {
      position: static !important;
      display: flex !important;
      align-items: center !important;
      flex: 0 0 auto;
      margin: 0 !important;
      white-space: nowrap;
    }

    html.codex-word-nodeseek body > header .search-box {
      position: static !important;
      display: flex !important;
      align-items: center !important;
      width: min(360px, 34vw) !important;
      margin: 0 0 0 auto !important;
    }

    html.codex-word-nodeseek body > header .search-box input {
      width: 100% !important;
      height: 30px !important;
      border: 1px solid #b8b8b8 !important;
      border-radius: 2px !important;
      background: #fff !important;
    }

    html.codex-word-nodeseek body > header :is(#nsx-icon-group, .right-button-group) {
      position: static !important;
      display: flex !important;
      align-items: center !important;
      flex: 0 0 auto;
      margin: 0 !important;
      gap: 4px;
    }

    html.codex-word-nodeseek body > header .color-theme-switcher {
      position: static !important;
      display: flex !important;
      align-items: center !important;
      flex: 0 0 auto;
      margin: 0 0 0 4px !important;
    }

    html.codex-word-nodeseek #nsk-frame {
      box-sizing: border-box !important;
      width: 100% !important;
      margin-top: 0 !important;
      min-height: calc(100vh - var(--word-ui-height) - var(--word-status-height)) !important;
      padding: 20px 16px 72px !important;
      background: var(--word-workspace) !important;
    }

    html.codex-word-nodeseek #nsk-body {
      display: grid !important;
      grid-template-columns: 150px minmax(0, 1fr) 240px !important;
      align-items: start !important;
      gap: 16px !important;
      width: min(1320px, 100%) !important;
      max-width: none !important;
      margin: 0 auto !important;
      background: transparent !important;
      border-radius: 0 !important;
      box-shadow: none !important;
    }

    html.codex-word-nodeseek #nsk-body:has(> #nsk-body-left:only-child) {
      display: block !important;
      width: min(1080px, 100%) !important;
    }

    html.codex-word-nodeseek :is(#nsk-left-panel-container, #nsk-right-panel-container) {
      position: sticky !important;
      top: calc(var(--word-ui-height) + 58px) !important;
      right: auto !important;
      bottom: auto !important;
      left: auto !important;
      display: block !important;
      box-sizing: border-box !important;
      width: auto !important;
      max-height: calc(100vh - var(--word-ui-height) - var(--word-status-height) - 28px);
      margin: 0 !important;
      overflow: auto;
      transform: none !important;
      scrollbar-width: thin;
      transition: top 180ms ease;
    }

    html.codex-word-nodeseek :is(#nsk-left-panel-container, #nsk-right-panel-container) :is(.nsk-panel, .user-card) {
      width: auto !important;
      margin: 0 0 12px !important;
      padding: 10px !important;
      background: #fff !important;
      border: 1px solid #d5d5d5 !important;
      border-radius: 0 !important;
      box-shadow: 0 1px 3px rgb(0 0 0 / 10%) !important;
    }

    html.codex-word-nodeseek #nsk-left-panel-container .category-list {
      display: block !important;
    }

    html.codex-word-nodeseek #nsk-left-panel-container .category-list a {
      display: flex !important;
      align-items: center !important;
      min-height: 28px;
      padding: 4px 8px !important;
      color: #444 !important;
      text-decoration: none !important;
      border-left: 2px solid transparent;
    }

    html.codex-word-nodeseek #nsk-left-panel-container .category-list a:hover,
    html.codex-word-nodeseek #nsk-left-panel-container .category-list a.active {
      color: var(--word-blue) !important;
      background: #edf3fb !important;
      border-left-color: var(--word-blue);
    }

    html.codex-word-nodeseek #nsk-right-panel-container :is(.btn.new-discussion, a.new-discussion) {
      display: flex !important;
      align-items: center !important;
      justify-content: center !important;
      box-sizing: border-box !important;
      width: 100% !important;
      min-height: 34px;
      margin: 0 0 12px !important;
      color: #fff !important;
      background: var(--word-blue) !important;
      border: 1px solid var(--word-blue) !important;
      border-radius: 2px !important;
      text-decoration: none !important;
    }

    html.codex-word-nodeseek #nsk-right-panel-container :is(input, select, button) {
      box-sizing: border-box !important;
      max-width: 100% !important;
      border-color: #b8b8b8 !important;
      border-radius: 2px !important;
      font-family: inherit !important;
    }

    html.codex-word-nodeseek #nsk-body-left {
      box-sizing: border-box !important;
      width: 100% !important;
      min-width: 0 !important;
      min-height: 1060px;
      margin: 0 !important;
      padding: 44px 42px 64px !important;
      background: var(--word-paper) !important;
      border: 1px solid #d0d0d0;
      box-shadow: 0 2px 8px rgb(0 0 0 / 18%);
    }

    html.codex-word-nodeseek #nsk-body-left :is(
      .post-list,
      .nsk-post-wrapper,
      .nsk-post,
      .comment-container,
      .comments,
      .content-item,
      .nsk-panel
    ) {
      background: transparent !important;
      border-radius: 0 !important;
      box-shadow: none !important;
    }

    html.codex-word-nodeseek #nsk-body-left :is(.post-list > li, .content-item) {
      border-right: 0 !important;
      border-bottom: 1px solid var(--word-line) !important;
      border-left: 0 !important;
    }

    html.codex-word-nodeseek #nsk-body-left .post-list > li {
      padding: 13px 8px !important;
    }

    html.codex-word-nodeseek #nsk-body-left .content-item {
      padding-right: 8px !important;
      padding-left: 8px !important;
    }

    html.codex-word-nodeseek #nsk-body-left .post-content {
      color: var(--word-ink) !important;
      font: 16px/1.78 Aptos, Calibri, "Segoe UI", "Microsoft YaHei", sans-serif !important;
    }

    html.codex-word-nodeseek #nsk-body-left :is(input, textarea, select, button, .CodeMirror) {
      border-color: #b8b8b8 !important;
      border-radius: 2px !important;
      font-family: inherit !important;
    }

    html.codex-word-nodeseek #nsk-body-left .post-list-controler {
      display: flex !important;
      align-items: center !important;
      justify-content: space-between !important;
      gap: 12px;
      margin-bottom: 12px !important;
    }

    html.codex-word-nodeseek #nsk-body-left [role="navigation"][aria-label="pagination"] {
      display: flex !important;
      align-items: center !important;
      justify-content: center !important;
      gap: 3px;
    }

    html.codex-word-nodeseek #nsk-body-left [role="navigation"][aria-label="pagination"] > * {
      min-width: 28px;
      min-height: 28px;
      padding: 5px 7px !important;
      color: #444 !important;
      background: #fff !important;
      border: 1px solid #d5d5d5 !important;
      border-radius: 2px !important;
      text-align: center;
      text-decoration: none !important;
    }

    html.codex-word-nodeseek #nsk-body-left [role="navigation"][aria-label="pagination"] > :is(.pager-cur, [aria-current="page"]) {
      color: #fff !important;
      background: var(--word-blue) !important;
      border-color: var(--word-blue) !important;
    }

    html.codex-word-nodeseek #nsk-frame-block:not(:empty) {
      display: block !important;
      box-sizing: border-box !important;
      width: min(1080px, 100%) !important;
      max-width: none !important;
      margin: 0 auto !important;
    }

    html.codex-word-nodeseek #user-setting-panel {
      box-sizing: border-box !important;
      width: 100% !important;
      max-width: none !important;
      min-height: 900px;
      margin: 0 !important;
      padding: 34px 48px 56px !important;
      background: var(--word-paper) !important;
      border: 1px solid #d0d0d0 !important;
      border-radius: 0 !important;
      box-shadow: 0 2px 8px rgb(0 0 0 / 18%) !important;
    }

    html.codex-word-nodeseek #user-setting-panel .selector {
      display: grid !important;
      grid-template-columns: 190px minmax(0, 1fr) !important;
      align-items: start !important;
      gap: 28px;
    }

    html.codex-word-nodeseek #user-setting-panel .selector-left-side {
      width: auto !important;
      background: #f7f7f7 !important;
      border: 1px solid #dedede !important;
    }

    html.codex-word-nodeseek #user-setting-panel .selector-right-side {
      width: auto !important;
      min-width: 0 !important;
    }

    /* 论坛操作的两层容器不占位，按钮直接排进功能区（窄屏时按三行排列）。 */
    :is(.codex-word-native-actions, .codex-word-compose-actions) {
      display: contents;
    }

    html.codex-word-nodeseek .md-editor.codex-word-floating-reply {
      position: fixed !important;
      z-index: 2147483645 !important;
      right: auto !important;
      bottom: var(--word-status-height) !important;
      left: var(--codex-reply-left, 8px) !important;
      box-sizing: border-box !important;
      width: var(--codex-reply-width, calc(100vw - 16px)) !important;
      max-width: none !important;
      max-height: calc(100vh - var(--word-ui-height) - var(--word-status-height) - 24px) !important;
      margin: 0 !important;
      overflow: auto !important;
      transform: none !important;
      background: #fff !important;
      border: 1px solid #b7b7b7 !important;
      box-shadow: 0 10px 30px rgb(0 0 0 / 24%) !important;
    }

    html.codex-word-nodeseek .md-editor.codex-word-floating-reply:has(> #editor-body.fullscreen-editor) {
      height: calc(100vh - var(--word-ui-height) - var(--word-status-height) - 24px) !important;
      overflow: hidden !important;
    }

    html.codex-word-nodeseek .md-editor.codex-word-floating-reply > #editor-body.fullscreen-editor {
      position: static !important;
      width: 100% !important;
      height: 100% !important;
      z-index: auto !important;
    }

    .codex-word-close-editor {
      flex: 0 0 auto;
    }

    /*
     * Word 界面相当于窗口边框：锚点跳转停在功能区和顶部导航之下；
     * 原本铺满视口的看图层、确认框、搜索层、面板和全屏编辑器排进功能区和状态栏之间。
     */
    html.codex-word-nodeseek {
      scroll-padding-top: calc(var(--word-ui-height) + 44px + 8px);
      scroll-padding-bottom: var(--word-status-height);
    }

    html.codex-word-nodeseek :is(
      .image-box,
      .msc-confirm,
      .search-overlay,
      .stardust-panel.with-mask,
      .vote-panel.with-mask,
      #left-slide-panel,
      #editor-body.fullscreen-editor
    ) {
      top: var(--word-ui-height) !important;
      bottom: var(--word-status-height) !important;
      height: auto !important;
    }

    /* 看图层原本用 top: 50% 加 translateY(-50%) 垂直居中，上下贴边后只保留水平居中。 */
    html.codex-word-nodeseek .image-box {
      transform: translateX(-50%) !important;
    }

    /* 头像裁剪框固定 330px 高、上下 auto 居中，只收窄居中的范围。 */
    html.codex-word-nodeseek .vue-image-crop-upload .vicp-wrap {
      top: var(--word-ui-height) !important;
      bottom: var(--word-status-height) !important;
    }

    html.codex-word-nodeseek:has(body.dark-layout) {
      --word-link: #75b7ff;
      --word-ink: #f3f3f3;
      --word-line: #454545;
      --word-workspace: #1f1f1f;
      --word-paper: #252526;
      color-scheme: dark;
    }

    html.codex-word-nodeseek:has(body.dark-layout) body > header,
    html.codex-word-nodeseek:has(body.dark-layout) :is(
      #nsk-left-panel-container,
      #nsk-right-panel-container
    ) :is(.nsk-panel, .user-card),
    html.codex-word-nodeseek:has(body.dark-layout) .md-editor.codex-word-floating-reply {
      color: var(--word-ink) !important;
      background: var(--word-paper) !important;
      border-color: var(--word-line) !important;
    }

    html.codex-word-nodeseek:has(body.dark-layout) body > header .search-box input,
    html.codex-word-nodeseek:has(body.dark-layout) #nsk-body-left [role="navigation"][aria-label="pagination"] > * {
      color: var(--word-ink) !important;
      background: #333 !important;
      border-color: #555 !important;
    }

    html.codex-word-nodeseek:has(body.dark-layout) #nsk-left-panel-container .category-list a {
      color: var(--word-ink) !important;
    }

    html.codex-word-nodeseek:has(body.dark-layout) #nsk-left-panel-container .category-list :is(a:hover, a.active) {
      color: #75b7ff !important;
      background: #333a44 !important;
      border-left-color: #75b7ff;
    }

    html.codex-word-nodeseek:has(body.dark-layout) :is(
      #nsk-body-left,
      #user-setting-panel,
      #user-setting-panel .selector-left-side
    ) {
      color: var(--word-ink) !important;
      background: var(--word-paper) !important;
      border-color: var(--word-line) !important;
    }

    @media (max-width: 1050px) {
      html.codex-word-nodeseek #nsk-body {
        grid-template-columns: 1fr !important;
      }

      html.codex-word-nodeseek :is(#nsk-left-panel-container, #nsk-right-panel-container) {
        position: static !important;
        max-height: none;
      }

      /* 单栏时和原站一样收起左侧分区栏，正文排在最前；分区入口还在顶部导航和右侧栏里。 */
      html.codex-word-nodeseek #nsk-left-panel-container {
        display: none !important;
      }

      html.codex-word-nodeseek #nsk-right-panel-container {
        display: grid !important;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 12px;
      }
    }

    @media (max-width: 760px) {
      html.codex-word-nodeseek #nsk-body-left {
        min-height: 800px;
        padding: 30px 22px 48px !important;
      }

      html.codex-word-nodeseek body > header #nsk-head {
        width: calc(100% - 20px) !important;
        overflow-x: auto;
      }

      html.codex-word-nodeseek body > header .search-box {
        min-width: 190px;
      }

      html.codex-word-nodeseek #nsk-right-panel-container,
      html.codex-word-nodeseek #user-setting-panel .selector {
        grid-template-columns: 1fr !important;
      }

      html.codex-word-nodeseek #user-setting-panel {
        padding: 28px 22px 44px !important;
      }
    }

    @media print {
      html.codex-word-theme body {
        padding: 0 !important;
        background: #fff !important;
      }

      html.codex-word-nodeseek #nsk-body-left {
        border: 0 !important;
        box-shadow: none !important;
      }
    }

    @media (prefers-reduced-motion: reduce) {
      html.codex-word-theme body,
      html.codex-word-nodeseek body > header,
      html.codex-word-nodeseek :is(#nsk-left-panel-container, #nsk-right-panel-container) {
        transition: none !important;
      }
    }
  `;
  (document.head || document.documentElement).append(style);

  const postActions = [
    { label: "点赞", icon: "like", matches: (item) => item.title === "点赞" },
    { label: "鸡腿", icon: "drumstick", matches: (item) => item.title === "加鸡腿" },
    { label: "点踩", icon: "dislike", matches: (item) => item.title === "反对" },
    { label: "收藏", icon: "star", matches: (item) => item.title === "收藏" },
    { label: "引用", icon: "quote", matches: (item) => item.textContent.trim() === "引用" },
    { label: "回复", icon: "reply", matches: (item) => item.textContent.trim() === "回复" },
  ];

  const composeSites = [
    {
      key: "ns",
      label: "NS 发帖",
      host: "nodeseek.com",
      href: "https://www.nodeseek.com/new-discussion",
    },
    {
      key: "df",
      label: "DF 发帖",
      host: "deepflood.com",
      href: "https://www.deepflood.com/new-discussion",
    },
  ];

  const syncComposeActions = (group) => {
    const path = location.pathname;
    const isPost = /^\/post-\d+(?:-\d+)?\/?$/.test(path);
    const isForumList =
      path === "/" || /^\/page-\d+\/?$/.test(path) || /^\/categories(?:\/|$)/.test(path);
    const targets = isPost
      ? composeSites.filter((site) => location.hostname.endsWith(site.host))
      : isForumList
        ? composeSites
        : [];
    const signature = targets.map((site) => site.key).join(",");
    let toolbar = group.querySelector(".codex-word-compose-actions");

    if (!targets.length) {
      toolbar?.remove();
      delete group.dataset.composeSites;
      return;
    }
    if (toolbar && group.dataset.composeSites === signature) return;

    toolbar?.remove();
    toolbar = document.createElement("nav");
    toolbar.className = "codex-word-compose-actions";
    toolbar.setAttribute("aria-label", "论坛发帖快捷入口");

    targets.forEach((site) => {
      toolbar.append(wordCommand({ icon: "compose", label: site.label, href: site.href }));
    });

    group.dataset.composeSites = signature;
    group.prepend(toolbar);
  };

  const findPostAction = (action) => {
    const menu = document.querySelector("#nsk-body-left .content-item[id='0'] .comment-menu");
    return [...(menu?.querySelectorAll(".menu-item") || [])].find(action.matches);
  };

  const syncPostActions = () => {
    const group = document.getElementById("codex-word-actions");
    if (!group) return;

    const mainPost = document.querySelector("#nsk-body-left .content-item[id='0'] .post-content");
    const wordCount = mainPost ? [...mainPost.innerText.replace(/\s+/g, "")].length : 0;
    const wordCountLabel = document.getElementById("codex-word-count");
    if (wordCountLabel?.textContent !== `${wordCount} 个字`) {
      wordCountLabel.textContent = `${wordCount} 个字`;
    }

    const isPost = /^\/post-\d+(?:-\d+)?\/?$/.test(location.pathname);
    shareController?.setShareReady(isPost);

    syncComposeActions(group);
    const sources = postActions.map(findPostAction);
    const available = sources.some(Boolean);

    let toolbar = group.querySelector(".codex-word-native-actions");
    if (!available) {
      toolbar?.remove();
      return;
    }

    if (!toolbar) {
      toolbar = document.createElement("div");
      toolbar.className = "codex-word-native-actions";
      toolbar.setAttribute("role", "toolbar");
      toolbar.setAttribute("aria-label", "主贴快捷操作");

      postActions.forEach((action) => {
        const button = wordCommand({ icon: action.icon, label: action.label });
        button.addEventListener("click", () => findPostAction(action)?.click());
        toolbar.append(button);
      });
      group.append(toolbar);
    }

    [...toolbar.children].forEach((button, index) => {
      const action = postActions[index];
      const source = sources[index];
      const value = source?.querySelector("span")?.textContent.trim();
      const text = `${action.label}${value && value !== action.label ? ` ${value}` : ""}`;
      const label = button.querySelector(".codex-word-label");
      button.disabled = !source;
      if (label.textContent !== text) label.textContent = text;
    });
  };

  const setupFloatingReply = () => {
    if (!/^\/post-\d+(?:-\d+)?\/?$/.test(location.pathname)) return;

    const align = () => {
      const editor = document.querySelector(".md-editor.codex-word-floating-reply");
      const paper = document.querySelector("#nsk-body-left");
      if (!editor || !paper) return;
      const rect = paper.getBoundingClientRect();
      editor.style.setProperty("--codex-reply-left", `${rect.left}px`);
      editor.style.setProperty("--codex-reply-width", `${rect.width}px`);
    };

    const close = (editor) => {
      editor.classList.remove("codex-word-floating-reply");
      editor.querySelector(".fullscreen-editor")?.classList.remove("fullscreen-editor");
      editor.querySelector(".split-view-container")?.classList.remove("split-view-container");
      editor.querySelector(".codex-word-close-editor")?.remove();
    };

    const open = () => {
      const editor = document.querySelector(".md-editor");
      if (!editor) return;
      const source = editor.querySelector("#editor-body .window_header > :last-child");
      if (!source) return;

      editor.classList.add("codex-word-floating-reply");
      if (!editor.querySelector(".codex-word-close-editor")) {
        const button = source.cloneNode(true);
        button.removeAttribute("id");
        button.classList.add("codex-word-close-editor");
        button.title = "关闭回复窗口";
        button.setAttribute("aria-label", "关闭回复窗口");
        const icon = button.querySelector("span");
        if (icon) {
          icon.className = "i-icon i-icon-close";
          icon.innerHTML =
            '<svg width="16" height="16" viewBox="0 0 48 48" fill="none"><path d="M8 8L40 40M8 40L40 8" stroke="currentColor" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/></svg>';
        }
        button.addEventListener("click", (event) => {
          event.preventDefault();
          event.stopPropagation();
          close(editor);
        });
        source.after(button);
      }

      requestAnimationFrame(() => {
        align();
        const cmEl = editor.querySelector(".CodeMirror");
        (cmEl?.wrappedJSObject?.CodeMirror || cmEl?.CodeMirror)?.refresh();
      });
    };

    window.addEventListener("resize", align);
    document.addEventListener(
      "click",
      (event) => {
        const item = event.target.closest(".menu-item");
        if (!item) return;
        const action = item.title || item.textContent.trim();
        if (["引用", "回复", "编辑"].includes(action)) open();
      },
      true,
    );
  };

  const setupAutoHideRibbon = () => {
    let anchorY = window.scrollY;
    let ignoreUntil = 0;
    let queued = false;

    const update = () => {
      queued = false;
      const y = Math.max(0, window.scrollY);
      const delta = y - anchorY;

      if (performance.now() < manualToggleUntil) {
        anchorY = y;
        return;
      }

      if (y <= 48) {
        document.documentElement.classList.remove("codex-word-ribbon-hidden");
        anchorY = y;
        return;
      }

      if (performance.now() < ignoreUntil || Math.abs(delta) < 12) return;

      const hidden = delta > 0;
      const changed =
        document.documentElement.classList.contains("codex-word-ribbon-hidden") !== hidden;
      document.documentElement.classList.toggle("codex-word-ribbon-hidden", hidden);
      anchorY = y;
      if (changed) ignoreUntil = performance.now() + 220;
    };

    window.addEventListener(
      "scroll",
      () => {
        if (queued) return;
        queued = true;
        requestAnimationFrame(update);
      },
      { passive: true },
    );
  };

  const extractSharePost = async () => {
    const match = location.pathname.match(/^\/post-(\d+)(?:-(\d+))?\/?$/);
    if (!match) return null;
    const postId = match[1];
    const siteName = location.hostname.includes("deepflood") ? "DeepFlood" : "NodeSeek";
    const canonicalUrl = `${location.origin}/post-${postId}-1`;
    const ribbonActions = [
      { icon: "compose", label: "发帖" },
      { icon: "like", label: "点赞" },
      { icon: "drumstick", label: "鸡腿" },
      { icon: "star", label: "收藏" },
      { icon: "reply", label: "回复" },
    ];

    const readFromDoc = (doc, isLiveDom) => {
      const post0 = doc.querySelector("#nsk-body-left .content-item[id='0']");
      const contentEl = post0?.querySelector(".post-content");
      if (!post0 || !contentEl) return null;

      const titleEl = doc.querySelector(
        ".nsk-post .post-title h1, .nsk-post h1.post-title, #nsk-body-left h1.post-title, #nsk-body-left .post-title, #nsk-body-left h1",
      );
      const title =
        extractTextWithEmoji(titleEl) ||
        (doc.title || document.title).replace(/\s*[-–|]\s*(NodeSeek|DeepFlood).*$/i, "").trim();
      const category =
        doc
          .querySelector('#nsk-body-left a[href^="/categories/"], #nsk-body-left .post-category, .nsk-post a[href^="/categories/"]')
          ?.textContent.trim() || "";
      const author =
        post0.querySelector('.author-name, a[href^="/space/"], .user-head a[href^="/space/"]')?.textContent.trim() || "";
      const timeEl = post0.querySelector(".date-created time, time[datetime], .date-created, .post-time");
      const time =
        timeEl?.getAttribute("datetime") || timeEl?.getAttribute("title") || timeEl?.textContent.trim() || "";
      const tags = [
        ...new Set(
          [...doc.querySelectorAll('#nsk-body-left .post-tag, #nsk-body-left a[href^="/tags/"], #nsk-body-left .tag-item')]
            .map((e) => e.textContent.trim())
            .filter(Boolean),
        ),
      ];

      return {
        siteKey: "nodeseek",
        siteName,
        title,
        url: canonicalUrl,
        category,
        author,
        time,
        tags,
        contentEl,
        isLiveDom,
        baseUrl: isLiveDom ? location.href : canonicalUrl,
        spoilerStyle: "bar",
        ribbonActions,
      };
    };

    const liveResult = readFromDoc(document, true);
    if (liveResult) return liveResult;

    const res = await fetch(`/post-${postId}-1`, { credentials: "include" });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const html = await res.text();
    const parsedDoc = new DOMParser().parseFromString(html, "text/html");
    return readFromDoc(parsedDoc, false);
  };

  const mount = () => {
    if (!document.body || document.getElementById("codex-word-ui")) return;

    shareController = createWordChrome({
      home,
      insert: create,
      onShare: () => openWordShareModal(extractSharePost),
      onToggle: () => {
        manualToggleUntil = performance.now() + 250;
      },
    });

    // 站点切换深色时给 body 加 dark-layout，Word 界面跟着换成深色。
    const syncDark = () =>
      document.documentElement.classList.toggle("codex-word-dark", document.body.classList.contains("dark-layout"));
    syncDark();
    new MutationObserver(syncDark).observe(document.body, { attributes: true, attributeFilter: ["class"] });

    syncPostActions();
    setupFloatingReply();
    setupAutoHideRibbon();
    let syncQueued = false;
    new MutationObserver(() => {
      if (syncQueued) return;
      syncQueued = true;
      requestAnimationFrame(() => {
        syncQueued = false;
        syncPostActions();
      });
    }).observe(document.body, { childList: true, subtree: true, characterData: true });
  };

  if (document.body) {
    mount();
  } else {
    document.addEventListener("DOMContentLoaded", mount, { once: true });
  }
})();
