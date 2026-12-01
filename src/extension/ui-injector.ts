import {
  DetectedTurn,
  detectTurnElements,
  findHeaderActionTarget,
  findMessageActionAnchor,
  isEditableElement,
} from "../dom/dom-detector";

const HEADER_BTN_ATTR = "data-cgpt-docx-header-btn";
const MSG_BTN_ATTR = "data-cgpt-docx-msg-btn";
const STYLE_ID = "cgpt-docx-exporter-injected-styles";

const WORD_DOC_ICON_SVG = `
<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
  <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
  <polyline points="14 2 14 8 20 8"/>
  <path d="M8.5 13.5l1.3 4.5 1.4-3.3 1.4 3.3 1.3-4.5"/>
</svg>
`;

export interface UiInjectorCallbacks {
  onExportConversation: () => Promise<void>;
  onExportMessage: (turn: DetectedTurn) => Promise<void>;
}

function isOrInsideEditable(el: HTMLElement): boolean {
  if (isEditableElement(el) || el.classList.contains("ProseMirror")) return true;
  return Boolean(el.closest('[contenteditable="true"], [contenteditable="plaintext-only"], .ProseMirror'));
}

function findOutermostEditable(el: HTMLElement): HTMLElement | null {
  let current: HTMLElement | null = el;
  let outermost: HTMLElement | null = isOrInsideEditable(el) ? el : null;
  while (current?.parentElement) {
    if (isEditableElement(current.parentElement) || current.parentElement.classList.contains("ProseMirror")) {
      outermost = current.parentElement;
    }
    current = current.parentElement;
  }
  return outermost;
}

export class ChatGptUiInjector {
  private observer: MutationObserver | null = null;
  private debounceTimer: number | null = null;
  private readonly callbacks: UiInjectorCallbacks;
  private readonly injectedTurnButtons = new WeakMap<HTMLElement, HTMLButtonElement>();

  constructor(callbacks: UiInjectorCallbacks) {
    this.callbacks = callbacks;
  }

  public start(): void {
    this.ensureStyles();
    this.injectAll();

    if (!this.observer && document.body) {
      this.observer = new MutationObserver((mutations) => {
        // Ignore mutations triggered solely by our own injected UI elements
        const onlyOwnUi = mutations.every((m) => {
          const targetEl = m.target instanceof Element ? m.target : m.target.parentElement;
          return Boolean(targetEl?.closest?.("[data-cgpt-docx-ui]"));
        });
        if (onlyOwnUi) return;

        if (this.debounceTimer !== null) {
          window.clearTimeout(this.debounceTimer);
        }
        this.debounceTimer = window.setTimeout(() => {
          this.injectAll();
        }, 180);
      });
      this.observer.observe(document.body, {
        childList: true,
        subtree: true,
      });
    }
  }

  public stop(): void {
    if (this.debounceTimer !== null) {
      window.clearTimeout(this.debounceTimer);
      this.debounceTimer = null;
    }
    this.observer?.disconnect();
    this.observer = null;
  }

  private ensureStyles(): void {
    if (document.getElementById(STYLE_ID)) return;
    const style = document.createElement("style");
    style.id = STYLE_ID;
    style.textContent = `
      .cgpt-docx-header-btn {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        height: 32px;
        padding: 0 10px;
        border-radius: 9999px;
        border: 1px solid rgba(128, 128, 128, 0.28);
        background: transparent;
        color: inherit;
        font-size: 12.5px;
        font-weight: 500;
        cursor: pointer;
        transition: background-color 140ms ease, border-color 140ms ease, opacity 140ms ease;
        white-space: nowrap;
        flex-shrink: 0;
      }
      .cgpt-docx-header-btn:hover {
        background: rgba(128, 128, 128, 0.14);
        border-color: rgba(128, 128, 128, 0.45);
      }
      .cgpt-docx-header-btn:disabled {
        opacity: 0.5;
        cursor: wait;
      }
      .cgpt-docx-floating-btn {
        position: fixed;
        top: 12px;
        right: 16px;
        z-index: 99999;
        background: rgba(16, 163, 127, 0.94);
        color: #ffffff;
        border: none;
        box-shadow: 0 4px 14px rgba(0, 0, 0, 0.22);
      }
      .cgpt-docx-floating-btn:hover {
        background: rgba(13, 138, 107, 1);
      }
      .cgpt-docx-msg-btn {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        width: 28px;
        height: 28px;
        border-radius: 8px;
        border: none;
        background: transparent;
        color: inherit;
        opacity: 0.72;
        cursor: pointer;
        transition: background-color 140ms ease, opacity 140ms ease;
        padding: 0;
      }
      .cgpt-docx-msg-btn:hover {
        background: rgba(128, 128, 128, 0.16);
        opacity: 1;
      }
      .cgpt-docx-msg-corner-wrap {
        display: flex;
        align-items: center;
        justify-content: flex-end;
        gap: 4px;
        margin-top: 6px;
        padding: 0 4px;
        opacity: 0.78;
        transition: opacity 150ms ease;
      }
      .cgpt-docx-msg-corner-label {
        font-size: 11px;
        opacity: 0.75;
      }
      .cgpt-docx-msg-corner-wrap .cgpt-docx-msg-btn {
        width: auto;
        padding: 0 8px;
        gap: 5px;
        border: 1px solid rgba(128, 128, 128, 0.24);
      }
      .cgpt-docx-msg-corner-wrap:hover,
      .cgpt-docx-msg-corner-wrap:focus-within {
        opacity: 1;
      }
    `;
    document.head.appendChild(style);
  }

  public injectAll(): void {
    this.injectHeaderButton();
    this.injectMessageButtons();
  }

  private injectHeaderButton(): void {
    const target = findHeaderActionTarget(document);
    const existing = document.querySelector<HTMLButtonElement>(`[${HEADER_BTN_ATTR}]`);

    if (target) {
      if (existing && target.contains(existing)) {
        return;
      }
      if (existing) {
        existing.remove();
      }
      const btn = this.createHeaderButton(false);
      target.insertBefore(btn, target.firstChild);
      return;
    }

    // Fallback floating pill when header bar isn't detected
    const { turns } = detectTurnElements(document);
    if (turns.length > 0 && !existing) {
      const btn = this.createHeaderButton(true);
      document.body.appendChild(btn);
    } else if (turns.length === 0 && existing?.classList.contains("cgpt-docx-floating-btn")) {
      existing.remove();
    }
  }

  private createHeaderButton(floating: boolean): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.setAttribute(HEADER_BTN_ATTR, "true");
    btn.setAttribute("data-cgpt-docx-ui", "true");
    btn.className = floating
      ? "cgpt-docx-header-btn cgpt-docx-floating-btn"
      : "cgpt-docx-header-btn";
    btn.title = "Export entire conversation to Microsoft Word (.docx)";
    btn.innerHTML = `${WORD_DOC_ICON_SVG}<span>Export .docx</span>`;

    btn.addEventListener("click", async (e) => {
      e.preventDefault();
      e.stopPropagation();
      btn.disabled = true;
      try {
        await this.callbacks.onExportConversation();
      } finally {
        btn.disabled = false;
      }
    });

    return btn;
  }

  private findExistingMessageButton(turnEl: HTMLElement): HTMLButtonElement | null {
    const tracked = this.injectedTurnButtons.get(turnEl);
    if (tracked && tracked.isConnected) {
      return tracked;
    }
    const inside = turnEl.querySelector<HTMLButtonElement>(`[${MSG_BTN_ATTR}]`);
    if (inside) return inside;

    const outer = findOutermostEditable(turnEl) ?? turnEl;
    const nextSib = outer.nextElementSibling;
    if (nextSib?.hasAttribute("data-cgpt-docx-ui")) {
      return nextSib.querySelector<HTMLButtonElement>(`[${MSG_BTN_ATTR}]`);
    }
    return null;
  }

  private injectMessageButtons(): void {
    const { turns } = detectTurnElements(document);
    for (const turn of turns) {
      const existingBtn = this.findExistingMessageButton(turn.element);
      const anchor = findMessageActionAnchor(turn.element);

      if (existingBtn) {
        this.injectedTurnButtons.set(turn.element, existingBtn);
        // If ChatGPT mounted the native action bar after we added a fallback corner wrapper, move into the action bar
        const cornerWrap = existingBtn.closest(".cgpt-docx-msg-corner-wrap");
        if (anchor && cornerWrap && !isOrInsideEditable(anchor)) {
          existingBtn.innerHTML = WORD_DOC_ICON_SVG;
          anchor.appendChild(existingBtn);
          cornerWrap.remove();
        }
        continue;
      }

      const btn = document.createElement("button");
      btn.type = "button";
      btn.setAttribute(MSG_BTN_ATTR, turn.turnKey);
      btn.setAttribute("data-cgpt-docx-ui", "true");
      btn.className = "cgpt-docx-msg-btn";
      btn.title = "Export this message to Word (.docx)";
      btn.setAttribute("aria-label", "Export message to Word");
      btn.innerHTML = WORD_DOC_ICON_SVG;

      btn.addEventListener("click", async (e) => {
        e.preventDefault();
        e.stopPropagation();
        btn.disabled = true;
        try {
          await this.callbacks.onExportMessage(turn);
        } finally {
          btn.disabled = false;
        }
      });

      if (anchor && !isOrInsideEditable(anchor)) {
        anchor.appendChild(btn);
        this.injectedTurnButtons.set(turn.element, btn);
        continue;
      }

      // Build fallback corner button wrapper
      btn.innerHTML = `${WORD_DOC_ICON_SVG}<span class="cgpt-docx-msg-corner-label">Export .docx</span>`;
      const wrap = document.createElement("div");
      wrap.className = "cgpt-docx-msg-corner-wrap";
      wrap.setAttribute("data-cgpt-docx-ui", "true");
      wrap.setAttribute("contenteditable", "false");
      wrap.appendChild(btn);

      // CRITICAL: Never append inside a contenteditable / ProseMirror root!
      // ProseMirror's DOMObserver parses appended nodes into editable <p> lines.
      if (isOrInsideEditable(turn.element)) {
        const outerEditable = findOutermostEditable(turn.element) ?? turn.element;
        const parent = outerEditable.parentElement;
        if (parent && parent.tagName.toLowerCase() !== "body" && parent.tagName.toLowerCase() !== "html" && !isOrInsideEditable(parent)) {
          outerEditable.insertAdjacentElement("afterend", wrap);
          this.injectedTurnButtons.set(turn.element, btn);
        }
      } else {
        turn.element.appendChild(wrap);
        this.injectedTurnButtons.set(turn.element, btn);
      }
    }
  }
}
