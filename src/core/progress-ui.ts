export type ToastVariant = "progress" | "success" | "error";

export class ExportProgressToast {
  private hostEl: HTMLDivElement | null = null;
  private shadow: ShadowRoot | null = null;
  private titleEl: HTMLDivElement | null = null;
  private detailEl: HTMLDivElement | null = null;
  private barFillEl: HTMLDivElement | null = null;
  private closeTimer: number | null = null;

  private ensureMounted(): void {
    if (this.hostEl && document.body.contains(this.hostEl)) {
      return;
    }
    this.hostEl = document.createElement("div");
    this.hostEl.id = "cgpt-docx-exporter-toast-host";
    this.hostEl.setAttribute("data-cgpt-docx-ui", "true");
    this.shadow = this.hostEl.attachShadow({ mode: "open" });

    const isDark =
      document.documentElement.classList.contains("dark") ||
      window.matchMedia?.("(prefers-color-scheme: dark)").matches;

    const style = document.createElement("style");
    style.textContent = `
      :host {
        position: fixed;
        bottom: 20px;
        right: 20px;
        z-index: 2147483647;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      }
      .card {
        min-width: 280px;
        max-width: 360px;
        padding: 12px 14px;
        border-radius: 12px;
        background: ${isDark ? "#1f242c" : "#ffffff"};
        color: ${isDark ? "#f3f4f6" : "#111827"};
        border: 1px solid ${isDark ? "#334155" : "#e5e7eb"};
        box-shadow: 0 10px 28px rgba(0, 0, 0, ${isDark ? "0.45" : "0.14"});
        display: flex;
        flex-direction: column;
        gap: 6px;
      }
      .row {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
      }
      .title {
        font-size: 13px;
        font-weight: 600;
        line-height: 1.3;
      }
      .detail {
        font-size: 12px;
        color: ${isDark ? "#9ca3af" : "#4b5563"};
        line-height: 1.35;
        word-break: break-word;
      }
      .bar-track {
        width: 100%;
        height: 4px;
        border-radius: 999px;
        background: ${isDark ? "#334155" : "#e5e7eb"};
        overflow: hidden;
        margin-top: 2px;
      }
      .bar-fill {
        height: 100%;
        width: 10%;
        border-radius: 999px;
        background: #10a37f;
        transition: width 160ms ease;
      }
      .card.error .bar-fill {
        background: #ef4444;
      }
      .card.success .bar-fill {
        background: #10a37f;
      }
      .close-btn {
        border: none;
        background: transparent;
        color: inherit;
        cursor: pointer;
        font-size: 14px;
        opacity: 0.65;
        padding: 0 4px;
      }
      .close-btn:hover {
        opacity: 1;
      }
    `;

    const card = document.createElement("div");
    card.className = "card";

    const row = document.createElement("div");
    row.className = "row";

    this.titleEl = document.createElement("div");
    this.titleEl.className = "title";
    row.appendChild(this.titleEl);

    const closeBtn = document.createElement("button");
    closeBtn.className = "close-btn";
    closeBtn.textContent = "✕";
    closeBtn.title = "Dismiss";
    closeBtn.addEventListener("click", () => this.hide());
    row.appendChild(closeBtn);

    this.detailEl = document.createElement("div");
    this.detailEl.className = "detail";

    const track = document.createElement("div");
    track.className = "bar-track";
    this.barFillEl = document.createElement("div");
    this.barFillEl.className = "bar-fill";
    track.appendChild(this.barFillEl);

    card.appendChild(row);
    card.appendChild(this.detailEl);
    card.appendChild(track);

    this.shadow.appendChild(style);
    this.shadow.appendChild(card);
    document.body.appendChild(this.hostEl);
  }

  public show(
    title: string,
    detail: string,
    percent = 15,
    variant: ToastVariant = "progress",
  ): void {
    if (this.closeTimer !== null) {
      window.clearTimeout(this.closeTimer);
      this.closeTimer = null;
    }
    this.ensureMounted();
    const card = this.shadow?.querySelector(".card");
    if (card) {
      card.className = `card ${variant}`;
    }
    if (this.titleEl) this.titleEl.textContent = title;
    if (this.detailEl) this.detailEl.textContent = detail;
    if (this.barFillEl) {
      this.barFillEl.style.width = `${Math.max(4, Math.min(100, percent))}%`;
    }
  }

  public autoHide(delayMs = 3500): void {
    if (this.closeTimer !== null) {
      window.clearTimeout(this.closeTimer);
    }
    this.closeTimer = window.setTimeout(() => this.hide(), delayMs);
  }

  public hide(): void {
    if (this.closeTimer !== null) {
      window.clearTimeout(this.closeTimer);
      this.closeTimer = null;
    }
    if (this.hostEl) {
      this.hostEl.remove();
      this.hostEl = null;
      this.shadow = null;
      this.titleEl = null;
      this.detailEl = null;
      this.barFillEl = null;
    }
  }
}
