/**
 * DOM utilities for the Planner grid (DOM extraction fallback).
 */

export const DomUtils = {
  sleep(ms: number): Promise<void> {
    return new Promise((resolve) => setTimeout(resolve, ms));
  },

  waitForElement(selector: string, timeout = 5000): Promise<Element> {
    return new Promise((resolve, reject) => {
      const element = document.querySelector(selector);
      if (element) {
        resolve(element);
        return;
      }

      const observer = new MutationObserver((_mutations, obs) => {
        const el = document.querySelector(selector);
        if (el) {
          obs.disconnect();
          resolve(el);
        }
      });

      observer.observe(document.body, { childList: true, subtree: true });

      setTimeout(() => {
        observer.disconnect();
        reject(new Error(`Timeout waiting for element: ${selector}`));
      }, timeout);
    });
  },

  extractCellText(cell: Element | null): string {
    if (!cell) return "";

    const input = cell.querySelector("input");
    if (input && input.value) {
      return input.value.trim();
    }

    let text = "";
    const walker = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT, null);
    let node: Node | null;
    while ((node = walker.nextNode())) {
      const nodeText = node.textContent?.trim();
      if (nodeText && !nodeText.includes("You can't change") && !nodeText.includes("summary task")) {
        text += nodeText + " ";
      }
    }

    return text.trim();
  },

  extractDate(text: string): string | null {
    if (!text) return null;
    const match = text.match(/(\d{1,2}\/\d{1,2}\/\d{2,4})/);
    return match ? match[1] : null;
  },

  extractPercentage(text: string): number {
    if (!text) return 0;
    const match = text.match(/(\d+)\s*%?/);
    return match ? parseInt(match[1], 10) : 0;
  },

  extractDuration(text: string): string {
    if (!text) return "";
    const match = text.match(/([\d.]+)\s*(days?|d|hours?|h)/i);
    if (match) {
      const num = parseFloat(match[1]);
      const unit = match[2].toLowerCase().startsWith("h") ? "hours" : "days";
      return `${num} ${num === 1 ? unit.slice(0, -1) : unit}`;
    }
    return "";
  },

  mapPriority(text: string): { value: number; label: string } {
    if (!text) return { value: 5, label: "Medium" };
    const priorityMap: Record<string, { value: number; label: string }> = {
      urgent: { value: 1, label: "Urgent" },
      high: { value: 3, label: "High" },
      important: { value: 3, label: "Important" },
      medium: { value: 5, label: "Medium" },
      normal: { value: 5, label: "Normal" },
      low: { value: 9, label: "Low" }
    };
    const match = text.toLowerCase().match(/(urgent|high|important|medium|normal|low)/);
    return match ? priorityMap[match[1]] : { value: 5, label: "Medium" };
  },

  getTaskRows(): Element[] {
    const rows = document.querySelectorAll('[role="row"]');
    return Array.from(rows).filter((row) => !row.querySelector('[role="columnheader"]'));
  },

  async scrollToLoadAll(maxScrolls = 50): Promise<void> {
    const container = document.querySelector('[role="grid"]');
    if (!container) return;

    let lastRowCount = 0;
    let scrollCount = 0;

    while (scrollCount < maxScrolls) {
      const currentRowCount = document.querySelectorAll('[role="row"]').length;
      if (currentRowCount === lastRowCount) break;

      lastRowCount = currentRowCount;
      container.scrollTop = container.scrollHeight;
      await this.sleep(300);
      scrollCount++;
    }

    container.scrollTop = 0;
    await this.sleep(200);
  }
};
