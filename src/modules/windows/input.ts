import type { DesktopAction } from "./controls.ts";

export interface Viewport { width: number; height: number }

export async function viewport(tabId: number): Promise<Viewport> {
  const { cssVisualViewport: view } = await chrome.debugger.sendCommand({ tabId }, "Page.getLayoutMetrics") as {
    cssVisualViewport: { clientWidth: number; clientHeight: number; scale: number };
  };
  if (!view || view.scale !== 1 || !(view.clientWidth > 0 && view.clientHeight > 0)) throw new Error("Invalid viewport.");
  return { width: view.clientWidth, height: view.clientHeight };
}

const special: Record<string, number> = {
  Enter: 13, Tab: 9, Escape: 27, Backspace: 8, Delete: 46, Home: 36, End: 35,
  ArrowLeft: 37, ArrowUp: 38, ArrowRight: 39, ArrowDown: 40, PageUp: 33, PageDown: 34
};
const normal = "1234567890-=[]\\;',./" + String.fromCharCode(96);
const shifted = "!@#$%^&*()_+{}|:\"<>?~";
const punctuation = ["Minus", "Equal", "BracketLeft", "BracketRight", "Backslash", "Semicolon", "Quote", "Comma", "Period", "Slash", "Backquote"];
const punctuationVk = [189, 187, 219, 221, 220, 186, 222, 188, 190, 191, 192];

function physicalKey(key: string) {
  if (Object.hasOwn(special, key)) return { code: key, vk: special[key], shift: false };
  if (key === " ") return { code: "Space", vk: 32, shift: false };
  if (/^[a-z]$/i.test(key)) {
    const upper = key.toUpperCase();
    return { code: "Key" + upper, vk: upper.charCodeAt(0), shift: key === upper };
  }
  const shift = shifted.includes(key);
  const i = (shift ? shifted : normal).indexOf(key);
  if (i < 0) throw new Error("Unsupported key.");
  return i < 10 ? { code: "Digit" + normal[i], vk: normal.charCodeAt(i), shift }
    : { code: punctuation[i - 10], vk: punctuationVk[i - 10], shift };
}

// Send physical down/up pairs because a remote canvas may ignore text insertion.
export async function sendInput(tabId: number, action: DesktopAction, view: Viewport, guard: () => Promise<void>) {
  async function send(method: "Input.dispatchKeyEvent" | "Input.dispatchMouseEvent", params: object) {
    await guard();
    await chrome.debugger.sendCommand({ tabId }, method, params);
  }

  if (action.kind === "type" || action.kind === "key") {
    const sequence = action.kind === "type" ? [...action.text] : [action.key];
    for (const token of sequence) {
      const key = token.length > 1 ? token.split("+").at(-1)! : token;
      const { code, vk, shift } = physicalKey(key);
      const ctrl = token.startsWith("Ctrl+");
      const modifiers = ctrl ? 2 : shift || token === "Shift+Tab" ? 8 : 0;
      const modifier = ctrl ? { key: "Control", code: "ControlLeft", windowsVirtualKeyCode: 17 }
        : { key: "Shift", code: "ShiftLeft", windowsVirtualKeyCode: 16 };
      const data = { key, code, windowsVirtualKeyCode: vk, modifiers };
      if (modifiers) await send("Input.dispatchKeyEvent", { ...modifier, type: "rawKeyDown", modifiers });
      const text = ctrl ? "" : key.length === 1 ? key : key === "Enter" ? "\r" : "";
      await send("Input.dispatchKeyEvent", { ...data, type: text ? "keyDown" : "rawKeyDown", text });
      await send("Input.dispatchKeyEvent", { ...data, type: "keyUp" });
      if (modifiers) await send("Input.dispatchKeyEvent", { ...modifier, type: "keyUp", modifiers: 0 });
    }
    return;
  }

  const point = (x: number, y: number) => ({
    x: Math.min(Math.floor(x * view.width), Math.ceil(view.width) - 1),
    y: Math.min(Math.floor(y * view.height), Math.ceil(view.height) - 1)
  });
  let position = point(action.x, action.y);
  const mouse = (type: string, params = {}) => send("Input.dispatchMouseEvent", { type, ...position, ...params });
  await mouse("mouseMoved");
  if (action.kind === "move") return;
  if (action.kind === "scroll") return mouse("mouseWheel", { deltaX: 0, deltaY: action.deltaY });

  const button = action.kind === "rightClick" ? "right" : "left";
  const buttons = button === "left" ? 1 : 2;
  for (let clickCount = 1; clickCount <= (action.kind === "doubleClick" ? 2 : 1); clickCount++) {
    await mouse("mousePressed", { button, buttons, clickCount });
    if (action.kind === "drag") {
      for (let i = 1; i <= 10; i++) {
        position = point(action.x + (action.toX - action.x) * i / 10, action.y + (action.toY - action.y) * i / 10);
        await mouse("mouseMoved", { button, buttons });
      }
    }
    await mouse("mouseReleased", { button, buttons: 0, clickCount });
  }
}
