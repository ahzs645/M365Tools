export const OUTLOOK_MAIL_HOME = "https://outlook.cloud.microsoft/mail/";
const hosts = ["outlook.cloud.microsoft", "outlook.office.com", "outlook.office365.com"];
export const OUTLOOK_ORIGINS = hosts.map(host => `https://${host}/*`);

export function outlookMailUrl(href?: string): URL | undefined {
  try {
    if (!href) return;
    const url = new URL(href);
    if (url.protocol === "https:" && !url.username && !url.password && !url.port &&
        hosts.includes(url.hostname) &&
        /^\/mail(?:\/|$)/i.test(url.pathname)) return url;
  } catch {
    // The browser can report an incomplete URL while opening a tab.
  }
}
