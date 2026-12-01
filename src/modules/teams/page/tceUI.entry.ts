// Page-world (MAIN) copy of the shared UI helpers: installs window.__tceUI for
// videoDownload/coordinator and videoDownload/manifestDownload. The content
// script injects this before the other page scripts.
import { getTceUI } from "../lib/tceUI.ts";

getTceUI();
