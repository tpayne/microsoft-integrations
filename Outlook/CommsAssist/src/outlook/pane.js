/**
 * pane.js — Communications Assistant for Outlook (v2.0)
 *
 * Key capabilities:
 * - Pinnable ("sticky") task pane support via Office.EventType.ItemChanged with
 *   per-item state reset and in-flight request cancellation.
 * - Accurate Read vs. Compose mode detection (using body.setAsync capability
 *   rather than the non-existent MailboxEnums.ItemType.MessageCompose).
 * - True in-place editing in Compose mode (replies, forwards, and new drafts)
 *   via item.body.setAsync and item.subject.setAsync, preserving quoted threads
 *   and never opening duplicate compose windows.
 * - Modern Gemini Interactions API (v1/interactions, gemini-4-hydrogen) with
 *   x-goog-api-key header auth, native JSON Schema function calling
 *   (setDraftBody, setSubject), and single-call structured email triage.
 * - Defense-in-depth HTML sanitization (native Sanitizer API when available,
 *   DOMParser allowlist walker fallback).
 *
 * Security note: For production deployments, configure `proxy_gen_endpoint` to
 * route requests through a backend service rather than placing a Gemini API key
 * in browser-accessible config.json or localStorage.
 */

(function initCommsAssist(root) {
  "use strict";

  /* ============================
     Constants & State
     ============================ */

  const DEFAULT_INTERACTIONS_ENDPOINT = "https://generativelanguage.googleapis.com/v1/interactions";
  const DEFAULT_MODEL = "gemini-4-hydrogen";
  const DEFAULT_PROXY_ENDPOINT = "";
  const REQUEST_TIMEOUT_MS = 60000;
  const DEFAULT_MAX_ATTEMPTS = 4;
  const CHAT_HISTORY_DOM_CAP = 50;
  const CHAT_MEMORY_TURNS = 10;
  const SETTINGS_STORAGE_KEY = "commsassist_settings_v2";

  const FALLBACK_CHAT_SYSTEM_PROMPT =
    "You are a Communications Assistant embedded in Microsoft Outlook. " +
    "Help the user understand emails and draft or refine replies concisely. " +
    "When the user asks to write, rewrite, shorten, expand, translate, polish, fix, or change the tone or content of the email draft, " +
    "you MUST call the `setDraftBody` tool with clean HTML body fragment content (e.g. <p>...</p>, <ul><li>...</li></ul>) " +
    "without <html> or <body> wrapper tags and without repeating the quoted original thread. " +
    "If the user asks to change the subject line, also call `setSubject`. " +
    "For general questions, answer directly in plain text without calling `setDraftBody`.";

  const FALLBACK_HELPDESK_PROMPT =
    "You are a professional Communications Assistant embedded in Microsoft Outlook. " +
    "Draft a clear, helpful, empathetic, and concise email reply appropriate to the sender's tone and request. " +
    "Use bulleted or numbered lists for multi-step guidance and <strong> for key emphasis. " +
    "Never invent facts not supported by the email context. " +
    "Call `setDraftBody` with clean HTML body fragment content without <html> or <body> wrapper tags.";

  const FALLBACK_ANALYSIS_PROMPT =
    "You are an expert email triage analyst. " +
    "Classify the email's sentiment (Positive, Neutral, or Negative), " +
    "urgency (High, Medium, or Low), and intention " +
    "(Requesting Help, Providing Information, IT Issue, HR Query, Customer Request, or Other). " +
    "Return ONLY valid JSON matching the requested schema.";

  /** Safe HTML elements permitted in generated email fragments. */
  const SAFE_EMAIL_TAGS = new Set([
    "p",
    "br",
    "div",
    "span",
    "b",
    "strong",
    "i",
    "em",
    "u",
    "s",
    "ul",
    "ol",
    "li",
    "h1",
    "h2",
    "h3",
    "h4",
    "blockquote",
    "pre",
    "code",
    "hr",
    "a",
    "table",
    "thead",
    "tbody",
    "tr",
    "th",
    "td",
  ]);

  /** Safe HTML attributes permitted per tag (or global). */
  const SAFE_EMAIL_ATTRS = new Set(["href", "title", "colspan", "rowspan"]);

  /** @type {Map<string, any>} */
  const configMap = new Map();

  /** @type {{ mode: 'none'|'unsupported'|'read'|'compose', draft: string, loadVersion: number, abortController: AbortController|null, conversation: Array<{role: 'user'|'assistant', text: string}>, sending: boolean, uiWired: boolean }} */
  const state = {
    mode: "none",
    draft: "",
    loadVersion: 0,
    abortController: null,
    conversation: [],
    sending: false,
    uiWired: false,
  };

  /** Backup store for in-place undo in Compose mode. */
  const composeBackupStore = {
    /** @type {{ bodyHtml: string, subject: string | null } | null} */
    lastBackup: null,

    clear() {
      this.lastBackup = null;
      updateUndoBarVisibility();
    },

    /**
     * Save the current compose body HTML and subject for undo.
     * @returns {Promise<void>}
     */
    async saveBackup() {
      const item = getMailboxItem();
      if (getItemMode(item) !== "compose") return;
      try {
        const [bodyHtml, subject] = await Promise.all([
          getItemBodyHtml(item),
          getItemSubject(item),
        ]);
        this.lastBackup = { bodyHtml, subject };
        updateUndoBarVisibility();
      } catch (err) {
        log(`saveBackup failed: ${err?.message || err}`);
      }
    },

    /**
     * Restore the previously saved compose body HTML and subject in place.
     * @returns {Promise<boolean>}
     */
    async restoreBackup() {
      if (!this.lastBackup) return false;
      const item = getMailboxItem();
      if (getItemMode(item) !== "compose") return false;
      const snapshot = this.lastBackup;
      try {
        await setItemBodyHtmlRaw(item, snapshot.bodyHtml);
        if (typeof snapshot.subject === "string" && typeof item.subject?.setAsync === "function") {
          await setItemSubject(item, snapshot.subject);
        }
        state.draft = splitComposeBody(snapshot.bodyHtml).draftHtml;
        this.lastBackup = null;
        updateUndoBarVisibility();
        return true;
      } catch (err) {
        log(`restoreBackup failed: ${err?.message || err}`);
        return false;
      }
    },
  };

  /* ============================
     Utilities & Config
     ============================ */

  /**
   * Small debug logger that swallows errors if console is unavailable.
   * @param {string} msg
   */
  function log(msg) {
    try {
      console.log(`[CommsAssist] ${msg}`);
    } catch (_err) {
      /* ignore console errors */
    }
  }

  /**
   * Check whether a configuration value is actually configured (not empty or a <PLACEHOLDER>).
   * @param {any} value
   * @returns {boolean}
   */
  function isConfiguredValue(value) {
    if (typeof value !== "string") return false;
    const trimmed = value.trim();
    if (!trimmed) return false;
    if (/^<[A-Z0-9_\-\s]+>$/.test(trimmed)) return false;
    return true;
  }

  /**
   * Read a config value from local overrides or loaded config.json.
   * @param {string} key
   * @returns {any}
   */
  function getVar(key) {
    const overrides = loadLocalSettings();
    if (Object.prototype.hasOwnProperty.call(overrides, key) && overrides[key] !== undefined && overrides[key] !== "") {
      return overrides[key];
    }
    if (configMap.has(key)) {
      const value = configMap.get(key);
      if (Array.isArray(value)) return value.join("\n");
      return value;
    }
    return "";
  }

  /**
   * Load local user settings stored in localStorage (if available).
   * @returns {Object<string, any>}
   */
  function loadLocalSettings() {
    try {
      if (typeof root.localStorage === "undefined") return {};
      const raw = root.localStorage.getItem(SETTINGS_STORAGE_KEY);
      if (!raw) return {};
      const parsed = JSON.parse(raw);
      return parsed && typeof parsed === "object" ? parsed : {};
    } catch (_err) {
      return {};
    }
  }

  /**
   * Persist local user settings overrides to localStorage.
   * @param {Object<string, any>} settings
   */
  function saveLocalSettings(settings) {
    try {
      if (typeof root.localStorage === "undefined") return;
      const cleaned = {};
      for (const [k, v] of Object.entries(settings)) {
        if (typeof v === "string" && v.trim() !== "") {
          cleaned[k] = v.trim();
        }
      }
      if (Object.keys(cleaned).length === 0) {
        root.localStorage.removeItem(SETTINGS_STORAGE_KEY);
      } else {
        root.localStorage.setItem(SETTINGS_STORAGE_KEY, JSON.stringify(cleaned));
      }
    } catch (err) {
      log(`Failed to save local settings: ${err?.message || err}`);
    }
  }

  /**
   * Load JSON configuration into configMap.
   * @param {string} url
   * @returns {Promise<void>}
   */
  async function loadConfig(url) {
    const res = await fetch(url);
    if (!res.ok) throw new Error(`HTTP error ${res.status} loading config`);
    const parsed = await res.json();
    configMap.clear();
    for (const [k, v] of Object.entries(parsed)) {
      configMap.set(k, v);
    }
  }

  /**
   * Check whether any AI backend (custom endpoint, proxy, or Gemini API key) is configured.
   * @returns {boolean}
   */
  function hasConfiguredBackend() {
    return (
      isConfiguredValue(getVar("customendpoint_url")) ||
      isConfiguredValue(getVar("proxy_gen_endpoint")) ||
      isConfiguredValue(getVar("google_api_key"))
    );
  }

  /* ============================
     HTML Sanitization & Thread Splitting
     ============================ */

  /**
   * Strip markdown code fences (```html ... ```) if present.
   * @param {string} content
   * @returns {string}
   */
  function removeHtmlFences(content) {
    if (typeof content !== "string") return "";
    const trimmed = content.trim();
    const match = trimmed.match(/^```(?:html)?\s*\n?([\s\S]*?)\n?```$/i);
    return match ? match[1].trim() : trimmed;
  }

  /**
   * Extract inner body content if the model wrapped HTML in <html><body>...</body></html>.
   * @param {string} html
   * @returns {string}
   */
  function extractBodyFragment(html) {
    if (typeof html !== "string") return "";
    const cleaned = removeHtmlFences(html);
    const bodyMatch = cleaned.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
    if (bodyMatch) return bodyMatch[1].trim();
    return cleaned
      .replace(/<!doctype[^>]*>/gi, "")
      .replace(/<\/?html[^>]*>/gi, "")
      .replace(/<head[\s\S]*?<\/head>/gi, "")
      .trim();
  }

  /**
   * Check whether a URL is safe for href attributes in email HTML.
   * @param {string} url
   * @returns {boolean}
   */
  function isSafeHref(url) {
    if (typeof url !== "string") return false;
    const trimmed = url.trim();
    if (!trimmed) return false;
    if (trimmed.startsWith("#")) return true;
    try {
      const parsed = new URL(trimmed);
      return parsed.protocol === "https:" || parsed.protocol === "http:" || parsed.protocol === "mailto:";
    } catch (_err) {
      return false;
    }
  }

  /**
   * Walk a parsed DOM container and keep only allowlisted email HTML elements and safe attributes.
   * @param {Node} sourceParent
   * @param {Document} targetDoc
   * @returns {DocumentFragment}
   */
  function sanitizeDomTree(sourceParent, targetDoc) {
    const fragment = targetDoc.createDocumentFragment();
    for (const node of Array.from(sourceParent.childNodes)) {
      if (node.nodeType === 3) {
        fragment.appendChild(targetDoc.createTextNode(node.nodeValue || ""));
        continue;
      }
      if (node.nodeType !== 1) continue;

      const tag = node.tagName.toLowerCase();
      // Drop dangerous elements together with their contents
      if (
        tag === "script" ||
        tag === "style" ||
        tag === "iframe" ||
        tag === "object" ||
        tag === "embed" ||
        tag === "svg" ||
        tag === "math" ||
        tag === "form" ||
        tag === "input" ||
        tag === "textarea" ||
        tag === "select" ||
        tag === "button" ||
        tag === "link" ||
        tag === "meta" ||
        tag === "base" ||
        tag === "template"
      ) {
        continue;
      }

      if (!SAFE_EMAIL_TAGS.has(tag)) {
        // Keep sanitized text/children of harmless unknown wrapper tags
        fragment.appendChild(sanitizeDomTree(node, targetDoc));
        continue;
      }

      const cleanEl = targetDoc.createElement(tag);
      for (const attr of Array.from(node.attributes)) {
        const attrName = attr.name.toLowerCase();
        if (!SAFE_EMAIL_ATTRS.has(attrName)) continue;
        if (attrName === "href") {
          if (tag === "a" && isSafeHref(attr.value)) {
            cleanEl.setAttribute("href", attr.value.trim());
          }
          continue;
        }
        cleanEl.setAttribute(attrName, attr.value);
      }
      cleanEl.appendChild(sanitizeDomTree(node, targetDoc));
      fragment.appendChild(cleanEl);
    }
    return fragment;
  }

  /**
   * Sanitize untrusted HTML into a safe email HTML fragment.
   * Uses the native Sanitizer API (Document.parseHTML) when supported, with a strict
   * DOMParser allowlist walker fallback (and regex fallback in non-DOM test runtimes).
   * @param {string} html
   * @returns {string}
   */
  function sanitizeHtml(html) {
    const fragmentSource = extractBodyFragment(String(html || ""));
    if (!fragmentSource) return "";

    // 1. Native Sanitizer API (Chrome/Edge 146+, Firefox 148+)
    if (typeof Document !== "undefined" && typeof Document.parseHTML === "function") {
      try {
        // Include 'html' and 'body' in custom Document.parseHTML allowlists so doc.body is preserved
        const parsedDoc = Document.parseHTML(fragmentSource, {
          sanitizer: {
            elements: ["html", "body", ...SAFE_EMAIL_TAGS],
            attributes: [...SAFE_EMAIL_ATTRS],
          },
        });
        if (parsedDoc?.body) {
          // Enforce safe href protocols as defense in depth
          for (const anchor of parsedDoc.body.querySelectorAll("a[href]")) {
            if (!isSafeHref(anchor.getAttribute("href") || "")) {
              anchor.removeAttribute("href");
            }
          }
          return parsedDoc.body.innerHTML.trim();
        }
      } catch (err) {
        log(`Document.parseHTML fallback: ${err?.message || err}`);
      }
    }

    // 2. Strict DOMParser allowlist walker (Safari / WKWebView / older Edge WebView2)
    if (typeof DOMParser !== "undefined" && typeof document !== "undefined") {
      try {
        const parser = new DOMParser();
        const inertDoc = parser.parseFromString(fragmentSource, "text/html");
        const container = document.createElement("div");
        container.appendChild(sanitizeDomTree(inertDoc.body, document));
        return container.innerHTML.trim();
      } catch (err) {
        log(`DOMParser sanitize fallback: ${err?.message || err}`);
      }
    }

    // 3. Minimal fallback for non-DOM environments (e.g. Node unit tests without DOMParser)
    return fragmentSource
      .replace(/<(script|style|iframe|object|embed|svg|math|form|link|meta|base)[\s\S]*?(?:<\/\1>|\/?>)/gi, "")
      .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, "")
      .replace(/(href\s*=\s*["']?\s*)(?:javascript|vbscript|data):/gi, "$1#")
      .trim();
  }

  /**
   * Convert plain text to simple HTML paragraphs when the model returns plain text for a draft.
   * @param {string} text
   * @returns {string}
   */
  function plainTextToHtml(text) {
    const trimmed = String(text || "").trim();
    if (!trimmed) return "<p></p>";
    if (/<(p|div|br|ul|ol|li|h[1-4]|table|blockquote)\b/i.test(trimmed)) {
      return sanitizeHtml(trimmed);
    }
    const escaped = trimmed
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
    return escaped
      .split(/\n{2,}/)
      .map((para) => `<p>${para.replace(/\n/g, "<br>")}</p>`)
      .join("\n");
  }

  /**
   * Convert an HTML string to readable plain text for prompt context.
   * @param {string} html
   * @returns {string}
   */
  function htmlToPlainText(html) {
    if (!html) return "";
    if (typeof DOMParser !== "undefined") {
      try {
        const doc = new DOMParser().parseFromString(String(html), "text/html");
        return (doc.body?.textContent || "").replace(/\s+\n/g, "\n").trim();
      } catch (_err) {
        /* fall through */
      }
    }
    return String(html)
      .replace(/<style[\s\S]*?<\/style>/gi, "")
      .replace(/<script[\s\S]*?<\/script>/gi, "")
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/(p|div|li|tr|h[1-6])>/gi, "\n")
      .replace(/<[^>]+>/g, "")
      .replace(/&nbsp;/gi, " ")
      .replace(/&amp;/gi, "&")
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  /**
   * Split an Outlook compose HTML body into the user's editable draft portion and
   * the preserved quoted reply/forward thread below Outlook's standard dividers.
   * @param {string} fullHtml
   * @returns {{ draftHtml: string, quotedThreadHtml: string }}
   */
  function splitComposeBody(fullHtml) {
    const raw = String(fullHtml || "");
    if (!raw.trim()) return { draftHtml: "", quotedThreadHtml: "" };

    // Extract inner body if full HTML document is returned by Outlook
    const bodyMatch = raw.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
    const inner = bodyMatch ? bodyMatch[1] : raw;

    // Common Outlook Web / Desktop / New Outlook reply & forward thread markers
    const markers = [
      /<div[^>]*\bid=["']appendonsend["'][^>]*>/i,
      /<div[^>]*\bid=["']divRplyFwdMsg["'][^>]*>/i,
      /<div[^>]*\bid=["']mail-editor-reference-message-container["'][^>]*>/i,
      /<hr[^>]*\bstyle=["'][^"']*border-top[^"']*["'][^>]*>/i,
      /<div[^>]*\bclass=["'][^"']*gmail_quote[^"']*["'][^>]*>/i,
    ];

    let earliestIdx = -1;
    for (const pattern of markers) {
      const match = pattern.exec(inner);
      if (match && (earliestIdx === -1 || match.index < earliestIdx)) {
        earliestIdx = match.index;
      }
    }

    if (earliestIdx === -1) {
      return { draftHtml: inner.trim(), quotedThreadHtml: "" };
    }

    return {
      draftHtml: inner.slice(0, earliestIdx).trim(),
      quotedThreadHtml: inner.slice(earliestIdx),
    };
  }

  /* ============================
     Office.js Mailbox Helpers
     ============================ */

  /**
   * Safely return the current Outlook mailbox item, if any.
   * @returns {any|null}
   */
  function getMailboxItem() {
    try {
      return root.Office?.context?.mailbox?.item || null;
    } catch (_err) {
      return null;
    }
  }

  /**
   * Accurately detect the current Outlook item mode.
   * Note: Office.MailboxEnums.ItemType only has Message and Appointment (there is NO MessageCompose).
   * Compose mode is reliably detected by checking for write APIs such as item.body.setAsync.
   * @param {any} item
   * @returns {'none'|'unsupported'|'read'|'compose'}
   */
  function getItemMode(item) {
    if (!item) return "none";
    const messageType = root.Office?.MailboxEnums?.ItemType?.Message || "message";
    if (item.itemType !== messageType) return "unsupported";
    if (typeof item.body?.setAsync === "function") return "compose";
    return "read";
  }

  /**
   * Read the item body as plain text.
   * @param {any} item
   * @returns {Promise<string>}
   */
  function getItemBodyText(item) {
    return new Promise((resolve, reject) => {
      if (!item || typeof item.body?.getAsync !== "function") {
        resolve("");
        return;
      }
      item.body.getAsync(Office.CoercionType.Text, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve(result.value || "");
        } else {
          reject(result.error || new Error("Failed to read email text body."));
        }
      });
    });
  }

  /**
   * Read the item body as HTML.
   * @param {any} item
   * @returns {Promise<string>}
   */
  function getItemBodyHtml(item) {
    return new Promise((resolve) => {
      if (!item || typeof item.body?.getAsync !== "function") {
        resolve("");
        return;
      }
      item.body.getAsync(Office.CoercionType.Html, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve(result.value || "");
        } else {
          resolve("");
        }
      });
    });
  }

  /**
   * Read the item subject in either Read mode (string property) or Compose mode (async getAsync).
   * @param {any} item
   * @returns {Promise<string>}
   */
  function getItemSubject(item) {
    if (!item || !item.subject) return Promise.resolve("");
    if (typeof item.subject === "string") return Promise.resolve(item.subject);
    if (typeof item.subject.getAsync === "function") {
      return new Promise((resolve) => {
        item.subject.getAsync((result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            resolve(result.value || "");
          } else {
            resolve("");
          }
        });
      });
    }
    return Promise.resolve("");
  }

  /**
   * Read the sender display name or email address in either Read or Compose mode.
   * @param {any} item
   * @returns {Promise<string>}
   */
  function getItemSender(item) {
    if (!item || !item.from) return Promise.resolve("");
    if (typeof item.from.getAsync === "function") {
      return new Promise((resolve) => {
        item.from.getAsync((result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded && result.value) {
            resolve(result.value.displayName || result.value.emailAddress || "");
          } else {
            resolve("");
          }
        });
      });
    }
    return Promise.resolve(item.from.displayName || item.from.emailAddress || "");
  }

  /**
   * Set the full raw HTML body of a compose item in place.
   * @param {any} item
   * @param {string} html
   * @returns {Promise<void>}
   */
  function setItemBodyHtmlRaw(item, html) {
    return new Promise((resolve, reject) => {
      if (!item || typeof item.body?.setAsync !== "function") {
        reject(new Error("In-place editing is only available in Compose mode."));
        return;
      }
      item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve();
        } else {
          reject(result.error || new Error("Failed to update compose body."));
        }
      });
    });
  }

  /**
   * Set the subject line of a compose item in place.
   * @param {any} item
   * @param {string} subject
   * @returns {Promise<void>}
   */
  function setItemSubject(item, subject) {
    return new Promise((resolve, reject) => {
      if (!item || typeof item.subject?.setAsync !== "function") {
        reject(new Error("Subject editing is only available in Compose mode."));
        return;
      }
      item.subject.setAsync(String(subject || "").trim(), (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve();
        } else {
          reject(result.error || new Error("Failed to update email subject."));
        }
      });
    });
  }

  /**
   * Apply sanitized draft HTML directly in place in the current Compose window,
   * preserving any quoted reply/forward thread below the divider.
   * @param {string} newDraftHtml
   * @param {Object} [options]
   * @param {boolean} [options.createBackup=true]
   * @param {boolean} [options.preserveQuotedThread=true]
   * @returns {Promise<void>}
   */
  async function applyComposeHtml(newDraftHtml, options = {}) {
    const { createBackup = true, preserveQuotedThread = true } = options;
    const item = getMailboxItem();
    if (getItemMode(item) !== "compose") {
      throw new Error("In-place editing is only available in Compose mode.");
    }

    const cleanDraft = sanitizeHtml(plainTextToHtml(newDraftHtml));
    if (!cleanDraft) {
      throw new Error("No valid HTML content to apply.");
    }

    if (createBackup) {
      await composeBackupStore.saveBackup();
    }

    let finalHtml = cleanDraft;
    if (preserveQuotedThread) {
      const existingFullHtml = await getItemBodyHtml(item);
      const { quotedThreadHtml } = splitComposeBody(existingFullHtml);
      if (quotedThreadHtml) {
        finalHtml = `${cleanDraft}\n<br>\n${quotedThreadHtml}`;
      }
    }

    await setItemBodyHtmlRaw(item, finalHtml);
    state.draft = cleanDraft;
    log("Applied draft HTML in place via item.body.setAsync.");
  }

  /**
   * Open an Outlook reply or reply-all form from Read mode (read-only messages cannot be edited in place).
   * @param {any} item
   * @param {string} htmlBody
   * @param {Object} [options]
   * @param {boolean} [options.replyAll=false]
   * @returns {Promise<boolean>}
   */
  function openReplyFormFromReadMode(item, htmlBody, options = {}) {
    const { replyAll = false } = options;
    const safeHtml = sanitizeHtml(plainTextToHtml(htmlBody));

    return new Promise((resolve, reject) => {
      if (!item) {
        resolve(false);
        return;
      }

      const primaryMethod = replyAll ? "displayReplyAllForm" : "displayReplyForm";
      const secondaryMethod = replyAll ? "displayReplyForm" : "displayReplyAllForm";

      const tryMethod = (methodName, next) => {
        if (typeof item[methodName] !== "function") {
          next();
          return;
        }
        try {
          item[methodName]({ htmlBody: safeHtml }, (asyncResult) => {
            if (!asyncResult || asyncResult.status === Office.AsyncResultStatus.Succeeded) {
              log(`${methodName} succeeded.`);
              resolve(true);
            } else {
              log(`${methodName} failed: ${asyncResult.error?.message || "unknown"}`);
              next();
            }
          });
        } catch (err) {
          log(`${methodName} threw: ${err?.message || err}`);
          next();
        }
      };

      tryMethod(primaryMethod, () => {
        tryMethod(secondaryMethod, () => {
          reject(new Error("Outlook reply form API is not available for this message."));
        });
      });
    });
  }

  /* ============================
     Gemini Interactions API Client
     ============================ */

  /**
   * Build the Gemini Interactions API JSON Schema tools for email editing.
   * @param {Object} [options]
   * @param {boolean} [options.allowSubject=false]
   * @returns {Array<Object>}
   */
  function buildEmailTools(options = {}) {
    const tools = [
      {
        type: "function",
        name: "setDraftBody",
        description:
          "Write or update the email draft body in place with complete, clean HTML fragment content " +
          "(e.g. <p>...</p>, <ul><li>...</li></ul>) without <html> or <body> wrapper tags and without repeating the quoted thread.",
        parameters: {
          type: "object",
          properties: {
            htmlContent: {
              type: "string",
              description: "Complete updated HTML body fragment for the email draft.",
            },
            summary: {
              type: "string",
              description: "Brief one-sentence summary of what was drafted or changed.",
            },
          },
          required: ["htmlContent"],
        },
      },
    ];

    if (options.allowSubject) {
      tools.push({
        type: "function",
        name: "setSubject",
        description: "Update the email subject line in place.",
        parameters: {
          type: "object",
          properties: {
            subject: {
              type: "string",
              description: "The new email subject line.",
            },
          },
          required: ["subject"],
        },
      });
    }

    return tools;
  }

  /**
   * Parse a Gemini Interactions API response (steps schema) — with fallback support
   * for legacy generateContent or custom proxy responses.
   * @param {any} result
   * @returns {{ text: string, functionCalls: Array<Object> }}
   */
  function parseInteractionsResponse(result) {
    /** @type {Array<Object>} */
    const functionCalls = [];
    /** @type {Array<string>} */
    const textParts = [];

    if (result && Array.isArray(result.steps)) {
      for (const step of result.steps) {
        if (!step || typeof step !== "object") continue;
        if (step.type === "function_call" && step.name) {
          let args = step.arguments || step.args || {};
          if (typeof args === "string") {
            try {
              args = JSON.parse(args);
            } catch (_err) {
              args = { htmlContent: args };
            }
          }
          functionCalls.push({ id: step.id, name: step.name, args });
        } else if (step.type === "model_output" && Array.isArray(step.content)) {
          for (const item of step.content) {
            if (item?.type === "text" && typeof item.text === "string") {
              textParts.push(item.text);
            }
          }
        }
      }
      return { text: textParts.join("").trim(), functionCalls };
    }

    // Direct proxy shorthand: { text?, functionCall?, functionCalls? }
    if (result && (typeof result.text === "string" || result.functionCall || Array.isArray(result.functionCalls))) {
      if (result.functionCall) {
        functionCalls.push({
          name: result.functionCall.name,
          args: result.functionCall.args || result.functionCall.arguments || {},
        });
      }
      if (Array.isArray(result.functionCalls)) {
        for (const fc of result.functionCalls) {
          if (fc?.name) {
            functionCalls.push({ name: fc.name, args: fc.args || fc.arguments || {} });
          }
        }
      }
      return { text: typeof result.text === "string" ? result.text.trim() : "", functionCalls };
    }

    // Legacy generateContent compatibility fallback (if a proxy still forwards generateContent)
    const candidate = result?.candidates?.[0];
    if (candidate?.content?.parts && Array.isArray(candidate.content.parts)) {
      for (const part of candidate.content.parts) {
        if (part?.functionCall?.name) {
          functionCalls.push({
            name: part.functionCall.name,
            args: part.functionCall.args || {},
          });
        } else if (typeof part?.text === "string") {
          textParts.push(part.text);
        }
      }
      return { text: textParts.join("").trim(), functionCalls };
    }

    return { text: "", functionCalls };
  }

  /**
   * Determine whether an HTTP status code is transient and safe to retry.
   * @param {number} status
   * @returns {boolean}
   */
  function isRetriableStatus(status) {
    return status === 429 || (status >= 500 && status < 600);
  }

  /**
   * Sleep for a given number of milliseconds, aborting early if signal fires.
   * @param {number} ms
   * @param {AbortSignal} [signal]
   * @returns {Promise<void>}
   */
  function sleep(ms, signal) {
    return new Promise((resolve, reject) => {
      if (signal?.aborted) {
        reject(new DOMException("Aborted", "AbortError"));
        return;
      }
      const timer = setTimeout(() => {
        if (signal) signal.removeEventListener("abort", onAbort);
        resolve();
      }, ms);
      const onAbort = () => {
        clearTimeout(timer);
        reject(new DOMException("Aborted", "AbortError"));
      };
      if (signal) signal.addEventListener("abort", onAbort, { once: true });
    });
  }

  /**
   * Call the Gemini Interactions API (directly with x-goog-api-key header or via proxy).
   * Never retries 4xx client errors or user aborts.
   * @param {Object} params
   * @param {string} params.input
   * @param {string} [params.systemInstruction]
   * @param {Array<Object>} [params.tools]
   * @param {Object} [params.generationConfig]
   * @param {Object} [params.responseFormat]
   * @param {AbortSignal} [params.signal]
   * @param {number} [params.maxAttempts]
   * @param {number} [params.timeoutMs]
   * @returns {Promise<{ text: string, functionCalls: Array<Object> }>}
   */
  async function callGeminiInteractions(params) {
    const proxyUrl = getVar("proxy_gen_endpoint");
    const apiKey = getVar("google_api_key");
    const endpoint = getVar("interactions_endpoint") || DEFAULT_INTERACTIONS_ENDPOINT;
    const model = getVar("model") || DEFAULT_MODEL;
    const storeSetting = getVar("store_interactions");
    const store = storeSetting === true || storeSetting === "true";

    const useProxy = isConfiguredValue(proxyUrl);
    if (!useProxy && !isConfiguredValue(apiKey)) {
      const err = new Error(
        "Gemini API is not configured. Open Settings (gear icon) or set google_api_key / proxy_gen_endpoint in config.json."
      );
      err.retriable = false;
      throw err;
    }

    const url = useProxy ? proxyUrl.trim() : endpoint.trim();
    const headers = { "Content-Type": "application/json" };
    if (!useProxy) {
      headers["x-goog-api-key"] = apiKey.trim();
    }

    const payload = {
      model,
      input: String(params.input || ""),
      store,
    };
    if (params.systemInstruction) {
      payload.system_instruction = String(params.systemInstruction);
    }
    if (Array.isArray(params.tools) && params.tools.length > 0) {
      payload.tools = params.tools;
    }
    if (params.generationConfig && Object.keys(params.generationConfig).length > 0) {
      payload.generation_config = params.generationConfig;
    }
    if (params.responseFormat) {
      payload.response_format = params.responseFormat;
    }

    const maxAttempts = Number(params.maxAttempts || DEFAULT_MAX_ATTEMPTS);
    const timeoutMs = Number(params.timeoutMs || REQUEST_TIMEOUT_MS);

    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      if (params.signal?.aborted) {
        throw new DOMException("Request cancelled", "AbortError");
      }

      const attemptController = new AbortController();
      const onParentAbort = () => attemptController.abort();
      if (params.signal) {
        params.signal.addEventListener("abort", onParentAbort, { once: true });
      }
      const timerId = setTimeout(() => attemptController.abort(), timeoutMs);

      try {
        const res = await fetch(url, {
          method: "POST",
          headers,
          body: JSON.stringify(payload),
          signal: attemptController.signal,
        });

        clearTimeout(timerId);
        if (params.signal) params.signal.removeEventListener("abort", onParentAbort);

        log(`Interactions API attempt ${attempt}: HTTP ${res.status}`);

        if (isRetriableStatus(res.status)) {
          const errText = await res.text().catch(() => "");
          if (attempt >= maxAttempts) {
            const err = new Error(`Gemini API returned HTTP ${res.status}: ${errText.slice(0, 300)}`);
            err.retriable = false;
            throw err;
          }
          const delay = 1000 * Math.pow(2, attempt - 1) + Math.random() * 400;
          await sleep(delay, params.signal);
          continue;
        }

        if (!res.ok) {
          const errText = await res.text().catch(() => "");
          const err = new Error(`Gemini API error (${res.status}): ${errText.slice(0, 300)}`);
          err.retriable = false;
          throw err;
        }

        const data = await res.json();
        return parseInteractionsResponse(data);
      } catch (err) {
        clearTimeout(timerId);
        if (params.signal) params.signal.removeEventListener("abort", onParentAbort);

        if (params.signal?.aborted) {
          throw err;
        }
        if (err && err.retriable === false) {
          throw err;
        }
        if (attempt >= maxAttempts) {
          throw new Error(`Gemini API request failed after ${maxAttempts} attempts: ${err?.message || err}`, {
            cause: err,
          });
        }
        const delay = 1000 * Math.pow(2, attempt - 1) + Math.random() * 400;
        await sleep(delay, params.signal);
      }
    }

    throw new Error("Gemini API request exhausted retries.");
  }

  /**
   * Call an optional custom backend endpoint (if configured in config.json / settings).
   * @param {Object<string, any>} userQuery
   * @param {AbortSignal} [signal]
   * @returns {Promise<any>}
   */
  async function callCustomEndpoint(userQuery, signal) {
    const apiUrl = getVar("customendpoint_url");
    if (!isConfiguredValue(apiUrl)) {
      const err = new Error("customendpoint_url is not configured.");
      err.retriable = false;
      throw err;
    }

    const maxAttempts = 3;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      if (signal?.aborted) throw new DOMException("Request cancelled", "AbortError");
      const attemptController = new AbortController();
      const onParentAbort = () => attemptController.abort();
      if (signal) signal.addEventListener("abort", onParentAbort, { once: true });
      const timerId = setTimeout(() => attemptController.abort(), REQUEST_TIMEOUT_MS);

      try {
        const res = await fetch(apiUrl.trim(), {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ query: userQuery }),
          signal: attemptController.signal,
        });
        clearTimeout(timerId);
        if (signal) signal.removeEventListener("abort", onParentAbort);

        if (isRetriableStatus(res.status)) {
          if (attempt >= maxAttempts) {
            const txt = await res.text().catch(() => "");
            const err = new Error(`Custom endpoint HTTP ${res.status}: ${txt.slice(0, 300)}`);
            err.retriable = false;
            throw err;
          }
          await sleep(1000 * Math.pow(2, attempt - 1), signal);
          continue;
        }
        if (!res.ok) {
          const txt = await res.text().catch(() => "");
          const err = new Error(`Custom endpoint error (${res.status}): ${txt.slice(0, 300)}`);
          err.retriable = false;
          throw err;
        }
        return await res.json();
      } catch (err) {
        clearTimeout(timerId);
        if (signal) signal.removeEventListener("abort", onParentAbort);
        if (signal?.aborted || err?.retriable === false || attempt >= maxAttempts) {
          throw err;
        }
        await sleep(1000 * Math.pow(2, attempt - 1), signal);
      }
    }
  }

  /* ============================
     UI & Accessibility Helpers
     ============================ */

  /**
   * Announce status changes to assistive technology via ariaNotify() with ARIA live-region fallback.
   * @param {string} message
   */
  function announceStatus(message) {
    if (!message || typeof document === "undefined") return;
    if (typeof document.ariaNotify === "function") {
      try {
        document.ariaNotify(message);
        return;
      } catch (_err) {
        /* fall through to live region */
      }
    }
    const live = document.getElementById("statusLive");
    if (live) {
      live.textContent = "";
      live.textContent = message;
    }
  }

  /**
   * Update the status container with normal or error styling.
   * @param {string} msg
   * @param {Object} [options]
   * @param {boolean} [options.isError=false]
   */
  function setStatus(msg, options = {}) {
    const rc = document.getElementById("responseContainer");
    if (!rc) return;
    rc.textContent = msg;
    rc.classList.toggle("error", Boolean(options.isError));
    if (options.isError) {
      rc.setAttribute("role", "alert");
    } else {
      rc.setAttribute("role", "status");
    }
    announceStatus(msg);
  }

  /**
   * Show or hide the persistent Undo bar when a Compose backup is available.
   */
  function updateUndoBarVisibility() {
    if (typeof document === "undefined") return;
    const bar = document.getElementById("undoBar");
    if (!bar) return;
    const show = Boolean(composeBackupStore.lastBackup) && state.mode === "compose";
    bar.classList.toggle("hidden", !show);
  }

  /**
   * Update UI metadata badges (sentiment, urgency, intention) and urgency indicator color.
   * @param {string} sentiment
   * @param {string} urgency
   * @param {string} intention
   */
  function setMetaData(sentiment, urgency, intention) {
    const urgencyIndicator = document.getElementById("urgencyIndicator");
    const sentimentEl = document.getElementById("sentiment");
    const urgencyEl = document.getElementById("urgency");
    const intentionEl = document.getElementById("intention");

    if (sentimentEl) sentimentEl.textContent = sentiment || "—";
    if (urgencyEl) urgencyEl.textContent = urgency || "—";
    if (intentionEl) intentionEl.textContent = intention || "—";

    if (urgencyIndicator) {
      urgencyIndicator.classList.remove("high", "medium", "low", "unknown");
      const normalized = String(urgency || "").trim().toLowerCase();
      if (normalized.includes("high")) urgencyIndicator.classList.add("high");
      else if (normalized.includes("medium")) urgencyIndicator.classList.add("medium");
      else if (normalized.includes("low")) urgencyIndicator.classList.add("low");
      else urgencyIndicator.classList.add("unknown");
    }
  }

  /**
   * Update mode pill badge in the header.
   * @param {'none'|'unsupported'|'read'|'compose'} mode
   */
  function updateModeBadge(mode) {
    const badge = document.getElementById("modeBadge");
    if (!badge) return;
    badge.classList.remove("mode-read", "mode-compose", "mode-idle");
    if (mode === "compose") {
      badge.textContent = "Compose · In-Place";
      badge.classList.add("mode-compose");
    } else if (mode === "read") {
      badge.textContent = "Read Mode";
      badge.classList.add("mode-read");
    } else {
      badge.textContent = "Standby";
      badge.classList.add("mode-idle");
    }
  }

  /**
   * Append a message bubble to the chat history DOM.
   * @param {string} text
   * @param {'user'|'ai'} sender
   * @param {Object} [options]
   * @param {boolean} [options.loading=false]
   * @returns {HTMLElement|null}
   */
  function appendMessage(text, sender, options = {}) {
    const history = document.getElementById("chatHistory");
    if (!history) return null;
    const el = document.createElement("div");
    el.classList.add("message", `${sender}-message`);
    if (options.loading) el.classList.add("loading");
    el.dataset.sender = sender;
    el.textContent = text;
    history.appendChild(el);
    while (history.children.length > CHAT_HISTORY_DOM_CAP) {
      history.removeChild(history.firstChild);
    }
    history.scrollTop = history.scrollHeight;
    return el;
  }

  /**
   * Clear chat UI and in-memory turn history.
   */
  function clearChatHistory() {
    state.conversation = [];
    const history = document.getElementById("chatHistory");
    if (history) history.textContent = "";
  }

  /**
   * Record a turn in the bounded per-item chat memory.
   * @param {'user'|'assistant'} role
   * @param {string} text
   */
  function recordConversationTurn(role, text) {
    const trimmed = String(text || "").trim();
    if (!trimmed) return;
    state.conversation.push({ role, text: trimmed });
    const maxEntries = CHAT_MEMORY_TURNS * 2;
    if (state.conversation.length > maxEntries) {
      state.conversation = state.conversation.slice(-maxEntries);
    }
  }

  /**
   * Format recent conversation history for prompt context.
   * @returns {string}
   */
  function formatConversationHistory() {
    if (state.conversation.length === 0) return "";
    const lines = state.conversation.map((turn) =>
      `${turn.role === "user" ? "User" : "Assistant"}: ${turn.text}`
    );
    return `RECENT_CONVERSATION:\n${lines.join("\n")}\n\n`;
  }

  /* ============================
     Office Theme Synchronization
     ============================ */

  /**
   * Apply Office theme colors onto CSS custom properties while preserving card surface contrast.
   * @param {Object} theme
   */
  function applyOfficeThemeVars(theme) {
    if (!theme || typeof document === "undefined") return;
    try {
      const rootStyle = document.documentElement.style;
      if (theme.bodyBackgroundColor && String(theme.bodyBackgroundColor).trim()) {
        rootStyle.setProperty("--bg", theme.bodyBackgroundColor.trim());
      }
      if (theme.bodyForegroundColor && String(theme.bodyForegroundColor).trim()) {
        rootStyle.setProperty("--text", theme.bodyForegroundColor.trim());
      }
      if (theme.controlBackgroundColor && String(theme.controlBackgroundColor).trim()) {
        rootStyle.setProperty("--surface", theme.controlBackgroundColor.trim());
      }
      if (theme.bodyBorderColor && String(theme.bodyBorderColor).trim()) {
        rootStyle.setProperty("--border", theme.bodyBorderColor.trim());
      }
    } catch (err) {
      log(`applyOfficeThemeVars failed: ${err?.message || err}`);
    }
  }

  /**
   * Register Office theme change listener when supported by the host.
   */
  function registerThemeChangeHandler() {
    try {
      const mailbox = root.Office?.context?.mailbox;
      if (!mailbox || !root.Office.EventType?.OfficeThemeChanged) return;
      mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, (eventArgs) => {
        applyOfficeThemeVars(eventArgs?.officeTheme);
      });
    } catch (err) {
      log(`registerThemeChangeHandler unavailable: ${err?.message || err}`);
    }
  }

  /* ============================
     Core Workflows: Triage, Draft, Chat
     ============================ */

  /**
   * Analyze a received email in Read mode using a single structured-output Gemini call
   * (or the configured custom endpoint).
   * @param {any} item
   * @param {number} loadVersion
   * @param {AbortSignal} signal
   * @returns {Promise<void>}
   */
  async function analyzeReadEmail(item, loadVersion, signal) {
    if (!hasConfiguredBackend()) {
      setMetaData("—", "—", "—");
      setStatus("Configure your Gemini API key or proxy in Settings (gear icon) to analyze emails.");
      return;
    }

    setStatus("Analyzing email...");

    try {
      const [bodyText, subject, sender] = await Promise.all([
        getItemBodyText(item),
        getItemSubject(item),
        getItemSender(item),
      ]);
      if (loadVersion !== state.loadVersion) return;

      const trimmedBody = bodyText.trim();
      if (!trimmedBody) {
        setMetaData("Neutral", "Low", "Other");
        setStatus("Email body is empty. Use Quick Reply or Chat to draft a response.");
        return;
      }

      const customEndpointUrl = getVar("customendpoint_url");
      if (isConfiguredValue(customEndpointUrl)) {
        const resp = await callCustomEndpoint(
          { fromEmailAddress: sender, subject: subject || "Unknown", body: trimmedBody },
          signal
        );
        if (loadVersion !== state.loadVersion) return;
        const sentiment = resp?.response?.metadata?.email_sentiment || "Neutral";
        const urgency = resp?.response?.metadata?.email_urgency || "Low";
        const intention = resp?.response?.metadata?.email_intention || "Other";
        state.draft = sanitizeHtml(resp?.response?.answer?.email_draft || "");
        setMetaData(sentiment, urgency, intention);
        setStatus("Analysis complete. Click Quick Reply to open a suggested draft.");
        return;
      }

      const analysisPrompt = getVar("analysisPrompt") || FALLBACK_ANALYSIS_PROMPT;
      const result = await callGeminiInteractions({
        input: `From: ${sender || "Unknown"}\nSubject: ${subject || "(No subject)"}\n\nBody:\n${trimmedBody}`,
        systemInstruction: analysisPrompt,
        responseFormat: {
          type: "text",
          mime_type: "application/json",
          schema: {
            type: "object",
            properties: {
              sentiment: { type: "string", enum: ["Positive", "Neutral", "Negative"] },
              urgency: { type: "string", enum: ["High", "Medium", "Low"] },
              intention: {
                type: "string",
                enum: [
                  "Requesting Help",
                  "Providing Information",
                  "IT Issue",
                  "HR Query",
                  "Customer Request",
                  "Other",
                ],
              },
            },
            required: ["sentiment", "urgency", "intention"],
          },
        },
        signal,
      });

      if (loadVersion !== state.loadVersion) return;

      let parsed = { sentiment: "Neutral", urgency: "Low", intention: "Other" };
      if (result.text) {
        try {
          parsed = { ...parsed, ...JSON.parse(result.text) };
        } catch (_err) {
          log(`Could not parse structured analysis JSON: ${result.text}`);
        }
      }

      setMetaData(parsed.sentiment, parsed.urgency, parsed.intention);
      setStatus("Analysis complete. Click Quick Reply or ask Chat to draft a reply.");
    } catch (err) {
      if (err?.name === "AbortError" || loadVersion !== state.loadVersion) return;
      log(`Email analysis failed: ${err?.message || err}`);
      setMetaData("—", "—", "—");
      setStatus(`Analysis failed: ${err?.message || "Unknown error"}`, { isError: true });
    }
  }

  /**
   * Apply model function calls (setDraftBody / setSubject) in Compose mode (in place)
   * or open a reply form in Read mode.
   * @param {Array<Object>} functionCalls
   * @param {Object} [options]
   * @param {boolean} [options.replyAll=false]
   * @returns {Promise<{ applied: boolean, message: string }>}
   */
  async function executeToolCalls(functionCalls, options = {}) {
    const item = getMailboxItem();
    const mode = getItemMode(item);
    let updatedBody = false;
    let updatedSubject = false;
    let summaryText = "";

    for (const fc of functionCalls) {
      if (fc.name === "setDraftBody") {
        const html = fc.args?.htmlContent || fc.args?.html || fc.args?.body || "";
        if (!html) continue;
        if (fc.args?.summary) summaryText = String(fc.args.summary);

        if (mode === "compose") {
          await applyComposeHtml(html, { createBackup: true, preserveQuotedThread: true });
          updatedBody = true;
        } else if (mode === "read") {
          state.draft = sanitizeHtml(plainTextToHtml(html));
          await openReplyFormFromReadMode(item, state.draft, { replyAll: Boolean(options.replyAll) });
          updatedBody = true;
        }
      } else if (fc.name === "setSubject" && mode === "compose") {
        const newSubject = fc.args?.subject;
        if (typeof newSubject === "string" && newSubject.trim()) {
          if (!updatedBody) await composeBackupStore.saveBackup();
          await setItemSubject(item, newSubject.trim());
          updatedSubject = true;
        }
      }
    }

    if (!updatedBody && !updatedSubject) {
      return { applied: false, message: "" };
    }

    if (mode === "compose") {
      const parts = [];
      if (updatedBody) parts.push("email body");
      if (updatedSubject) parts.push("subject");
      const defaultMsg = `Updated ${parts.join(" and ")} in place.`;
      return { applied: true, message: summaryText || defaultMsg };
    }

    return {
      applied: true,
      message: summaryText || "Opened reply form with your generated draft. Pin this pane to keep editing in place.",
    };
  }

  /**
   * Primary / Secondary Quick Action handler (works in BOTH Read mode and Compose mode).
   * - In Read mode: generates a reply draft and opens Reply (or Reply All).
   * - In Compose mode: drafts or improves the email directly IN PLACE without opening a new window.
   * @param {Object} [options]
   * @param {boolean} [options.replyAll=false]
   * @param {boolean} [options.polishOnly=false]
   * @returns {Promise<void>}
   */
  async function handleQuickAction(options = {}) {
    const item = getMailboxItem();
    const mode = getItemMode(item);
    if (mode !== "read" && mode !== "compose") return;
    if (!hasConfiguredBackend()) {
      setStatus("Configure your Gemini API key or proxy in Settings first.", { isError: true });
      return;
    }

    const primaryBtn = document.getElementById("btnQuickReply");
    const secondaryBtn = document.getElementById("btnSecondaryAction");
    if (primaryBtn) primaryBtn.disabled = true;
    if (secondaryBtn) secondaryBtn.disabled = true;

    const loadVersion = state.loadVersion;
    const signal = state.abortController?.signal;

    try {
      const [subject, sender] = await Promise.all([getItemSubject(item), getItemSender(item)]);

      if (mode === "read") {
        setStatus(options.replyAll ? "Generating Reply All draft..." : "Generating reply draft...");
        const bodyText = (await getItemBodyText(item)).trim();
        if (loadVersion !== state.loadVersion) return;

        // Reuse pre-generated draft from custom endpoint if available
        const customEndpointUrl = getVar("customendpoint_url");
        if (isConfiguredValue(customEndpointUrl)) {
          let htmlDraft = state.draft;
          if (!htmlDraft) {
            const resp = await callCustomEndpoint(
              { fromEmailAddress: sender, subject: subject || "Unknown", body: bodyText },
              signal
            );
            htmlDraft = sanitizeHtml(resp?.response?.answer?.email_draft || "");
          }
          if (!htmlDraft) throw new Error("Custom endpoint returned an empty draft.");
          state.draft = htmlDraft;
          await openReplyFormFromReadMode(item, htmlDraft, { replyAll: Boolean(options.replyAll) });
          setStatus("Reply draft opened. Pin this pane to edit the reply in place.");
          return;
        }

        const helpdeskPrompt = getVar("helpdeskPrompt") || FALLBACK_HELPDESK_PROMPT;
        const result = await callGeminiInteractions({
          input:
            `INCOMING_EMAIL_FROM: ${sender || "Sender"}\n` +
            `INCOMING_EMAIL_SUBJECT: ${subject || "(No subject)"}\n` +
            `INCOMING_EMAIL_BODY:\n${bodyText}\n\n` +
            "Draft a concise, professional reply using the setDraftBody tool.",
          systemInstruction: helpdeskPrompt,
          tools: buildEmailTools({ allowSubject: false }),
          generationConfig: {
            tool_choice: { allowed_tools: { mode: "any", tools: ["setDraftBody"] } },
          },
          signal,
        });
        if (loadVersion !== state.loadVersion) return;

        const outcome = await executeToolCalls(result.functionCalls, { replyAll: Boolean(options.replyAll) });
        if (outcome.applied) {
          setStatus(outcome.message);
        } else if (result.text) {
          state.draft = sanitizeHtml(plainTextToHtml(result.text));
          await openReplyFormFromReadMode(item, state.draft, { replyAll: Boolean(options.replyAll) });
          setStatus("Reply draft opened. Pin this pane to edit the reply in place.");
        } else {
          throw new Error("Assistant returned no draft content.");
        }
        return;
      }

      // === COMPOSE MODE: ALWAYS EDIT IN PLACE ===
      setStatus(options.polishOnly ? "Polishing draft in place..." : "Updating draft in place...");
      const fullHtml = await getItemBodyHtml(item);
      if (loadVersion !== state.loadVersion) return;

      const { draftHtml, quotedThreadHtml } = splitComposeBody(fullHtml);
      const draftPlain = htmlToPlainText(draftHtml);
      const threadPlain = htmlToPlainText(quotedThreadHtml);

      let taskInstruction;
      if (options.polishOnly) {
        taskInstruction = draftPlain
          ? "Tighten, polish, and clarify the CURRENT_DRAFT_HTML for clarity and conciseness while keeping the same intent. Apply the update via setDraftBody."
          : "Draft a concise, professional email based on the subject and quoted thread. Apply it via setDraftBody.";
      } else if (draftPlain) {
        taskInstruction =
          "Improve the clarity, structure, and professionalism of CURRENT_DRAFT_HTML while preserving the author's intent. Apply the update via setDraftBody.";
      } else if (threadPlain) {
        taskInstruction =
          "Draft a helpful, professional reply to the QUOTED_EMAIL_THREAD below. Apply the reply via setDraftBody (do not repeat the quoted thread).";
      } else {
        taskInstruction =
          "Draft a concise, professional email based on the CURRENT_SUBJECT. Apply it via setDraftBody.";
      }

      const customEndpointUrl = getVar("customendpoint_url");
      if (isConfiguredValue(customEndpointUrl) && !draftPlain && threadPlain) {
        const resp = await callCustomEndpoint(
          { fromEmailAddress: sender, subject: subject || "Unknown", body: threadPlain },
          signal
        );
        if (loadVersion !== state.loadVersion) return;
        const htmlDraft = sanitizeHtml(resp?.response?.answer?.email_draft || "");
        if (!htmlDraft) throw new Error("Custom endpoint returned an empty draft.");
        await applyComposeHtml(htmlDraft, { createBackup: true, preserveQuotedThread: true });
        setStatus("Draft inserted in place.");
        return;
      }

      const contextSections = [
        `CURRENT_SUBJECT: ${subject || "(No subject)"}`,
        draftHtml ? `CURRENT_DRAFT_HTML:\n${draftHtml}` : "CURRENT_DRAFT_HTML: (empty)",
      ];
      if (threadPlain) {
        contextSections.push(`QUOTED_EMAIL_THREAD (read-only context, do not repeat):\n${threadPlain}`);
      }
      contextSections.push(`TASK:\n${taskInstruction}`);

      const result = await callGeminiInteractions({
        input: contextSections.join("\n\n"),
        systemInstruction: getVar("helpdeskPrompt") || FALLBACK_HELPDESK_PROMPT,
        tools: buildEmailTools({ allowSubject: !subject }),
        generationConfig: {
          tool_choice: { allowed_tools: { mode: "any", tools: ["setDraftBody"] } },
        },
        signal,
      });
      if (loadVersion !== state.loadVersion) return;

      const outcome = await executeToolCalls(result.functionCalls);
      if (outcome.applied) {
        setStatus(outcome.message);
      } else if (result.text) {
        await applyComposeHtml(result.text, { createBackup: true, preserveQuotedThread: true });
        setStatus("Draft updated in place.");
      } else {
        throw new Error("Assistant returned no draft content.");
      }
    } catch (err) {
      if (err?.name === "AbortError" || loadVersion !== state.loadVersion) return;
      log(`Quick action error: ${err?.message || err}`);
      setStatus(`Error: ${err?.message || "Could not generate draft."}`, { isError: true });
    } finally {
      if (loadVersion === state.loadVersion) {
        if (primaryBtn) primaryBtn.disabled = false;
        if (secondaryBtn) secondaryBtn.disabled = false;
      }
    }
  }

  /**
   * Handle user chat query.
   * Uses native Gemini Interactions API function calling (auto mode) so the model can
   * either answer questions directly OR edit the draft/subject in place without rigid
   * keyword filters blocking legitimate edit requests.
   * @returns {Promise<void>}
   */
  async function handleChatQuery() {
    const inputEl = document.getElementById("chatInput");
    const sendBtn = document.getElementById("chatSendBtn");
    if (!inputEl || !sendBtn) return;

    const userQuery = inputEl.value.trim();
    if (!userQuery || state.sending) return;

    if (!hasConfiguredBackend()) {
      appendMessage("Please configure your Gemini API key or proxy in Settings first.", "ai");
      return;
    }

    const item = getMailboxItem();
    const mode = getItemMode(item);
    const loadVersion = state.loadVersion;
    const signal = state.abortController?.signal;

    state.sending = true;
    sendBtn.disabled = true;
    inputEl.disabled = true;
    inputEl.value = "";

    appendMessage(userQuery, "user");
    const thinkingEl = appendMessage("Thinking...", "ai", { loading: true });

    try {
      const contextParts = [];

      if (mode === "compose") {
        const [fullHtml, subject] = await Promise.all([getItemBodyHtml(item), getItemSubject(item)]);
        const { draftHtml, quotedThreadHtml } = splitComposeBody(fullHtml);
        const threadPlain = htmlToPlainText(quotedThreadHtml);

        contextParts.push("OUTLOOK_MODE: Compose (you CAN edit the draft and subject directly in place).");
        contextParts.push(`CURRENT_SUBJECT: ${subject || "(No subject)"}`);
        contextParts.push(
          draftHtml ? `CURRENT_DRAFT_HTML:\n${draftHtml}` : "CURRENT_DRAFT_HTML: (empty)"
        );
        if (threadPlain) {
          contextParts.push(`QUOTED_EMAIL_THREAD (read-only context, do not repeat in setDraftBody):\n${threadPlain}`);
        }
      } else if (mode === "read") {
        const [bodyText, subject, sender] = await Promise.all([
          getItemBodyText(item),
          getItemSubject(item),
          getItemSender(item),
        ]);
        contextParts.push(
          "OUTLOOK_MODE: Read (received message is read-only; calling setDraftBody opens a reply draft)."
        );
        contextParts.push(`INCOMING_EMAIL_FROM: ${sender || "Sender"}`);
        contextParts.push(`INCOMING_EMAIL_SUBJECT: ${subject || "(No subject)"}`);
        contextParts.push(`INCOMING_EMAIL_BODY:\n${bodyText.trim()}`);
        if (state.draft) {
          contextParts.push(`LAST_SUGGESTED_DRAFT_HTML:\n${state.draft}`);
        }
      }

      const historyText = formatConversationHistory();
      const promptInput = `${contextParts.join("\n\n")}\n\n${historyText}USER_MESSAGE:\n${userQuery}`;
      const systemInstruction = getVar("chatSystemPrompt") || FALLBACK_CHAT_SYSTEM_PROMPT;

      const result = await callGeminiInteractions({
        input: promptInput,
        systemInstruction,
        tools: mode === "compose" || mode === "read" ? buildEmailTools({ allowSubject: mode === "compose" }) : undefined,
        signal,
      });

      if (loadVersion !== state.loadVersion) return;

      let replyMessage = "";
      if (result.functionCalls.length > 0) {
        const outcome = await executeToolCalls(result.functionCalls);
        if (outcome.applied) {
          replyMessage = outcome.message;
          setStatus(outcome.message);
        }
      }

      if (!replyMessage) {
        replyMessage = result.text || "I couldn't generate a response. Please try rephrasing.";
      }

      if (thinkingEl) {
        thinkingEl.classList.remove("loading");
        thinkingEl.textContent = replyMessage;
      }

      recordConversationTurn("user", userQuery);
      recordConversationTurn("assistant", replyMessage);
    } catch (err) {
      if (err?.name === "AbortError" || loadVersion !== state.loadVersion) return;
      log(`Chat error: ${err?.message || err}`);
      if (thinkingEl) {
        thinkingEl.classList.remove("loading");
        thinkingEl.textContent = `Error: ${err?.message || "Could not connect to the assistant."}`;
      }
    } finally {
      if (loadVersion === state.loadVersion) {
        state.sending = false;
        sendBtn.disabled = false;
        inputEl.disabled = false;
        inputEl.focus();
        const history = document.getElementById("chatHistory");
        if (history) history.scrollTop = history.scrollHeight;
      }
    }
  }

  /* ============================
     Item Lifecycle (Sticky / Pinnable Task Pane)
     ============================ */

  /**
   * Load and initialize UI state for the currently selected or composed Outlook item.
   * Safe to invoke repeatedly whenever Office.EventType.ItemChanged fires in a pinned pane.
   * @returns {Promise<void>}
   */
  async function loadCurrentItem() {
    // Cancel any in-flight requests from the previous email
    if (state.abortController) {
      state.abortController.abort();
    }
    state.loadVersion += 1;
    const loadVersion = state.loadVersion;
    state.abortController = new AbortController();
    state.draft = "";
    state.sending = false;
    clearChatHistory();
    composeBackupStore.clear();

    const item = getMailboxItem();
    const mode = getItemMode(item);
    state.mode = mode;
    updateModeBadge(mode);

    const sentimentCard = document.getElementById("sentimentContent");
    const primaryBtn = document.getElementById("btnQuickReply");
    const secondaryBtn = document.getElementById("btnSecondaryAction");
    const actionHint = document.getElementById("actionHint");
    const chatDetails = document.getElementById("chatDetails");
    const chatInput = document.getElementById("chatInput");
    const chatSendBtn = document.getElementById("chatSendBtn");

    if (chatInput) chatInput.disabled = false;
    if (chatSendBtn) chatSendBtn.disabled = false;

    if (mode === "none") {
      sentimentCard?.classList.add("hidden");
      if (primaryBtn) {
        primaryBtn.disabled = true;
        primaryBtn.textContent = "Quick Reply";
      }
      if (secondaryBtn) secondaryBtn.classList.add("hidden");
      if (actionHint) actionHint.textContent = "Select an email or open a draft to begin.";
      setStatus("No message selected. Pin this pane to keep it open as you move between emails.");
      return;
    }

    if (mode === "unsupported") {
      sentimentCard?.classList.add("hidden");
      if (primaryBtn) primaryBtn.disabled = true;
      if (secondaryBtn) secondaryBtn.classList.add("hidden");
      if (actionHint) actionHint.textContent = "Only email messages are supported.";
      setStatus("This add-in works with email messages (Read and Compose).");
      return;
    }

    if (mode === "read") {
      log("Initialized READ mode.");
      sentimentCard?.classList.remove("hidden");
      setMetaData("…", "…", "…");
      if (primaryBtn) {
        primaryBtn.disabled = false;
        primaryBtn.textContent = "Quick Reply";
      }
      if (secondaryBtn) {
        secondaryBtn.classList.remove("hidden");
        secondaryBtn.disabled = false;
        secondaryBtn.textContent = "Reply All";
      }
      if (actionHint) {
        actionHint.textContent = "Opens a reply draft. Pin the pane to keep editing in place once composing.";
      }
      if (chatInput) {
        chatInput.placeholder = "Ask about this email or draft a reply...";
      }
      await analyzeReadEmail(item, loadVersion, state.abortController.signal);
      return;
    }

    // COMPOSE MODE
    log("Initialized COMPOSE mode (in-place editing active).");
    sentimentCard?.classList.add("hidden");
    if (primaryBtn) {
      primaryBtn.disabled = false;
      primaryBtn.textContent = "Generate / Improve Draft";
    }
    if (secondaryBtn) {
      secondaryBtn.classList.remove("hidden");
      secondaryBtn.disabled = false;
      secondaryBtn.textContent = "Polish & Shorten";
    }
    if (actionHint) {
      actionHint.textContent = "Edits your current email directly in place — no extra windows opened.";
    }
    if (chatDetails) {
      chatDetails.open = true;
    }
    if (chatInput) {
      chatInput.placeholder = "e.g. Make it shorter, friendlier, or change the subject...";
    }
    if (!hasConfiguredBackend()) {
      setStatus("Configure your Gemini API key or proxy in Settings (gear icon) to edit drafts in place.");
    } else {
      setStatus("Ready — use an action or chat to edit this email directly in place.");
    }
  }

  /**
   * Handle Outlook's ItemChanged event for pinned task panes.
   */
  function handleItemChanged() {
    log("ItemChanged event received — refreshing pane context.");
    loadCurrentItem();
  }

  /* ============================
     One-Time UI Event Wiring
     ============================ */

  /**
   * Populate the Settings dialog fields with current config values.
   */
  function populateSettingsForm() {
    const apiKeyInput = document.getElementById("settingApiKey");
    const modelInput = document.getElementById("settingModel");
    const proxyInput = document.getElementById("settingProxyUrl");
    const customInput = document.getElementById("settingCustomUrl");

    const apiKey = getVar("google_api_key");
    if (apiKeyInput) apiKeyInput.value = isConfiguredValue(apiKey) ? apiKey : "";
    if (modelInput) modelInput.value = getVar("model") || DEFAULT_MODEL;
    const proxyUrl = getVar("proxy_gen_endpoint");
    if (proxyInput) proxyInput.value = isConfiguredValue(proxyUrl) ? proxyUrl : "";
    const customUrl = getVar("customendpoint_url");
    if (customInput) customInput.value = isConfiguredValue(customUrl) ? customUrl : "";
  }

  /**
   * Wire all DOM event listeners once.
   */
  function wireUiOnce() {
    if (state.uiWired || typeof document === "undefined") return;
    state.uiWired = true;

    const primaryBtn = document.getElementById("btnQuickReply");
    if (primaryBtn) {
      primaryBtn.addEventListener("click", () => handleQuickAction({ replyAll: false, polishOnly: false }));
    }

    const secondaryBtn = document.getElementById("btnSecondaryAction");
    if (secondaryBtn) {
      secondaryBtn.addEventListener("click", () => {
        if (state.mode === "read") {
          handleQuickAction({ replyAll: true });
        } else if (state.mode === "compose") {
          handleQuickAction({ polishOnly: true });
        }
      });
    }

    const undoBtn = document.getElementById("btnUndoDraft");
    if (undoBtn) {
      undoBtn.addEventListener("click", async () => {
        const ok = await composeBackupStore.restoreBackup();
        setStatus(ok ? "Previous draft restored in place." : "No backup available to restore.", { isError: !ok });
      });
    }

    const sendBtn = document.getElementById("chatSendBtn");
    if (sendBtn) {
      sendBtn.addEventListener("click", handleChatQuery);
    }

    const chatInput = document.getElementById("chatInput");
    if (chatInput) {
      chatInput.addEventListener("keydown", (e) => {
        if (e.key === "Enter" && !e.shiftKey) {
          e.preventDefault();
          handleChatQuery();
        }
      });
    }

    const clearChatBtn = document.getElementById("btnClearChat");
    if (clearChatBtn) {
      clearChatBtn.addEventListener("click", () => {
        clearChatHistory();
        announceStatus("Chat history cleared.");
      });
    }

    // Native <dialog> for Help (works reliably inside Outlook's sandboxed iframe)
    const helpBtn = document.getElementById("btnHelp");
    const helpDialog = document.getElementById("helpDialog");
    const closeHelpBtn = document.getElementById("btnCloseHelp");
    if (helpBtn && helpDialog) {
      helpBtn.addEventListener("click", () => {
        if (typeof helpDialog.showModal === "function") helpDialog.showModal();
        else helpDialog.setAttribute("open", "");
      });
    }
    if (closeHelpBtn && helpDialog) {
      closeHelpBtn.addEventListener("click", () => {
        if (typeof helpDialog.close === "function") helpDialog.close();
        else helpDialog.removeAttribute("open");
      });
    }

    // Native <dialog> for Settings
    const settingsBtn = document.getElementById("btnSettings");
    const settingsDialog = document.getElementById("settingsDialog");
    const settingsForm = document.getElementById("settingsForm");
    const closeSettingsBtn = document.getElementById("btnCloseSettings");
    const resetSettingsBtn = document.getElementById("btnResetSettings");

    if (settingsBtn && settingsDialog) {
      settingsBtn.addEventListener("click", () => {
        populateSettingsForm();
        if (typeof settingsDialog.showModal === "function") settingsDialog.showModal();
        else settingsDialog.setAttribute("open", "");
      });
    }
    if (closeSettingsBtn && settingsDialog) {
      closeSettingsBtn.addEventListener("click", () => {
        if (typeof settingsDialog.close === "function") settingsDialog.close();
        else settingsDialog.removeAttribute("open");
      });
    }
    if (settingsForm && settingsDialog) {
      settingsForm.addEventListener("submit", (e) => {
        e.preventDefault();
        saveLocalSettings({
          google_api_key: document.getElementById("settingApiKey")?.value || "",
          model: document.getElementById("settingModel")?.value || "",
          proxy_gen_endpoint: document.getElementById("settingProxyUrl")?.value || "",
          customendpoint_url: document.getElementById("settingCustomUrl")?.value || "",
        });
        if (typeof settingsDialog.close === "function") settingsDialog.close();
        else settingsDialog.removeAttribute("open");
        setStatus("Settings saved. Refreshing current item...");
        loadCurrentItem();
      });
    }
    if (resetSettingsBtn && settingsDialog) {
      resetSettingsBtn.addEventListener("click", () => {
        saveLocalSettings({});
        populateSettingsForm();
        setStatus("Local settings cleared; using config.json defaults.");
      });
    }
  }

  /* ============================
     Bootstrap (Office.onReady)
     ============================ */

  if (typeof document !== "undefined") {
    document.addEventListener("DOMContentLoaded", () => {
      wireUiOnce();
    });
  }

  if (typeof root.Office !== "undefined" && typeof root.Office.onReady === "function") {
    root.Office.onReady(async (info) => {
      log(`Office.js ready (${info?.host || "unknown"} / ${info?.platform || "unknown"})`);
      wireUiOnce();

      try {
        await loadConfig("config/config.json");
        log("Loaded config/config.json");
      } catch (err) {
        log(`Config load warning: ${err?.message || err}`);
      }

      try {
        if (Office.context?.officeTheme) {
          applyOfficeThemeVars(Office.context.officeTheme);
        }
        registerThemeChangeHandler();
      } catch (_err) {
        /* ignore theme registration failure */
      }

      // Register ItemChanged handler so pinned ("sticky") task panes stay in sync across emails
      try {
        const mailbox = Office.context?.mailbox;
        if (mailbox && typeof mailbox.addHandlerAsync === "function" && Office.EventType?.ItemChanged) {
          mailbox.addHandlerAsync(Office.EventType.ItemChanged, handleItemChanged, (asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
              log("Registered ItemChanged handler for pinned task pane.");
            } else {
              log(`Failed to register ItemChanged handler: ${asyncResult.error?.message || "unknown"}`);
            }
          });
        }
      } catch (err) {
        log(`ItemChanged registration unavailable: ${err?.message || err}`);
      }

      await loadCurrentItem();
    });
  }

  /* ============================
     Exports (for automated unit tests)
     ============================ */

  const exportedApi = {
    DEFAULT_INTERACTIONS_ENDPOINT,
    DEFAULT_MODEL,
    DEFAULT_PROXY_ENDPOINT,
    isConfiguredValue,
    removeHtmlFences,
    extractBodyFragment,
    isSafeHref,
    sanitizeHtml,
    plainTextToHtml,
    htmlToPlainText,
    splitComposeBody,
    getItemMode,
    buildEmailTools,
    parseInteractionsResponse,
    isRetriableStatus,
    callGeminiInteractions,
    applyComposeHtml,
    executeToolCalls,
    loadConfig,
    configMap,
    state,
    composeBackupStore,
  };

  root.__COMMS_ASSIST__ = exportedApi;
  if (typeof module !== "undefined" && module.exports) {
    module.exports = exportedApi;
  }
})(typeof globalThis !== "undefined" ? globalThis : window);
