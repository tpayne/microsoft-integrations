import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const paneJsSource = fs.readFileSync(path.join(rootDir, "src", "outlook", "pane.js"), "utf8");

/**
 * Load pane.js inside a fresh VM context with optional mock Office/fetch globals.
 */
function loadPaneModule(overrides = {}) {
  const sandbox = {
    console,
    setTimeout,
    clearTimeout,
    AbortController,
    DOMException,
    URL,
    fetch: overrides.fetch || (async () => { throw new Error("fetch not mocked"); }),
    Office: overrides.Office,
    ...overrides,
  };
  sandbox.globalThis = sandbox;
  sandbox.window = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(paneJsSource, sandbox, { filename: "pane.js" });
  return { api: sandbox.__COMMS_ASSIST__, sandbox };
}

test("getItemMode accurately distinguishes Read, Compose, Appointment, and None", () => {
  const Office = {
    MailboxEnums: { ItemType: { Message: "message", Appointment: "appointment" } },
  };
  const { api } = loadPaneModule({ Office });

  assert.equal(api.getItemMode(null), "none");
  assert.equal(api.getItemMode({ itemType: "appointment" }), "unsupported");
  assert.equal(
    api.getItemMode({ itemType: "message", body: { getAsync() {} }, displayReplyForm() {} }),
    "read"
  );
  assert.equal(
    api.getItemMode({ itemType: "message", body: { getAsync() {}, setAsync() {} } }),
    "compose"
  );
});

test("isConfiguredValue rejects empty strings and <PLACEHOLDER> tokens", () => {
  const { api } = loadPaneModule();

  assert.equal(api.isConfiguredValue(""), false);
  assert.equal(api.isConfiguredValue("   "), false);
  assert.equal(api.isConfiguredValue("<ENTERENDPOINTHERE>"), false);
  assert.equal(api.isConfiguredValue("<ENTERYOUCODEHERE>"), false);
  assert.equal(api.isConfiguredValue(null), false);

  assert.equal(api.isConfiguredValue("AIzaSyRealKey123"), true);
  assert.equal(api.isConfiguredValue("https://proxy.example.com/api/interactions"), true);
});

test("sanitizeHtml strips dangerous tags, event handlers, and unsafe protocols", () => {
  const { api } = loadPaneModule();

  const dirty =
    '```html\n<html><body><p onclick="alert(1)">Hello</p>' +
    "<script>evil()</script>" +
    "<img src=x onerror=alert(2)>" +
    '<iframe src="https://evil.test"></iframe>' +
    '<a href="javascript:alert(3)">bad</a>' +
    '<a href="https://example.com">good</a></body></html>\n```';

  const clean = api.sanitizeHtml(dirty);
  assert.ok(!clean.includes("<script"), "script tags must be stripped");
  assert.ok(!clean.includes("<iframe"), "iframe tags must be stripped");
  assert.ok(!clean.includes("onclick"), "quoted event handlers must be stripped");
  assert.ok(!clean.includes("onerror"), "unquoted event handlers must be stripped");
  assert.ok(!clean.includes("javascript:"), "javascript: hrefs must be neutralized");
  assert.ok(!clean.includes("<html>") && !clean.includes("<body>"), "outer wrappers must be stripped");
  assert.ok(clean.includes("Hello"), "safe text must remain");
  assert.ok(clean.includes("https://example.com"), "safe https link must remain");
});

test("splitComposeBody separates user draft from Outlook quoted reply thread", () => {
  const { api } = loadPaneModule();

  const replyHtml =
    '<html><body><p>Thanks for reaching out!</p><div id="appendonsend"></div>' +
    '<div id="divRplyFwdMsg"><p>Original email from Bob</p></div></body></html>';

  const { draftHtml, quotedThreadHtml } = api.splitComposeBody(replyHtml);
  assert.equal(draftHtml, "<p>Thanks for reaching out!</p>");
  assert.ok(quotedThreadHtml.includes('id="appendonsend"'));
  assert.ok(quotedThreadHtml.includes("Original email from Bob"));

  const freshEmail = "<p>Brand new draft</p>";
  const freshSplit = api.splitComposeBody(freshEmail);
  assert.equal(freshSplit.draftHtml, "<p>Brand new draft</p>");
  assert.equal(freshSplit.quotedThreadHtml, "");
});

test("parseInteractionsResponse handles steps schema (text + function_call) and legacy fallback", () => {
  const { api } = loadPaneModule();

  const stepsResp = {
    id: "int_1",
    status: "requires_action",
    steps: [
      { type: "thought", signature: "sig123" },
      {
        type: "function_call",
        id: "fc_1",
        name: "setDraftBody",
        arguments: { htmlContent: "<p>Updated draft</p>", summary: "Made concise." },
      },
      {
        type: "model_output",
        content: [{ type: "text", text: "Done!" }],
      },
    ],
  };

  const parsed = api.parseInteractionsResponse(stepsResp);
  assert.equal(parsed.text, "Done!");
  assert.equal(parsed.functionCalls.length, 1);
  assert.equal(parsed.functionCalls[0].name, "setDraftBody");
  assert.equal(parsed.functionCalls[0].args.htmlContent, "<p>Updated draft</p>");

  const legacyResp = {
    candidates: [{ content: { parts: [{ text: "Legacy reply" }] } }],
  };
  const parsedLegacy = api.parseInteractionsResponse(legacyResp);
  assert.equal(parsedLegacy.text, "Legacy reply");
  assert.equal(parsedLegacy.functionCalls.length, 0);
});

test("callGeminiInteractions sends x-goog-api-key header, v1/interactions payload, and does not retry 4xx", async () => {
  const calls = [];
  const mockFetch = async (url, opts) => {
    calls.push({ url, opts });
    if (calls.length === 1) {
      return {
        ok: true,
        status: 200,
        json: async () => ({
          id: "int_ok",
          steps: [{ type: "model_output", content: [{ type: "text", text: "Hello!" }] }],
        }),
      };
    }
    return {
      ok: false,
      status: 401,
      text: async () => "Invalid API key",
    };
  };

  const { api } = loadPaneModule({ fetch: mockFetch });
  api.configMap.set("google_api_key", "test-secret-key");
  api.configMap.set("model", "gemini-4-hydrogen");

  const okRes = await api.callGeminiInteractions({
    input: "Say hi",
    systemInstruction: "Be brief",
  });
  assert.equal(okRes.text, "Hello!");
  assert.equal(calls.length, 1);
  assert.equal(calls[0].url, "https://generativelanguage.googleapis.com/v1/interactions");
  assert.ok(!calls[0].url.includes("test-secret-key"), "API key must never be in the URL query string");
  assert.equal(calls[0].opts.headers["x-goog-api-key"], "test-secret-key");
  const sentBody = JSON.parse(calls[0].opts.body);
  assert.equal(sentBody.model, "gemini-4-hydrogen");
  assert.equal(sentBody.store, false);

  await assert.rejects(
    () => api.callGeminiInteractions({ input: "Fail 401" }),
    /401/
  );
  assert.equal(calls.length, 2, "401 client error must NOT be retried");
});

test("executeToolCalls edits Compose body and subject in place without opening new windows and supports Undo", async () => {
  let currentBody = '<p>Old draft</p><div id="appendonsend"></div><p>Original thread</p>';
  let currentSubject = "Old Subject";
  let displayNewCalled = false;

  const mockItem = {
    itemType: "message",
    body: {
      getAsync(_type, cb) {
        cb({ status: "succeeded", value: currentBody });
      },
      setAsync(val, _opts, cb) {
        currentBody = val;
        cb({ status: "succeeded" });
      },
    },
    subject: {
      getAsync(cb) {
        cb({ status: "succeeded", value: currentSubject });
      },
      setAsync(val, cb) {
        currentSubject = val;
        cb({ status: "succeeded" });
      },
    },
  };

  const Office = {
    MailboxEnums: { ItemType: { Message: "message", Appointment: "appointment" } },
    CoercionType: { Html: "html", Text: "text" },
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    context: {
      mailbox: {
        item: mockItem,
        displayNewMessageForm() {
          displayNewCalled = true;
        },
      },
    },
  };

  const { api } = loadPaneModule({ Office });
  api.state.mode = "compose";

  const outcome = await api.executeToolCalls([
    { name: "setDraftBody", args: { htmlContent: "<p>New polished draft</p>", summary: "Polished draft." } },
    { name: "setSubject", args: { subject: "Updated Subject" } },
  ]);

  assert.equal(outcome.applied, true);
  assert.equal(displayNewCalled, false, "Compose mode must NEVER open a new compose window");
  assert.ok(currentBody.includes("<p>New polished draft</p>"), "New draft HTML must be applied in place");
  assert.ok(currentBody.includes("Original thread"), "Quoted reply thread must be preserved");
  assert.equal(currentSubject, "Updated Subject", "Subject must be updated in place");

  // Verify Undo restores both body and subject faithfully
  const restored = await api.composeBackupStore.restoreBackup();
  assert.equal(restored, true);
  assert.ok(currentBody.includes("<p>Old draft</p>"));
  assert.equal(currentSubject, "Old Subject");
});

test("manifest.xml declares SupportsPinning on both Read and Compose command surfaces", () => {
  const manifestXml = fs.readFileSync(
    path.join(rootDir, "src", "outlook", "resources", "manifest.xml"),
    "utf8"
  );
  const matches = manifestXml.match(/<SupportsPinning>\s*true\s*<\/SupportsPinning>/g) || [];
  assert.equal(matches.length, 2, "SupportsPinning must be enabled on both Read and Compose surfaces");
  assert.ok(manifestXml.includes("MessageReadCommandSurface"));
  assert.ok(manifestXml.includes("MessageComposeCommandSurface"));
});
