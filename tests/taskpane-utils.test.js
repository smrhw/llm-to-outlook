const assert = require("assert");
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const { parseHTML } = require("linkedom");

const root = path.resolve(__dirname, "..");
const sourcePath = path.join(root, "src", "taskpane", "taskpane.js");
const { document, Node } = parseHTML("<html><body></body></html>");

const source = fs.readFileSync(sourcePath, "utf8")
  .replace(/^import .+;$/gm, "")
  .replace(/export\s*\{[\s\S]*?\};?\s*$/m, "");

const context = {
  console,
  document,
  Node,
  NodeFilter: { SHOW_TEXT: 4 },
  setInterval,
  setTimeout,
  clearInterval,
  clearTimeout
};
vm.createContext(context);
vm.runInContext(source, context, { filename: sourcePath });

const tests = [];

function test(name, fn) {
  tests.push({ name, fn });
}

function assertIncludes(value, expected, message) {
  assert.ok(value.includes(expected), `${message}. Expected "${value}" to include "${expected}".`);
}

test("parseEmailHtml separates current message from previous thread", () => {
  const objects = new Map();
  const parsed = context.parseEmailHtml(`
    <div>Hello client,</div>
    <div>Please see the figures below.</div>
    <table><tr><td>Q1</td><td>120</td></tr></table>
    <div id="divRplyFwdMsg">From: Client<br>Sent: Monday</div>
    <div>Previous email body</div>
  `, objects);

  assertIncludes(parsed.currentMessage, "Hello client", "Current message should keep draft text");
  assertIncludes(parsed.currentMessage, "[[TABLE_1]]", "Current message should preserve a table placeholder");
  assertIncludes(parsed.threadContent, "Previous email body", "Thread content should include previous body");
  assert.ok(objects.get("[[TABLE_1]]")?.includes("<table"), "Objects map should retain original table HTML");
});

test("signature extraction and stripping preserve only user-authored text", () => {
  const html = `
    <div>Can you confirm?</div>
    <div id="Signature">
      <p>Best regards,</p>
      <p>Sam</p>
    </div>
  `;
  const signature = context.extractSignatureFromHtml(html);
  const stripped = context.stripSignature("Can you confirm?\nBest regards,\nSam", signature);

  assertIncludes(signature, "Best regards", "Signature should be detected from Outlook signature block");
  assert.strictEqual(stripped.trim(), "Can you confirm?");
});

test("extractPreservedContent keeps signature and thread HTML for body replacement", () => {
  const preserved = context.extractPreservedContent(`
    <div>Current draft</div>
    <div id="Signature"><p>Regards,</p><p>Sam</p></div>
    <div id="divRplyFwdMsg">From: Client<br>Sent: Monday</div>
    <div>Earlier message</div>
  `);

  assertIncludes(preserved.signatureHtml, "Regards", "Signature HTML should be preserved");
  assertIncludes(preserved.threadHtml, "Earlier message", "Thread HTML should be preserved");
});

test("sanitizeHtml removes unsafe markup while keeping email formatting", () => {
  const sanitized = context.sanitizeHtml(`
    <p onclick="alert(1)" style="margin-bottom: 12px; background-image: url(javascript:alert(1));">Hello <strong>there</strong></p>
    <script>alert(1)</script>
    <a href="javascript:alert(1)">bad link</a>
    <img src="cid:image001.png" onerror="alert(1)" alt="Chart">
    <table><tr><td>Cell</td></tr></table>
  `);

  assertIncludes(sanitized, "<strong>there</strong>", "Safe text formatting should remain");
  assertIncludes(sanitized, "<table>", "Tables should remain");
  assertIncludes(sanitized, 'src="cid:image001.png"', "CID images should remain");
  assert.ok(!sanitized.includes("onclick"), "Event handlers should be removed");
  assert.ok(!sanitized.includes("onerror"), "Image event handlers should be removed");
  assert.ok(!sanitized.includes("<script"), "Script tags should be removed");
  assert.ok(!sanitized.includes("javascript:"), "Unsafe URLs should be removed");
  assert.ok(!sanitized.includes("url("), "Unsafe CSS URL values should be removed");
});

test("formatBodyForInsert converts plain text lists and sanitizes output", () => {
  const html = context.formatBodyForInsert("Hello\n\n- First\n- Second");

  assert.ok(/<p style="margin-top: 0; margin-bottom: 15px;?">Hello<\/p>/.test(html), `Paragraph should be formatted for Outlook. Received "${html}".`);
  assert.ok(/<ul style="margin-bottom: 15px;?">/.test(html), `List should be formatted for Outlook. Received "${html}".`);
  assert.ok(!html.includes("<p></p>"), "Formatting should not create empty paragraphs");
});

let failed = 0;
for (const { name, fn } of tests) {
  try {
    fn();
    console.log(`PASS ${name}`);
  } catch (error) {
    failed += 1;
    console.error(`FAIL ${name}`);
    console.error(error.message);
  }
}

if (failed > 0) {
  process.exit(1);
}

console.log(`Tests passed: ${tests.length}`);
