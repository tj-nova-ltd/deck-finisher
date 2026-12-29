import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";

const html = fs.readFileSync(new URL("./index.html", import.meta.url), "utf-8");
const js = fs.readFileSync(new URL("./app.js", import.meta.url), "utf-8");

assert.ok(!html.includes("pages.dev"), "index.html must not contain legacy pages.dev URLs");
assert.ok(!js.includes("pages.dev"), "app.js must not contain legacy pages.dev URLs");
assert.ok(!js.includes("机会雷达"), "app.js must not contain internal notes");

// Minimal DOM stub to boot app.js and exercise window.__deck parser & themes
function makeEl() {
  return {
    value: "",
    textContent: "",
    innerHTML: "",
    placeholder: "",
    style: {},
    dataset: {},
    scrollTop: 0,
    classList: { add() {}, remove() {}, toggle() {} },
    addEventListener() {},
    appendChild() {},
    focus() {},
    getAttribute() { return ""; },
    querySelector() { return makeEl(); },
    querySelectorAll() { return []; },
  };
}
const els = new Map();
const doc = {
  documentElement: { lang: "en" },
  head: makeEl(),
  getElementById(id) {
    if (!els.has(id)) els.set(id, makeEl());
    return els.get(id);
  },
  createElement() { return makeEl(); },
  querySelectorAll() { return []; },
};
const sandbox = {
  window: {},
  document: doc,
  localStorage: { getItem: () => "en", setItem: () => {} },
  navigator: { language: "en-US" },
  setTimeout: () => 1,
  clearTimeout: () => {},
};
vm.runInNewContext(js, sandbox);

const api = sandbox.window.__deck;
assert.ok(api && typeof api.parse === "function", "window.__deck.parse must be exposed");
assert.equal(api.THEMES.length, 4, "Expected 4 presentation themes");

const parsed = api.parse("# Cover Title\n> Cover Subtitle\n\n## Slide Two\n- Bullet A\n  - Sub-bullet B\n- Bullet C");
assert.equal(parsed.length, 2);
assert.equal(parsed[0].type, "title");
assert.equal(parsed[0].title, "Cover Title");
assert.equal(parsed[0].sub, "Cover Subtitle");
assert.equal(parsed[1].type, "content");
assert.equal(parsed[1].bullets.length, 3);
assert.equal(parsed[1].bullets[1].level, 1);

console.log("Deck Finisher outline parser, 4 themes & clean-room assertions: ALL GREEN");
