import test from "node:test";
import assert from "node:assert/strict";
import { normalizeDateInput } from "./helpers.js";

// Regression coverage for a native <input type="date">'s year segment being typed
// one digit at a time (e.g. "2026" typed as 2, 0, 2, 6): the browser reports a
// zero-padded partial year ("0002", "0020", "0202", "2026") after each keystroke.

test("normalizeDateInput rejects a 1-2 digit year instead of shifting it to 19xx", () => {
  // `new Date(Date.UTC(2, 0, 15))` legacy-interprets year 2 as 1902 — must not leak through.
  assert.equal(normalizeDateInput("0002-01-15"), "");
  assert.equal(normalizeDateInput("0000-01-15"), "");
  assert.equal(normalizeDateInput("0020-01-15"), "");
  assert.equal(normalizeDateInput("0099-01-15"), "");
});

test("normalizeDateInput keeps a 3-digit (or other non-legacy) year zero-padded to 4 digits", () => {
  assert.equal(normalizeDateInput("0202-01-15"), "0202-01-15");
});

test("normalizeDateInput passes a complete 4-digit year through unchanged", () => {
  assert.equal(normalizeDateInput("2026-01-15"), "2026-01-15");
  assert.equal(normalizeDateInput("1900-01-15"), "1900-01-15");
});
