import { test } from "node:test";
import assert from "node:assert/strict";
import { resolveOwnershipHistoryRows } from "./app.js";

// Reproduces the reported bug: an entity has a CURRENT/latest ownership set and a stale
// ownership set that both start on the same effectiveFrom date (e.g. the stale set was
// left behind by an older edit). Business-effective-dating lookups (asOf) must resolve
// to the most recently changed set for that date, not surface both.
test("keeps only the most recently changed set when two setIds share the same effectiveFrom", () => {
  const rows = [
    // Stale set, recorded earlier.
    { type: "owns", to: "entity:child", from: "entity:ownerA", percent: 100, effectiveFrom: "2025-12-31", setId: "2025-12-31-old", changedAt: "2025-01-01T00:00:00.000Z" },
    // Later correction for the same date, recorded afterwards — this is the one that
    // should "win" and match what the current table / ownership editor show.
    { type: "owns", to: "entity:child", from: "entity:ownerB", percent: 100, effectiveFrom: "2025-12-31", setId: "2025-12-31-new", changedAt: "2026-01-15T00:00:00.000Z" },
  ];

  const resolved = resolveOwnershipHistoryRows(rows);

  assert.equal(resolved.length, 1);
  assert.equal(resolved[0].from, "entity:ownerB");
  assert.equal(resolved[0].setId, "2025-12-31-new");
});

test("collapses duplicate owner rows left behind within the same winning set", () => {
  const rows = [
    { type: "owns", to: "entity:child", from: "entity:ownerA", percent: 60, effectiveFrom: "2025-12-31", setId: "set-1", changedAt: "2026-01-01T00:00:00.000Z" },
    // Same set, same owner, edited again later — only the latest percent should remain.
    { type: "owns", to: "entity:child", from: "entity:ownerA", percent: 75, effectiveFrom: "2025-12-31", setId: "set-1", changedAt: "2026-01-02T00:00:00.000Z" },
    { type: "owns", to: "entity:child", from: "entity:ownerB", percent: 25, effectiveFrom: "2025-12-31", setId: "set-1", changedAt: "2026-01-01T00:00:00.000Z" },
  ];

  const resolved = resolveOwnershipHistoryRows(rows);

  assert.equal(resolved.length, 2);
  const ownerA = resolved.find((r) => r.from === "entity:ownerA");
  assert.equal(ownerA.percent, 75);
});

test("leaves distinct-date sets for the same entity untouched", () => {
  const rows = [
    { type: "owns", to: "entity:child", from: "entity:ownerA", percent: 100, effectiveFrom: "2024-01-01", setId: "set-early", changedAt: "2024-01-01T00:00:00.000Z" },
    { type: "owns", to: "entity:child", from: "entity:ownerB", percent: 100, effectiveFrom: "2025-12-31", setId: "set-late", changedAt: "2025-12-31T00:00:00.000Z" },
  ];

  const resolved = resolveOwnershipHistoryRows(rows);

  assert.equal(resolved.length, 2);
});

test("passes through legacy rows that have no setId", () => {
  const rows = [
    { type: "owns", to: "entity:child", from: "entity:ownerA", percent: 100, effectiveFrom: "2020-01-01" },
  ];

  const resolved = resolveOwnershipHistoryRows(rows);

  assert.equal(resolved.length, 1);
  assert.equal(resolved[0].from, "entity:ownerA");
});
