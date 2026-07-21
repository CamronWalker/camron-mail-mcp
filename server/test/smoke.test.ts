import { test } from "node:test";
import assert from "node:assert";
import { mailDir } from "../src/paths.ts";

test("mailDir points at a Mail folder", () => {
  assert.ok(mailDir.endsWith("Mail"), `Expected mailDir to end with "Mail" but got: ${mailDir}`);
});
