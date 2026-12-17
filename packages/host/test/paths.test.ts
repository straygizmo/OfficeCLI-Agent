import { test } from "node:test";
import assert from "node:assert/strict";
import { isReadInsideRoots, isWithin } from "../src/paths.js";

test("isWithin: the folder itself and anything below it, case-insensitive", () => {
  assert.equal(isWithin("C:\\Data\\docs\\a.txt", "C:\\Data"), true);
  assert.equal(isWithin("c:\\data\\DOCS\\a.txt", "C:\\Data\\"), true);
  assert.equal(isWithin("C:\\Data", "C:\\Data"), true);
  assert.equal(isWithin("C:\\Database\\a.txt", "C:\\Data"), false);
  assert.equal(isWithin("C:\\Data\\..\\secret.txt", "C:\\Data"), false);
  assert.equal(isWithin("D:\\Data\\a.txt", "C:\\Data"), false);
});

test("isReadInsideRoots covers only read requests with an absolute path under a root", () => {
  const roots = ["C:\\ws\\abc", "C:\\Allowed"];
  const read = (p: unknown) => ({ kind: "read", toolCallId: "t", intention: "Read file", path: p });
  assert.equal(isReadInsideRoots(read("C:\\Allowed\\memo.txt"), roots), true);
  assert.equal(isReadInsideRoots(read("C:\\ws\\abc\\out.docx"), roots), true);
  assert.equal(isReadInsideRoots(read("C:\\Outside\\memo.txt"), roots), false);
  assert.equal(isReadInsideRoots(read("C:\\Allowed\\..\\Outside\\memo.txt"), roots), false);
  assert.equal(isReadInsideRoots(read("memo.txt"), roots), false);
  assert.equal(isReadInsideRoots(read(undefined), roots), false);
  assert.equal(isReadInsideRoots({ kind: "write", path: "C:\\Allowed\\memo.txt" } as { kind: string }, roots), false);
  assert.equal(isReadInsideRoots(read("C:\\Allowed\\memo.txt"), []), false);
});
