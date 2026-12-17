import { test } from "node:test";
import assert from "node:assert/strict";
import os from "node:os";
import path from "node:path";
import { addAllowedDirectory, isRootDirectory, sanitizeAllowedDirectories, copilotHome, copilotMcpConfigPath, copilotSkillsDir, loadConfig, withName, type HostConfig } from "../src/config.js";

// Only paths that never reach saveConfig (which writes the real ~/.officecli-agent/config.json).
test("addAllowedDirectory refuses relative, missing and non-folder paths", () => {
  const cfg = { allowedDirectories: [] } as unknown as HostConfig;
  assert.throws(() => addAllowedDirectory(cfg, "relative\\dir"), { code: "notAbsolute" });
  assert.throws(() => addAllowedDirectory(cfg, "   "), { code: "notAbsolute" });
  const missing = path.join(os.tmpdir(), "no-such-dir-officecli-agent-test");
  assert.throws(() => addAllowedDirectory(cfg, missing), { code: "notFound", detail: missing });
  assert.throws(() => addAllowedDirectory(cfg, path.join(process.cwd(), "package.json")), { code: "notFound" });
  assert.deepEqual(cfg.allowedDirectories, []);
});

test("isRootDirectory spots drive and share roots only", () => {
  assert.equal(isRootDirectory("C:\\"), true);
  assert.equal(isRootDirectory("c:/"), true);
  assert.equal(isRootDirectory("\\\\server\\share\\"), true);
  assert.equal(isRootDirectory("\\\\server\\share"), true);
  assert.equal(isRootDirectory("C:\\Users"), false);
  assert.equal(isRootDirectory("\\\\server\\share\\docs"), false);
});

test("addAllowedDirectory refuses a drive root and a sixth folder", () => {
  const root = path.parse(os.tmpdir()).root;
  const cfg = { allowedDirectories: [] } as unknown as HostConfig;
  assert.throws(() => addAllowedDirectory(cfg, root), { code: "isRoot" });
  const full = { allowedDirectories: ["C:\\a", "C:\\b", "C:\\c", "C:\\d", "C:\\e"] } as unknown as HostConfig;
  assert.throws(() => addAllowedDirectory(full, os.tmpdir()), { code: "tooMany" });
  // A folder already in a full list is not an error.
  const fullWithTmp = { allowedDirectories: ["C:\\a", "C:\\b", "C:\\c", "C:\\d", os.tmpdir()] } as unknown as HostConfig;
  assert.equal(addAllowedDirectory(fullWithTmp, os.tmpdir()), os.tmpdir());
});

test("sanitizeAllowedDirectories drops roots and keeps the first five", () => {
  assert.deepEqual(
    sanitizeAllowedDirectories(["C:\\", "C:\\a", "D:\\", "C:\\b", "C:\\c", "C:\\d", "C:\\e", "C:\\f"]),
    ["C:\\a", "C:\\b", "C:\\c", "C:\\d", "C:\\e"],
  );
});

test("addAllowedDirectory keeps one entry per folder (case, quotes, trailing separator)", () => {
  const dir = os.tmpdir();
  const list = [dir];
  const cfg = { allowedDirectories: list } as unknown as HostConfig;
  assert.equal(addAllowedDirectory(cfg, `"${dir.toUpperCase()}\\"`), dir);
  assert.equal(cfg.allowedDirectories, list);
});

test("withName adds once and removes", () => {
  assert.deepEqual(withName([], "a", true), ["a"]);
  assert.deepEqual(withName(["a"], "a", true), ["a"]);
  assert.deepEqual(withName(["a", "b"], "a", false), ["b"]);
  assert.deepEqual(withName(["b"], "a", false), ["b"]);
});

test("copilot paths honour COPILOT_HOME", () => {
  const before = process.env.COPILOT_HOME;
  try {
    process.env.COPILOT_HOME = "C:\\ch";
    assert.equal(copilotMcpConfigPath(), path.join("C:\\ch", "mcp-config.json"));
    assert.equal(copilotSkillsDir(), path.join("C:\\ch", "skills"));
    delete process.env.COPILOT_HOME;
    assert.equal(copilotHome(), path.join(os.homedir(), ".copilot"));
  } finally {
    if (before !== undefined) process.env.COPILOT_HOME = before;
  }
});

test("loadConfig defaults the disabled lists to empty arrays", () => {
  const cfg = loadConfig({ disabledMcpServers: undefined as unknown as string[], disabledSkills: undefined as unknown as string[] });
  assert.deepEqual(cfg.disabledMcpServers, []);
  assert.deepEqual(cfg.disabledSkills, []);
});
