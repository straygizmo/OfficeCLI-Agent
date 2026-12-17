import path from "node:path";

/** True when `file` is `dir` itself or somewhere below it (case-insensitive on Windows). */
export function isWithin(file: string, dir: string): boolean {
  const rel = path.relative(path.resolve(dir), path.resolve(file));
  return rel === "" || (!rel.startsWith("..") && !path.isAbsolute(rel));
}

/** True when `file` is inside one of `roots` (the session workspace and the allowed folders). */
export function isWithinAny(file: string, roots: readonly string[]): boolean {
  return roots.some((root) => isWithin(file, root));
}

/**
 * True for a runtime "read" permission request (e.g. the built-in `view` tool) whose path is inside one of
 * `roots`. The request looks like { kind: "read", path, intention, toolCallId }; a request without an absolute
 * path is never covered, so it still goes to the user.
 */
export function isReadInsideRoots(request: { kind: string }, roots: readonly string[]): boolean {
  if (request.kind !== "read") return false;
  const target = (request as { path?: unknown }).path;
  if (typeof target !== "string" || !path.isAbsolute(target)) return false;
  return isWithinAny(target, roots);
}
