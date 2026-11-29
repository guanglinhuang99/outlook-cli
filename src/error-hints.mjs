import { readFileSync } from 'node:fs';

// One catalog for every entry point; macos/mcp_server.py reads the same file.
const catalog = JSON.parse(readFileSync(new URL('./error-hints.json', import.meta.url), 'utf8'));

export function nextStep(code) {
  return Object.hasOwn(catalog.codes, code) ? catalog.codes[code] : catalog.default;
}

export function catalogCodes() {
  return Object.keys(catalog.codes);
}

export function errorBody(error, fallbackCode) {
  const code = error.code ?? fallbackCode;
  return { code, message: error.message, next_step: nextStep(code) };
}

// Per-item errors share one next step per code, so long error lists stay small.
export function withNextSteps(result) {
  if (!result || typeof result !== 'object' || !Array.isArray(result.errors)) return result;
  const codes = [...new Set(result.errors.map(item => item?.code).filter(code => typeof code === 'string'))];
  if (!codes.length) return result;
  return { ...result, next_steps: Object.fromEntries(codes.map(code => [code, nextStep(code)])) };
}
