import { describe, expect, it } from 'vitest';
import { readFileSync } from 'fs';
import { fileURLToPath } from 'url';
import path from 'path';
import { TOOL_CATEGORIES, getCombinedPresetPattern } from '../src/tool-categories.js';

if (!globalThis.File) (globalThis as unknown as { File: typeof Blob }).File = Blob;

const { api } = await import('../src/generated/client.js');

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

interface Endpoint {
  toolName: string;
  pathPattern: string;
  method: string;
  scopes?: string[];
  workScopes?: string[];
  llmTip?: string;
}

const endpoints: Endpoint[] = JSON.parse(
  readFileSync(path.join(__dirname, '..', 'src', 'endpoints.json'), 'utf8')
);

describe('OneNote: search-onenote-pages and update-onenote-page', () => {
  describe('endpoints.json entries', () => {
    it('declares search-onenote-pages with Notes.Read on GET /me/onenote/pages', () => {
      const entry = endpoints.find((e) => e.toolName === 'search-onenote-pages');
      expect(entry).toBeDefined();
      expect(entry?.method).toBe('get');
      expect(entry?.pathPattern).toBe('/me/onenote/pages');
      expect(entry?.scopes).toEqual(['Notes.Read']);
      expect(entry?.workScopes).toBeUndefined();
      expect(entry?.llmTip).toMatch(/\$search/);
    });

    it('declares update-onenote-page with Notes.ReadWrite on POST onenotePatchContent', () => {
      const entry = endpoints.find((e) => e.toolName === 'update-onenote-page');
      expect(entry).toBeDefined();
      expect(entry?.method).toBe('post');
      expect(entry?.pathPattern).toBe('/me/onenote/pages/{onenotePage-id}/onenotePatchContent');
      expect(entry?.scopes).toEqual(['Notes.ReadWrite']);
      expect(entry?.workScopes).toBeUndefined();
      expect(entry?.llmTip).toMatch(/commands/);
    });
  });

  describe('generated client registration', () => {
    it('has search-onenote-pages wired to GET /me/onenote/pages with $search param', () => {
      const tool = api.endpoints.find((e) => e.alias === 'search-onenote-pages');
      expect(tool).toBeDefined();
      expect(tool?.method).toBe('get');
      expect(tool?.path).toBe('/me/onenote/pages');
      // hack.ts strips the $ prefix from OData param names; graph-tools.ts re-adds it at runtime.
      const paramNames = (tool?.parameters ?? []).map((p: { name: string }) => p.name);
      expect(paramNames).toContain('search');
      expect(paramNames).toContain('select');
      expect(paramNames).toContain('top');
    });

    it('has update-onenote-page wired to POST onenotePatchContent with commands body', () => {
      const tool = api.endpoints.find((e) => e.alias === 'update-onenote-page');
      expect(tool).toBeDefined();
      expect(tool?.method).toBe('post');
      expect(tool?.path).toBe('/me/onenote/pages/:onenotePageId/onenotePatchContent');
      const bodyParam = (tool?.parameters ?? []).find((p: { type: string }) => p.type === 'Body');
      expect(bodyParam).toBeDefined();
    });
  });

  describe('onenote preset', () => {
    it('matches both new tool names', () => {
      const pattern = TOOL_CATEGORIES.onenote.pattern;
      expect(pattern.test('search-onenote-pages')).toBe(true);
      expect(pattern.test('update-onenote-page')).toBe(true);
    });

    it('produces a --enabled-tools regex that filters to OneNote tools only', () => {
      const regex = new RegExp(getCombinedPresetPattern(['onenote']), 'i');
      expect(regex.test('search-onenote-pages')).toBe(true);
      expect(regex.test('update-onenote-page')).toBe(true);
      // Non-OneNote tools should not match
      expect(regex.test('list-mail-messages')).toBe(false);
      expect(regex.test('send-mail')).toBe(false);
    });
  });
});
