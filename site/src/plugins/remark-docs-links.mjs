import path from 'node:path';
import { fileURLToPath } from 'node:url';

const DOCS_ROOT = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  '../../../docs'
);
const BASE_PATH = '/msoutlook-mcp';

/**
 * Sätteri mdast plugin for docs/ Markdown files:
 * - Strips a leading `# Heading` so Starlight doesn't render duplicate `<h1>`s.
 * - Rewrites relative `.md` links to Starlight base-prefixed routes.
 */
export function remarkDocsLinks() {
  return {
    name: 'docs-links',
    before(root, ctx) {
      if (
        Array.isArray(root.children) &&
        root.children[0]?.type === 'heading' &&
        root.children[0]?.depth === 1
      ) {
        ctx.removeChildAt(root, 0);
      }
    },
    link(node, ctx) {
      if (!ctx.fileURL || typeof node.url !== 'string') return;
      const url = node.url;
      if (
        url.startsWith('http://') ||
        url.startsWith('https://') ||
        url.startsWith('#') ||
        url.startsWith('/')
      ) {
        return;
      }

      const hashIdx = url.indexOf('#');
      const rawPath = hashIdx === -1 ? url : url.slice(0, hashIdx);
      const hash = hashIdx === -1 ? '' : url.slice(hashIdx);

      if (!rawPath.endsWith('.md')) return;

      const filePath = fileURLToPath(ctx.fileURL);
      const resolved = path.resolve(path.dirname(filePath), rawPath);
      const relToDocs = path.relative(DOCS_ROOT, resolved);
      if (relToDocs.startsWith('..') || path.isAbsolute(relToDocs)) return;

      const slug = relToDocs
        .split(path.sep)
        .join('/')
        .replace(/\.md$/, '')
        .toLowerCase();

      ctx.setProperty(node, 'url', `${BASE_PATH}/${slug}/${hash}`);
    },
  };
}
