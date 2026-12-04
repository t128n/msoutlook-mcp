import { visit } from 'unist-util-visit';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const DOCS_ROOT = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  '../../../docs'
);
const BASE_PATH = '/msoutlook-mcp';

function escapeHtml(text) {
  return text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;');
}

export function remarkMermaidAndLinks() {
  return (tree, file) => {
    const filePath = file.history?.[0];

    // Starlight renders the page title as <h1> from frontmatter/loader data;
    // strip a leading # Heading from the Markdown body to avoid duplicate <h1>s.
    if (
      Array.isArray(tree.children) &&
      tree.children[0]?.type === 'heading' &&
      tree.children[0]?.depth === 1
    ) {
      tree.children.shift();
    }

    visit(tree, (node, index, parent) => {
      if (node.type === 'code' && node.lang === 'mermaid' && parent && typeof index === 'number') {
        parent.children[index] = {
          type: 'html',
          value: `<pre class="mermaid">${escapeHtml(node.value)}</pre>`,
        };
        return;
      }

      if (node.type === 'link' && typeof node.url === 'string' && filePath) {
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

        const resolved = path.resolve(path.dirname(filePath), rawPath);
        const relToDocs = path.relative(DOCS_ROOT, resolved);
        if (relToDocs.startsWith('..') || path.isAbsolute(relToDocs)) return;

        const slug = relToDocs
          .split(path.sep)
          .join('/')
          .replace(/\.md$/, '')
          .toLowerCase();

        node.url = `${BASE_PATH}/${slug}/${hash}`;
      }
    });
  };
}
