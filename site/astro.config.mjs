import { defineConfig } from 'astro/config';
import { satteri } from '@astrojs/markdown-satteri';
import starlight from '@astrojs/starlight';
import { pele } from 'astro-pele';
import { remarkDocsLinks } from './src/plugins/remark-docs-links.mjs';

export default defineConfig({
  site: 'https://t128n.github.io',
  base: '/msoutlook-mcp',
  markdown: {
    processor: satteri({
      mdastPlugins: [remarkDocsLinks()],
    }),
  },
  integrations: [
    starlight({
      title: 'msoutlook-mcp',
      description:
        'MCP server and CLI for Microsoft Outlook using standard user sign-in flows.',
      social: [
        {
          icon: 'github',
          label: 'GitHub',
          href: 'https://github.com/t128n/msoutlook-mcp',
        },
      ],
      customCss: ['astro-pele/theme.css'],
      sidebar: [
        {
          label: 'Getting Started',
          items: [
            { label: 'Learn', slug: 'learn' },
            { label: 'Quick Start: MCP Server', slug: 'quick-start-mcp' },
            { label: 'Quick Start: CLI', slug: 'quick-start-cli' },
          ],
        },
        {
          label: 'Guides',
          items: [
            { label: 'Configure Guardrails', slug: 'guides/configure-guardrails' },
            { label: 'Enable MCP Events', slug: 'guides/enable-mcp-events' },
            { label: 'Paginate Mail', slug: 'guides/paginate-mail' },
          ],
        },
        {
          label: 'Reference',
          items: [
            { label: 'Tools', slug: 'reference/tools' },
            { label: 'Configuration & Events', slug: 'reference/configuration' },
            { label: 'Errors', slug: 'reference/errors' },
            { label: 'APIs & Architecture', slug: 'reference/apis' },
          ],
        },
      ],
    }),
    pele(),
  ],
});
