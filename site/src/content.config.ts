import { defineCollection } from 'astro:content';
import { glob } from 'astro/loaders';
import { docsSchema } from '@astrojs/starlight/schema';
import fs from 'node:fs/promises';
import path from 'node:path';

const baseLoader = glob({
  pattern: ['**/*.md', '!agents/**', '!release-notes/**', '!release.md'],
  base: '../docs',
});

async function extractTitle(filePath) {
  if (!filePath) return undefined;
  const content = await fs.readFile(filePath, 'utf-8');
  const match = content.match(/^#\s+(.+?)(?:\r?\n|$)/m);
  if (match) return match[1].trim();
  return path.basename(filePath, '.md');
}

export const collections = {
  docs: defineCollection({
    loader: {
      name: 'msoutlook-docs-loader',
      load: async (context) => {
        await baseLoader.load({
          ...context,
          parseData: async (props) => {
            const title = props.data.title ?? (await extractTitle(props.filePath));
            return context.parseData({
              ...props,
              data: {
                ...props.data,
                title,
              },
            });
          },
        });
      },
    },
    schema: docsSchema(),
  }),
};
