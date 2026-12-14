import { defineConfig } from 'vite';
import solidPlugin from 'vite-plugin-solid';
import mkcert from 'vite-plugin-mkcert';
import { resolve } from 'path';
import { eywariaLibrarySourceAliases } from '@eywaria-libs/eywarian-vite';
import { getUiLibraryAliases } from '@eywaria-libs/ui-library/aliases';
import { getUiPrebuiltAliases } from '@eywaria-libs/ui-prebuilt/aliases';
import { accountPagesFallbackPlugin } from './accountPagesFallbackPlugin';

export default defineConfig({
  plugins: [solidPlugin(), mkcert(), accountPagesFallbackPlugin()],
  resolve: {
    // One copy of the reactive runtime and of the router: two instances share no reactive graph or route context.
    dedupe: ['solid-js', '@solidjs/router'],
    // The workspace libraries are bundled from their source, by package name: a production build otherwise takes the
    // `import` branch of each `exports` map and reads a `dist/` that is not built (the same aliases as the SPA template).
    // Plain `{ find, replacement }` entries: they type-check against whichever copy of Vite resolves this config.
    alias: [
      ...eywariaLibrarySourceAliases(undefined, import.meta.url),
      ...Object.entries({ ...getUiLibraryAliases(), ...getUiPrebuiltAliases() }).map(
        ([find, replacement]) => ({
          find,
          replacement,
        }),
      ),
    ].map(({ find, replacement }) => ({ find, replacement })),
  },
  server: {
    // HTTPS comes from `vite-plugin-mkcert`, which supplies the certificate and
    // turns it on. Vite 8 types `https` as the Node TLS options object, so the
    // old `https: true` no longer type-checks and is not needed either.
    // 4270, from this template's reserved block (`ports.json` at the
    // container root). It is repeated in nine absolute URLs in
    // `manifest.xml`; Office loads the taskpane from those, so all ten move
    // together or the pane comes up blank with no error.
    // `DEVHUB_LISTEN_PORT` is the spare port `devhub up --port` assigned; read here directly (not through
    // eywarian-vite's `resolveDevServerPort`) so the pane's one fixed port stays plain. Office still loads
    // the taskpane from `manifest.xml`, so a moved server is for checking the bundle only.
    port: Number(process.env.DEVHUB_LISTEN_PORT || 4270),
    strictPort: true,
    headers: {
      'Access-Control-Allow-Origin': '*',
    },
  },
  build: {
    rollupOptions: {
      input: {
        taskpane: resolve(__dirname, 'taskpane.html'),
        functions: resolve(__dirname, 'functions.html'),
        commands: resolve(__dirname, 'commands.html'),
      },
      output: {
        entryFileNames: '[name].js',
        chunkFileNames: 'chunks/[name]-[hash].js',
        assetFileNames: 'assets/[name]-[hash][extname]',
      },
    },
    outDir: 'dist',
    emptyOutDir: true,
  },
});
