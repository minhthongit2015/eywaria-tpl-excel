import type { Plugin } from 'vite';

/**
 * Answers every `/account/*` address with the task pane's document.
 *
 * The shared account pages live at `/account/*`, because those are the paths the server's mailed links
 * return to (`/account/verify-email`, `/account/reset-password`, ...). This add-in is a multi-page
 * build with no `index.html`, so without this a mailed link, or a reload on one of the pages, is a 404.
 * A host that serves the built `dist` needs the same rewrite.
 */
export function accountPagesFallbackPlugin(): Plugin {
  const rewrite = (request: { url?: string | undefined }, _response: unknown, next: () => void) => {
    if (request.url?.startsWith('/account/')) request.url = '/taskpane.html';
    next();
  };
  return {
    name: 'account-pages-fallback',
    configureServer(server) {
      server.middlewares.use(rewrite);
    },
    configurePreviewServer(server) {
      server.middlewares.use(rewrite);
    },
  };
}
