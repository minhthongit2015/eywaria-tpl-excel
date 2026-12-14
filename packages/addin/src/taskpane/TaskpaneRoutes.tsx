import { AccountPagesRoute } from '@eywaria-libs/ui-integrations/account-menu';
import { Route, Router } from '@solidjs/router';
import type { JSX } from 'solid-js';
import { ACCOUNT_ROUTE_PATH } from '../account';
import { App } from './App';
import { TaskpaneShell } from './TaskpaneShell';

/**
 * The task pane's two addresses: the shared account pages under `/account/*` (a mailed link, a
 * sign-in, the profile - the shared `AccountPagesRoute`) and everything else, which is the add-in itself - the manifest loads it from
 * `/taskpane.html`. The dev server and the host that serves the build answer `/account/*` with the
 * same document, so a mailed link opens the pages in a browser and a reload keeps them.
 */
export function TaskpaneRoutes(): JSX.Element {
  return (
    <Router root={TaskpaneShell}>
      <Route path={ACCOUNT_ROUTE_PATH} component={AccountPagesRoute} />
      <Route path="*" component={App} />
    </Router>
  );
}
