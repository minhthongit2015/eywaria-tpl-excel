import { render } from 'solid-js/web';
import { AppProvider } from '@eywaria-libs/ui-prebuilt/infrastructure';
import { excelAddinCoreAPI } from '@eywaria-tpl-excel/core';
import { AccountsRoot } from '../account';
import { TaskpaneRoutes } from './TaskpaneRoutes';

Office.onReady((info) => {
  excelAddinCoreAPI.setHost(String(info.host));
  excelAddinCoreAPI.setRuntime('taskpane');

  const container = document.getElementById('root');
  if (!container) throw new Error('Root element not found');

  /**
   * The accounts provider is the one place a client is opened: it keeps one per signed-in account of
   * this webview and registers this add-in's definition into each, which is what makes the add-in
   * addressable by the server. It is deliberately not awaited before the first paint: an analyst who
   * cannot reach the server should still get the task pane, and the account entry is a link, never a
   * gate.
   */
  render(
    () => (
      <AppProvider colorMode="system">
        <AccountsRoot>
          <TaskpaneRoutes />
        </AccountsRoot>
      </AppProvider>
    ),
    container,
  );
});
