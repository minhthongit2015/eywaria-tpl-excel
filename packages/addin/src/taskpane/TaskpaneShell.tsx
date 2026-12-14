import { Box } from '@eywaria-libs/ui-library';
import type { JSX } from 'solid-js';
import { AccountEntry } from '../account';

/**
 * What surrounds every page of the task pane: the account entry (the account menu, or a Sign in link
 * for a visitor with no account) above whichever page the address names. It is the router's root, so
 * the entry is created inside the router and the accounts provider.
 */
export function TaskpaneShell(props: { readonly children?: JSX.Element }): JSX.Element {
  return (
    <>
      <Box sx={{ display: 'flex', justifyContent: 'flex-end', px: 2, pt: 1 }}>
        <AccountEntry />
      </Box>
      {props.children}
    </>
  );
}
