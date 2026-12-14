# Excel Add-in Template

An Excel add-in with a **Task Pane** (SolidJS + `@eywaria-libs/ui-library`) and **Custom Functions**
(streaming, volatile, batching) sharing state via **Shared Runtime**, scaffolded as a five-package
Eywarian workspace.

> ⚠️ **Unverified: the manifest URLs have never been checked against a running build**
>
> Office Add-ins require `manifest.xml` to name **exact** dev-server and build output URLs
> (`https://localhost:4270/taskpane.html`). `manifest.xml`, `vite.config.ts`, the three HTML shells,
> and `public/assets/` all sit in `packages/addin/`, so Vite's project root, `publicDir`, and
> `build.outDir` line up with what the manifest asks for — on paper. No `pnpm dev`, `pnpm build`, or
> `office-addin-manifest validate` has been run against it.
>
> Run `pnpm install && pnpm dev`, confirm the task pane loads, then `pnpm build && pnpm validate`
> before shipping. This is the highest-risk part of the template.

## Tech Stack

| Layer | Technology |
| --- | --- |
| Language | TypeScript (strict) |
| Framework | SolidJS |
| UI | `@eywaria-libs/ui-library` + `@eywaria-libs/ui-prebuilt` |
| Build | Vite 8+ (`vite-plugin-solid` + `vite-plugin-mkcert`) |
| Runtime | Shared Runtime (task pane + functions share JS context) |
| API Target | ExcelApi 1.17+ |
| Testing | Vitest |
| Manifest | XML (production-stable) |
| Package Manager | pnpm (workspace monorepo) |

## Package Layout

Five packages, per the Standard Eywarian contract: one entry package for the deployable surface,
`core` for renderer-independent behaviour, `eywarian` for the Eywaria contract, `client` for the
connection, and `test` for every test file in the workspace.

| Package | Owns |
| --- | --- |
| `addin` | The Office surface: manifest, HTML shells, Vite build, task pane, custom functions, ribbon commands |
| `core` | Shared-runtime state, the API client, Excel helpers, and the single `excelAddinCoreAPI` instance |
| `eywarian` | `defineEywarian`, the materialized API the Eywaria server reaches, and this app’s handle on the ecosystem (agents, brains, tools, peers) |
| `client` | Eywaria transport, connection lifecycle, and definition registration |
| `test` | Every test in the workspace; no production package ships its own |

### The state is not in the task pane

Office's Shared Runtime is what lets the task pane and the custom functions see one JavaScript
context. `core` is what makes that a contract rather than a shared mutable object:
`excelAddinCoreAPI` is the single instance all three callers go through — the task pane, the custom
functions, and the Eywaria server.

**The API key never leaves this runtime.** `getRuntimeSnapshot()` reports `isConfigured`, not the
key: a snapshot crosses a process boundary, and a credential that travels to satisfy a status read
is a credential leak.

### Generic UI has exactly one owner

Every control comes from `@eywaria-libs/ui-library`, and the theme boundary is `AppProvider` from
`@eywaria-libs/ui-prebuilt/infrastructure`. There is no local UI package: a barrel that only
re-exported the library's own primitives added an import hop and a second place to keep in sync,
and it is precisely the forwarding wrapper the package-boundary contract rules out.

## Getting Started

```bash
pnpm install
pnpm dev           # Dev server over HTTPS via mkcert — delegates to packages/addin
pnpm start         # Sideload in Excel (separate terminal)
pnpm test          # @eywaria-tpl-excel/test — the only package with test files
pnpm typecheck     # Type-check every package
pnpm lint          # ESLint over the whole workspace root
pnpm format:check  # Prettier --check (non-mutating)
pnpm build         # Production build — packages/addin is the only package that emits
pnpm validate      # office-addin-manifest validate
```

Linting and formatting are owned once at the root — `eslint .` and `prettier` run over the whole
workspace from `eslint.config.mjs` / `.prettierrc`, so no package carries its own copy of either
config or its devDependencies. Only `build`, `typecheck`, and `test` fan out per package.

| Root script | Delegates to |
| --- | --- |
| `dev` / `start` / `validate` | `@eywaria-tpl-excel/addin` |
| `test` | `@eywaria-tpl-excel/test` |
| `build` / `typecheck` | every `@eywaria-tpl-excel/*` package |
| `lint` / `lint:fix` / `format` | the workspace root, in one pass |

## Custom Functions Available

| Function | Type | Description |
| --- | --- | --- |
| `=TEMPLATE.ADD(a, b)` | Regular | Adds two numbers |
| `=TEMPLATE.MULTIPLY(a, b)` | Regular | Multiplies two numbers |
| `=TEMPLATE.GREET(name)` | Regular | Returns greeting message |
| `=TEMPLATE.TIMESTAMP()` | Volatile | Current Unix timestamp |
| `=TEMPLATE.CLOCK()` | Streaming | Live clock (updates every second) |
| `=TEMPLATE.CACHED_LOOKUP(key)` | Async | Cached lookup (shares cache with task pane) |

## Ribbon Commands

The **Add-in Commands** ribbon group (Home tab) has two buttons:

| Button | Action |
| --- | --- |
| Show Task Pane | `ShowTaskpane` — opens the task pane (`packages/addin/src/taskpane`) |
| Insert Timestamp | `ExecuteFunction` → `insertTimestamp` in `packages/addin/src/commands/commands.ts`, writes the current date/time into the active cell |

## Shared Runtime

This template uses **Shared Runtime** — the task pane and custom functions execute in the same
JavaScript context:

- **Task pane** sets configuration through `excelAddinCoreAPI.configure({ apiBaseUrl, apiKey })`
- **Custom functions** read that configuration to make API calls
- **Cache** is shared — the task pane can pre-warm it, the functions read it

Go through `excelAddinCoreAPI` rather than mutating `appState` directly: the API is what the
Eywaria server calls too, and a caller that writes around it puts the server and the task pane on
two different views of the same runtime.

## Adding Custom Functions

1. Add function to `packages/addin/src/functions/functions.ts`
2. Add `@customfunction` JSDoc tag with name and parameter descriptions
3. Rebuild — metadata is auto-generated from JSDoc

```typescript
/**
 * Your function description.
 * @customfunction MY_FUNCTION
 * @param {number} input Description
 * @returns {number} Description
 */
export function myFunction(input: number): number {
  return input * 2;
}
```

## Deployment

1. Update `packages/addin/manifest.xml`: change localhost URLs to production HTTPS URLs
2. Update add-in ID (generate new GUID)
3. Build: `pnpm build`
4. Deploy `packages/addin/dist/` to HTTPS web server
5. Submit manifest to admin portal or marketplace

## References

- [Office Add-ins Documentation](https://learn.microsoft.com/en-us/office/dev/add-ins/)
- [Excel JavaScript API](https://learn.microsoft.com/en-us/javascript/api/excel/)
- [Custom Functions](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/custom-functions-overview)
- [Shared Runtime](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/configure-your-add-in-to-use-a-shared-runtime)
- [SolidJS](https://www.solidjs.com/)
- [Vite](https://vitejs.dev/)

## Accounts

Several accounts can be signed in at once, through the one shared implementation: the sign-in,
register, forgot and reset password, verify email, confirm email change, profile and provider-return
pages are the account kit's (`@eywaria-libs/ui-integrations`), never a flow of this template's own.
The wiring is `packages/addin/src/account/` and `src/taskpane/`:

| Where | What it does |
| --- | --- |
| `taskpane/index.tsx` | Mounts `AccountsRoot` (the shared `MultiAccountApp` with `sessionRequired={false}`, storage namespace = the client id) around the pane |
| `taskpane/TaskpaneRoutes.tsx` | Routes `/account/*` to the shared `AccountPagesRoute` and everything else to the add-in |
| `taskpane/TaskpaneShell.tsx` | `AccountEntry` above every page: the account menu (Profile, Sign out, Add account) or a Sign in link |
| `accountPagesFallbackPlugin.ts` | Answers `/account/*` with `taskpane.html`, so a mailed link and a reload land on the pages |

The task pane is served from `https://localhost:4270`, an origin `eywaria.registration.json` lists, so the
mailed links (verify email, reset password) return to it in a browser. A host that serves the built
`dist` needs the same `/account/*` to `taskpane.html` rewrite. The pane stays fully usable with no account
and no server: the entry is a link, never a gate (`account-access.json` records this as `optional`).

### Staying signed in (session resumption)

This shell's webview is cross-site to the server, so the `SameSite=Strict` session cookie is neither stored nor sent and a session is lost on reload or relaunch. The account kit can keep it with a rotating, device- and app-bound credential (`sessionResumption` prop of `AccountsRoot` / `MultiAccountApp`; design and security analysis: eywaria `technical-docs/architecture/session-resumption-for-native-shells.md`). What this shell must supply:

- A `SessionResumptionStore` (`@eywaria/eywaria-client-core`: `get`, `set`, `remove`, async) over the best store the host offers, which today is `localStorage` of the task pane origin (a fallback only).
- There is no OS-protected store. Do not use roaming settings or document properties: they carry the secret to other machines and into shared files. Consider leaving resumption off for an add-in and signing in again.
- The app's registration (`eywaria.registration.json`) must list the exact origin the webview runs from; the server issues a credential only to an origin the app registered, never to a server-own or same-site origin.
- The `Office.js` host may clear the task pane's storage; a missing credential is an ordinary signed-out start.
- Nothing to supply for the sign-out: signing out of an account removes only that account's credential, and the server ends its family.

## Registering with Eywaria

An Eywaria server admits only programs someone registered, and this one is an **app** eywarian: an
application people use. It holds no key — a bundle is not a place a secret can live — and reaches
the system only through a person who signs in to it, never further than that person. Its eywarian
id is the id its definition declares (`eywarian:<id>`), and it is the `clientId` its sign-in names.

It is declared in `eywaria.registration.json` at this project's root, with the origins its dev
server is reached at — set `eywarianId` to its definition's id and the origins to its ports when you
rename it. A native app (Capacitor, Tauri) lists its webview's origins; one with no browser origin
lists none.

- **Locally**, the development Eywaria server applies every manifest of the container on start;
  after a database reset or a new manifest, run
  `devhub run @eywaria/registry-cli eywaria-registry -- apply`.
- **Anywhere else**, run `eywaria-registry apply --endpoint <wss url>` signed in with your own key, or
  register it on the console's Eywarians page.

A sign-in from an origin it does not list is refused `EYWARIAN_ORIGIN_REFUSED`.

**Who can register: `"users": "owner-reach"`.** The manifest entry admits only the accounts its owner can reach: a person who registers on their own is refused at sign-in, and the sign-in and register pages ask the server whether registration is open for this app's `clientId`, so they show no Register link and the register form says it is closed. That is the right start for an app still being built, and nobody can sign up to it by accident. To let anyone create an account, set `"users": "any"` on the entry and run the `apply` above; the Register link, the form and the social "create account" buttons then appear with no change to the code.

**Staying signed in (session resumption): off.** An Office add-in's task pane is cross-site to the Eywaria server, which neither stores nor sends the `SameSite=Strict` session cookie there, so a reload of the pane signs the person out and the sign-in starts again. Resumption would keep a rotating credential in the pane, and an Office add-in has no secure place for one: the roaming settings sync the secret to the person's other machines, and no OS credential store is reachable from the task pane, so `localStorage` of the pane's origin is all there is - script-readable, no better than the cookie it would replace. So it is off by default (`account-access.json`: `resumption: "off"`, with that reason). A deployment that accepts it passes `sessionResumption={{ store: new WebStorageSessionResumptionStoreImpl() }}` to the mount in `account/AccountsRoot.tsx`, registers its https origin in `origins`, and changes the record to `web-storage`. The model and the per-shell table: `eywaria/technical-docs/architecture/session-resumption-for-native-shells.md`.

## Users, permissions and data from Eywaria

Eywaria is its user system; it writes none of it. Every call is decided as the signed-in person AND
this app's layer, and the server refuses whatever they do not hold — so hiding a control the person
lacks (in a SolidJS app, `useCaller()` and `useEywarianAccess(id)` from
`@eywaria/eywaria-client-solidjs`) is a convenience, not the protection. Its tables come from its store:
`(await eywaria.store()).table(name, spec)` is the signed-in person's own; data every user shares
is in the app's, `eywaria.store({ for: 'app' })`. People see their access on every eywarian at the Eywaria console's
`/account/access`. The guide, with worked examples:
`eywaria/technical-docs/best-practices/eywarian-authoring.md` in the Pandora container.
