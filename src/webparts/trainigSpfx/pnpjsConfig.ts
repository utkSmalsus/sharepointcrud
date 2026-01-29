/**
 * PnP/JS v2 configuration for SPFx.
 * Initializes @pnp/sp with the web part context via sp.setup().
 */
import { sp, type SPRest } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import type { WebPartContext } from '@microsoft/sp-webpart-base';

let _initialized = false;

export function getSP(context: WebPartContext): SPRest {
  if (!_initialized) {
    sp.setup(context as unknown as { pageContext: { web: { absoluteUrl: string } } });
    _initialized = true;
  }
  return sp;
}
