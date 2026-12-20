import { WebPartContext } from "@microsoft/sp-webpart-base";
import { spfi, SPFI, SPFx } from "@pnp/sp";
import { LogLevel, PnPLogging } from "@pnp/logging";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/batching";

let _sp: SPFI | null = null;
let _spContext: WebPartContext | null = null;

/** Shared PnPjs instance. It is rebuilt whenever a different live web part context is passed in. */
export const getSP = (context?: WebPartContext): SPFI => {
  const hasValidContext = !!(context as any)?.pageContext?.web;
  const cachedIsDead = !!_sp && !(_spContext as any)?.pageContext?.web;
  if (hasValidContext && (_sp === null || context !== _spContext || cachedIsDead)) {
    _sp = spfi().using(SPFx(context as WebPartContext)).using(PnPLogging(LogLevel.Warning));
    _spContext = context as WebPartContext;
  }
  return _sp as SPFI;
};
