import { SPFI, spfi, SPFx } from '@pnp/sp';
import { IWeb, Web } from '@pnp/sp/webs';
import "@pnp/sp/sites";
let sp: any = undefined;

export function setupPnP(context: any) {
  // initialize a configured sp instance for SPFx
  sp = spfi().using(SPFx(context));
}

export function getSp(): SPFI {
  if (!sp) {
    throw new Error('PnPjs not initialized. Call setupPnP(context) in your webpart onInit.');
  }
  return sp;
}

export function getWeb(webAbsoluteUrl?: string): IWeb {
  const spInstance = getSp();
  return webAbsoluteUrl ? Web([spInstance.web, webAbsoluteUrl]) : spInstance.web;
}
