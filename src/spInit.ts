import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { WebPartContext } from "@microsoft/sp-webpart-base";

let _sp: SPFI | null = null;

// ✅ Initialise le contexte PnPJS
export const initSP = (context: WebPartContext): SPFI => {
  if (!_sp) {
    _sp = spfi().using(SPFx(context));
  }
  return _sp;
};

// ✅ Récupère l'objet SPFI déjà initialisé
export const getSP = (): SPFI => {
  if (!_sp) {
    throw new Error("PnPJS SP not initialized. Call initSP(context) first.");
  }
  return _sp;
};
