import { create } from "zustand";

export interface AppState {
  /** Entra app registration client ID. */
  clientId: string;
  /** SharePoint hostname, e.g. contoso.sharepoint.com */
  spHost: string;
  /** SharePoint site collection ID (from {siteUrl}/_api/site/id). */
  siteId: string;
  /** SharePoint web ID (from {siteUrl}/_api/web/id). */
  webId: string;
}

interface AppActions {
  setAppState: (patch: Partial<AppState>) => void;
}

type AppStore = AppState & AppActions;

const useAppStore = create<AppStore>()((set) => ({
  clientId: "",
  spHost: "",
  siteId: "",
  webId: "",
  setAppState: (patch) => set(patch),
}));

/**
 * Select a slice of app state. Return primitives (or wrap with `useShallow`
 * from "zustand/react/shallow") to avoid re-rendering on every store change.
 */
export function useAppState<T>(selector: (state: AppStore) => T): T {
  return useAppStore(selector);
}

/** Graph site ID: "{hostname},{siteCollectionId},{webId}" — use as /sites/{id}. */
export const selectGraphSiteId = (s: AppState) => `${s.spHost},${s.siteId},${s.webId}`;
