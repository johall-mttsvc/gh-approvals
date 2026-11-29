import { create } from "zustand";
import type { CreateTrayClientOptions } from "@cmdless/gh-approvals-protocol/browser";

/** rtc-sdk GraphAppFolder (not re-exported by the protocol package, so derived from its options). */
type GraphAppFolder = Extract<CreateTrayClientOptions["provider"], { kind: "graph-app-folder" }>["folder"];

/** Where the Graph app folder the trays signal through lives. */
export type FolderType = GraphAppFolder["type"];
export const FOLDER_TYPES = ["personal", "drive", "site"] as const satisfies readonly FolderType[];
export const isFolderType = (value: unknown): value is FolderType => FOLDER_TYPES.includes(value as FolderType);

export interface AppState {
  /** Entra app registration client ID. */
  clientId: string;
  /** Which app folder: the user's OneDrive, a drive by ID, or a SharePoint site's default library. */
  type: FolderType;
  /** type "drive": the Graph drive ID. */
  driveId: string;
  /** type "site": SharePoint hostname, e.g. contoso.sharepoint.com */
  spHost: string;
  /** type "site": SharePoint site collection ID (from {siteUrl}/_api/site/id). */
  siteId: string;
  /** type "site": SharePoint web ID (from {siteUrl}/_api/web/id). */
  webId: string;
}

interface AppActions {
  setAppState: (patch: Partial<AppState>) => void;
}

type AppStore = AppState & AppActions;

const useAppStore = create<AppStore>()((set) => ({
  clientId: "",
  type: "site",
  driveId: "",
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

/** The configured app folder, as rtc-sdk's graph-app-folder provider takes it. */
export function toGraphAppFolder(s: AppState): GraphAppFolder {
  switch (s.type) {
    case "personal":
      return { type: "personal" };
    case "drive":
      return { type: "drive", driveId: s.driveId };
    case "site":
      return { type: "site", siteId: selectGraphSiteId(s) };
  }
}
