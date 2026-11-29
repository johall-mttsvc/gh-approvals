import type { app } from "@microsoft/teams-js";

import { isFolderType, type AppState, type FolderType } from "../state/appState";

/** App state keys that make up the tab's configuration, stored as hash-route search params in the tab's contentUrl. */
export const CONFIG_KEYS = ["clientId", "type", "driveId", "spHost", "siteId", "webId"] as const satisfies readonly (keyof AppState)[];

export type TabConfiguration = Pick<AppState, (typeof CONFIG_KEYS)[number]>;

export const EMPTY_CONFIG: TabConfiguration = { clientId: "", type: "site", driveId: "", spHost: "", siteId: "", webId: "" };

/** The keys each folder type needs besides clientId and type. */
export const KEYS_FOR_TYPE: Record<FolderType, readonly (keyof TabConfiguration)[]> = {
  personal: [],
  drive: ["driveId"],
  site: ["spHost", "siteId", "webId"],
};

const keysFor = (type: FolderType) => ["clientId", ...KEYS_FOR_TYPE[type]] as const;

export const isComplete = (config: TabConfiguration) => keysFor(config.type).every((key) => config[key].trim() !== "");

export function readConfig(params: URLSearchParams): Partial<TabConfiguration> {
  const config: Partial<TabConfiguration> = {};
  for (const key of CONFIG_KEYS) {
    const value = params.get(key)?.trim();
    if (!value) continue;
    if (key === "type") {
      if (isFolderType(value)) config.type = value;
    } else {
      config[key] = value;
    }
  }
  // Tabs saved before "type" existed were always site-based.
  if (!config.type && config.spHost) config.type = "site";
  return config;
}

/** Reads config from a full URL whose hash route carries it, e.g. https://host/app/#/?clientId=... */
export function readConfigFromHashUrl(url: string): Partial<TabConfiguration> {
  try {
    const hash = new URL(url).hash; // "#/?clientId=..."
    const query = hash.includes("?") ? hash.slice(hash.indexOf("?")) : "";
    return readConfig(new URLSearchParams(query));
  } catch {
    return {};
  }
}

/** contentUrl for the tab: this page's origin + path, with only the keys its type uses on the root hash route. */
export function buildContentUrl(config: TabConfiguration): string {
  const params = new URLSearchParams();
  params.set("type", config.type);
  for (const key of keysFor(config.type)) params.set(key, config[key].trim());
  return `${window.location.origin}${window.location.pathname}#/?${params}`;
}

/** SharePoint hostname of the team's site, from the Teams context. */
export function detectSpHost(context: app.Context): string {
  const site = context.sharePointSite;
  if (site?.teamSiteDomain) return site.teamSiteDomain;
  try {
    return site?.teamSiteUrl ? new URL(site.teamSiteUrl).hostname : "";
  } catch {
    return "";
  }
}
