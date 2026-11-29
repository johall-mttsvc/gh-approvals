import type { app } from "@microsoft/teams-js";

import type { AppState } from "../state/appState";

/** App state keys that make up the tab's configuration, stored as hash-route search params in the tab's contentUrl. */
export const CONFIG_KEYS = ["clientId", "spHost", "siteId", "webId"] as const satisfies readonly (keyof AppState)[];

export type TabConfiguration = Pick<AppState, (typeof CONFIG_KEYS)[number]>;

export const EMPTY_CONFIG: TabConfiguration = { clientId: "", spHost: "", siteId: "", webId: "" };

export const isComplete = (config: TabConfiguration) => CONFIG_KEYS.every((key) => config[key].trim() !== "");

export function readConfig(params: URLSearchParams): Partial<TabConfiguration> {
  const config: Partial<TabConfiguration> = {};
  for (const key of CONFIG_KEYS) {
    const value = params.get(key)?.trim();
    if (value) config[key] = value;
  }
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

/** contentUrl for the tab: this page's origin + path, with the config on the root hash route. */
export function buildContentUrl(config: TabConfiguration): string {
  const params = new URLSearchParams();
  for (const key of CONFIG_KEYS) params.set(key, config[key].trim());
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
