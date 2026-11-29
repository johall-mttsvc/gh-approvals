import type { app } from "@microsoft/teams-js";

import type { AppState } from "../state/appState";

/** App state keys that make up the tab's configuration, persisted as search params in the tab's contentUrl. */
export const CONFIG_KEYS = ["clientId", "spHost", "siteId", "webId"] as const satisfies readonly (keyof AppState)[];

export type TabConfiguration = Pick<AppState, (typeof CONFIG_KEYS)[number]>;

export const isComplete = (config: TabConfiguration) => CONFIG_KEYS.every((key) => config[key].trim() !== "");

export function readConfigFromUrl(search = window.location.search): Partial<TabConfiguration> {
  const params = new URLSearchParams(search);
  const config: Partial<TabConfiguration> = {};
  for (const key of CONFIG_KEYS) {
    const value = params.get(key)?.trim();
    if (value) config[key] = value;
  }
  return config;
}

export function buildConfiguredUrl(config: TabConfiguration, href = window.location.href): string {
  const url = new URL(href);
  for (const key of CONFIG_KEYS) url.searchParams.set(key, config[key].trim());
  return url.toString();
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

