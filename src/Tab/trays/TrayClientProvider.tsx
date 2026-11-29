import { createContext, useContext, useEffect, useState, type ReactNode } from "react";
import { createTrayClient, type Tray, type TrayClient } from "@cmdless/gh-approvals-protocol/browser";

import { useAuth } from "../auth/AuthContextProvider";
import { FullScreenError } from "../components/FullScreen";
import { toGraphAppFolder, useAppState } from "../state/appState";
import { useTeamsContext } from "../teams/TeamsContextProvider";

export interface TrayClientContextValue {
  client: TrayClient;
  /** Trays online now, sorted by user. */
  trays: Tray[];
  /** Something the client is waiting out (e.g. Graph errors); undefined once caught up. */
  error?: string;
  /** Who's asking, as the trays are told (the user's UPN). */
  user: string;
}

const TrayClientContext = createContext<TrayClientContextValue | null>(null);

export function useTrayClient(): TrayClientContextValue {
  const value = useContext(TrayClientContext);
  if (!value) throw new Error("useTrayClient must be used inside <TrayClientProvider>");
  return value;
}

/**
 * Watches the gh-approvals trays signaling through the configured Graph app
 * folder (personal, drive or site - same Entra app and folder as the trays),
 * without advertising itself.
 */
export function TrayClientProvider({ children }: { children: ReactNode }) {
  const { context } = useTeamsContext();
  const { getAccessToken } = useAuth();
  const clientId = useAppState((s) => s.clientId);
  // JSON so the effect only restarts when the folder actually changes
  const folderKey = useAppState((s) => JSON.stringify(toGraphAppFolder(s)));

  const user = context.user?.userPrincipalName ?? "";
  const tenantId = context.user?.tenant?.id ?? "";

  const [client, setClient] = useState<TrayClient>();
  const [trays, setTrays] = useState<Tray[]>([]);
  const [error, setError] = useState<string>();
  const [stopped, setStopped] = useState<string>();

  useEffect(() => {
    if (!user || !tenantId) return;

    const trayClient = createTrayClient({
      user,
      provider: { kind: "graph-app-folder", tenantId, clientId, folder: JSON.parse(folderKey) },
      getToken: (retry) => getAccessToken(retry),
      onError: setError,
      onStopped: setStopped,
    });
    setClient(trayClient);
    setTrays(trayClient.trays());
    setStopped(undefined);
    const unsubscribe = trayClient.onTrays(setTrays);

    return () => {
      unsubscribe();
      void trayClient.stop();
      setClient(undefined);
      setTrays([]);
    };
  }, [user, tenantId, clientId, folderKey, getAccessToken]);

  if (!user || !tenantId) {
    return <FullScreenError title="Missing Teams user" error="Teams didn't provide your user principal name or tenant." />;
  }
  if (stopped) return <FullScreenError title="Stopped looking for devices" error={stopped} />;
  if (!client) return null;

  return <TrayClientContext.Provider value={{ client, trays, error, user }}>{children}</TrayClientContext.Provider>;
}
