import { createContext, useCallback, useContext, useEffect, useMemo, useState, type ReactNode } from "react";
import {
  createNestablePublicClientApplication,
  InteractionRequiredAuthError,
  type AccountInfo,
  type IPublicClientApplication,
  type SilentRequest,
} from "@azure/msal-browser";
import { Button, Text, Title } from "@mantine/core";

import { FullScreen, FullScreenError, FullScreenLoader } from "../components/FullScreen";
import { useAppState } from "../state/appState";
import { useTeamsContext } from "../teams/TeamsContextProvider";

/** Graph delegated scopes this app needs. */
export const SCOPES = ["https://graph.microsoft.com/Files.ReadWrite.AppFolder"];

export interface AuthContextValue {
  account: AccountInfo;
  /**
   * Returns a Graph access token, silently if possible, otherwise via a
   * host-brokered popup. forceRefresh skips the cache (e.g. after a 401).
   */
  getAccessToken: (forceRefresh?: boolean) => Promise<string>;
}

const AuthContext = createContext<AuthContextValue | null>(null);

export function useAuth(): AuthContextValue {
  const value = useContext(AuthContext);
  if (!value) throw new Error("useAuth must be used inside <AuthContextProvider>");
  return value;
}

type State =
  | { status: "loading" }
  | { status: "interaction"; pca: IPublicClientApplication; signingIn: boolean; error?: unknown }
  | { status: "error"; error: unknown }
  | { status: "ready"; pca: IPublicClientApplication; account: AccountInfo };

/**
 * Nested app authentication (MSAL NAA) for the configured clientId.
 * The app registration needs an SPA redirect URI of brk-multihub://{tab origin}
 * (e.g. brk-multihub://johall-mttsvc.github.io, brk-multihub://localhost:53000).
 */
export function AuthContextProvider({ children }: { children: ReactNode }) {
  const { context } = useTeamsContext();
  const clientId = useAppState((s) => s.clientId);
  const [state, setState] = useState<State>({ status: "loading" });

  const tenantId = context.user?.tenant?.id;

  useEffect(() => {
    let cancelled = false;
    setState({ status: "loading" });

    (async () => {
      try {
        // TeamsJS is already initialized by <TeamsContextProvider>, as NAA requires.
        const pca = await createNestablePublicClientApplication({
          auth: {
            clientId,
            authority: `https://login.microsoftonline.com/${tenantId ?? "organizations"}`,
          },
        });

        const account =
          pca.getActiveAccount() ??
          pca.getAccount({
            tenantId,
            homeAccountId: context.user?.id,
            loginHint: context.user?.loginHint,
          });

        const request: SilentRequest = { scopes: SCOPES, ...(account ? { account } : {}) };

        try {
          const result = await pca.acquireTokenSilent(request);
          pca.setActiveAccount(result.account);
          if (!cancelled) setState({ status: "ready", pca, account: result.account });
        } catch (error) {
          if (!(error instanceof InteractionRequiredAuthError)) throw error;
          // Consent or sign-in needed; popups must come from a user click.
          if (!cancelled) setState({ status: "interaction", pca, signingIn: false });
        }
      } catch (error) {
        if (!cancelled) setState({ status: "error", error });
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [clientId, tenantId, context.user?.id, context.user?.loginHint]);

  const signIn = useCallback(async () => {
    if (state.status !== "interaction") return;
    const { pca } = state;
    setState({ status: "interaction", pca, signingIn: true });
    try {
      const result = await pca.acquireTokenPopup({ scopes: SCOPES, loginHint: context.user?.loginHint });
      pca.setActiveAccount(result.account);
      setState({ status: "ready", pca, account: result.account });
    } catch (error) {
      setState({ status: "interaction", pca, signingIn: false, error });
    }
  }, [state, context.user?.loginHint]);

  const value = useMemo<AuthContextValue | null>(() => {
    if (state.status !== "ready") return null;
    const { pca, account } = state;
    return {
      account,
      getAccessToken: async (forceRefresh = false) => {
        try {
          return (await pca.acquireTokenSilent({ scopes: SCOPES, account, forceRefresh })).accessToken;
        } catch (error) {
          if (!(error instanceof InteractionRequiredAuthError)) throw error;
          return (await pca.acquireTokenPopup({ scopes: SCOPES, account })).accessToken;
        }
      },
    };
  }, [state]);

  if (state.status === "loading") return <FullScreenLoader label="Signing in…" />;
  if (state.status === "error") return <FullScreenError title="Sign-in failed" error={state.error} />;
  if (state.status === "interaction") {
    const message = state.error instanceof Error ? state.error.message : state.error ? String(state.error) : undefined;
    return (
      <FullScreen>
        <Title order={3}>Sign in required</Title>
        <Text c="dimmed">GH Approvals needs your permission to access its app folder.</Text>
        {message && (
          <Text c="red" size="sm">
            {message}
          </Text>
        )}
        <Button onClick={signIn} loading={state.signingIn} disabled={state.signingIn}>
          Sign in
        </Button>
      </FullScreen>
    );
  }

  return <AuthContext.Provider value={value}>{children}</AuthContext.Provider>;
}
