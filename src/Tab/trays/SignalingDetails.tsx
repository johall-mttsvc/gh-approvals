import { Code, Stack, Text } from "@mantine/core";

import { useAuth } from "../auth/AuthContextProvider";
import { toGraphAppFolder, useAppState } from "../state/appState";

/**
 * Which app folder and account the tray client is using, shown when it
 * reports an error, to compare against the tray's own settings.
 */
export function SignalingDetails() {
  const { account } = useAuth();
  const folder = useAppState((s) => JSON.stringify(toGraphAppFolder(s)));
  const driveId = useAppState((s) => (s.type === "drive" ? s.driveId : undefined));

  const details = {
    folder: JSON.parse(folder),
    ...(driveId !== undefined ? { driveIdLength: driveId.length } : {}),
    account: account.username,
    tenantId: account.tenantId,
  };

  return (
    <Stack gap={2} px="xs">
      <Text size="xs" c="dimmed">
        Using:
      </Text>
      <Code block fz={10} style={{ whiteSpace: "pre-wrap", wordBreak: "break-all" }}>
        {JSON.stringify(details, null, 1)}
      </Code>
    </Stack>
  );
}
