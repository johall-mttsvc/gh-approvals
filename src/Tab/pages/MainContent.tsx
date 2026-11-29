import { Box, Center, Group, Loader, NavLink, ScrollArea, Stack, Text, Title } from "@mantine/core";

import { ApprovalForm } from "../trays/ApprovalForm";
import { SignalingDetails } from "../trays/SignalingDetails";
import { useTrayClient } from "../trays/TrayClientProvider";
import { useTrayConnection } from "../trays/useTrayConnection";

const SIDEBAR_WIDTH = 240;

export function MainContent() {
  const { trays, error: clientError } = useTrayClient();
  const { state, connect } = useTrayConnection();

  const activeId = state.status === "idle" ? undefined : state.deviceId;

  return (
    <Group h="100dvh" gap={0} align="stretch" wrap="nowrap">
      <Box
        w={SIDEBAR_WIDTH}
        miw={SIDEBAR_WIDTH}
        style={{ borderRight: "1px solid var(--mantine-color-default-border)" }}
      >
        <ScrollArea h="100%">
          <Stack gap={4} p="sm">
            <Title order={5} px="xs" py={4}>
              Devices
            </Title>
            {trays.length === 0 && (
              <Text size="sm" c="dimmed" px="xs">
                No devices online.
              </Text>
            )}
            {trays.map((tray) => {
              const isActive = tray.deviceId === activeId;
              return (
                <NavLink
                  key={tray.deviceId}
                  label={tray.user}
                  description={isActive && state.status === "failed" ? "Couldn't connect" : undefined}
                  active={isActive && state.status === "connected"}
                  color={isActive && state.status === "failed" ? "red" : undefined}
                  rightSection={isActive && state.status === "connecting" ? <Loader size="xs" /> : undefined}
                  onClick={() => connect(tray.deviceId)}
                  style={{ borderRadius: "var(--mantine-radius-sm)" }}
                />
              );
            })}
            {clientError && (
              <>
                <Text size="xs" c="red" px="xs">
                  {clientError}
                </Text>
                <SignalingDetails />
              </>
            )}
          </Stack>
        </ScrollArea>
      </Box>

      <Box flex={1} p="lg" miw={0}>
        {state.status === "connected" ? (
          // key resets the form when switching devices
          <ApprovalForm key={state.deviceId} connection={state.connection} />
        ) : (
          <Center h="100%">
            <Text c="dimmed" size="sm">
              {state.status === "connecting"
                ? "Connecting…"
                : state.status === "failed"
                  ? `Couldn't connect: ${state.error}`
                  : trays.length > 0
                    ? "Select a device."
                    : "Waiting for a device to come online."}
            </Text>
          </Center>
        )}
      </Box>
    </Group>
  );
}
