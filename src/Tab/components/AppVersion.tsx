import { Text } from "@mantine/core";

/** package.json version pinned to the bottom center of every screen. */
export function AppVersion() {
  return (
    <Text
      size="xs"
      c="dimmed"
      pos="fixed"
      bottom={4}
      left="50%"
      style={{ transform: "translateX(-50%)", pointerEvents: "none", zIndex: 1000 }}
    >
      v{__APP_VERSION__}
    </Text>
  );
}
