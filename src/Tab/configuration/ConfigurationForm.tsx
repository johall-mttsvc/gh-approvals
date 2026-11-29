import { useEffect, useRef, useState, type ReactNode } from "react";
import { pages } from "@microsoft/teams-js";
import { Alert, Button, Group, Select, Stack, Text, TextInput, Title } from "@mantine/core";

import { FullScreen } from "../components/FullScreen";
import { isFolderType, type FolderType } from "../state/appState";
import { useTeamsContext } from "../teams/TeamsContextProvider";
import { buildContentUrl, type TabConfiguration } from "./params";

const TAB_ENTITY_ID = "gh-approvals";
const TAB_NAME = "GH Approvals";

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
// what rtc-sdk accepts as a Graph id
const GRAPH_ID_RE = /^[\w.,!~-]+$/;
const GUID_PLACEHOLDER = "00000000-0000-0000-0000-000000000000";

const FOLDER_TYPE_OPTIONS: { value: FolderType; label: string }[] = [
  { value: "personal", label: "Personal (each user's own OneDrive)" },
  { value: "drive", label: "Drive (by drive ID)" },
  { value: "site", label: "Site (a SharePoint site's default library)" },
];

type FormValues = Omit<TabConfiguration, "spHost"> & { spSite: string };
type FormErrors = Partial<Record<keyof FormValues, string>>;

/** "https://contoso.sharepoint.com/sites/Team/?x#y" -> URL with no query/hash/trailing slash, or null. */
function parseSiteUrl(value: string): URL | null {
  const trimmed = value.trim();
  if (!trimmed) return null;
  try {
    const url = new URL(trimmed.includes("://") ? trimmed : `https://${trimmed}`);
    if (url.protocol !== "https:" || !url.hostname.includes(".")) return null;
    url.search = "";
    url.hash = "";
    url.pathname = url.pathname.replace(/\/+$/, "");
    return url;
  } catch {
    return null;
  }
}

const siteBase = (url: URL) => `${url.origin}${url.pathname}`;

/** Validates clientId plus only the fields the chosen folder type uses. */
function validate(values: FormValues): FormErrors {
  const errors: FormErrors = {};
  if (!GUID_RE.test(values.clientId.trim())) errors.clientId = "Enter a valid client ID (GUID)";
  if (values.type === "drive" && !GRAPH_ID_RE.test(values.driveId.trim())) errors.driveId = "Enter a Graph drive ID";
  if (values.type === "site") {
    if (!parseSiteUrl(values.spSite)) errors.spSite = "Enter a SharePoint site URL, e.g. https://contoso.sharepoint.com/sites/Team";
    if (!GUID_RE.test(values.siteId.trim())) errors.siteId = "Enter a valid site ID (GUID)";
    if (!GUID_RE.test(values.webId.trim())) errors.webId = "Enter a valid web ID (GUID)";
  }
  return errors;
}

function toConfig(values: FormValues): TabConfiguration | null {
  const site = parseSiteUrl(values.spSite);
  if (Object.keys(validate(values)).length > 0) return null;
  return {
    clientId: values.clientId,
    type: values.type,
    driveId: values.driveId,
    spHost: site?.hostname ?? "",
    siteId: values.siteId,
    webId: values.webId,
  };
}

/** Puts a button to the right of a Mantine input while keeping label/error placement. */
const withButton = (button: ReactNode) => (input: ReactNode) => (
  <Group gap="xs" wrap="nowrap" align="flex-start">
    <div style={{ flex: 1 }}>{input}</div>
    {button}
  </Group>
);

/**
 * Body of the Teams tab settings dialog. Teams' own Save button is enabled
 * via setValidityState and triggers the save handler, which writes the
 * config into the tab's contentUrl.
 */
export function ConfigurationForm({ initial }: { initial: TabConfiguration }) {
  const { context } = useTeamsContext();
  const teamSiteUrl = context.sharePointSite?.teamSiteUrl ?? "";

  const [values, setValues] = useState<FormValues>(() => ({
    clientId: initial.clientId,
    type: initial.type,
    driveId: initial.driveId,
    spSite: teamSiteUrl || (initial.spHost ? `https://${initial.spHost}` : ""),
    siteId: initial.siteId,
    webId: initial.webId,
  }));
  const [touched, setTouched] = useState<Partial<Record<keyof FormValues, boolean>>>({});
  const [saving, setSaving] = useState(false);
  const [saveError, setSaveError] = useState<string>();

  const allErrors = validate(values);
  const isValid = Object.keys(allErrors).length === 0;
  const showError = (key: keyof FormValues) => (touched[key] || values[key] ? allErrors[key] : undefined);
  const site = parseSiteUrl(values.spSite);
  const spHost = site?.hostname ?? "";

  // The save handler is registered once; read the latest values through a ref.
  const valuesRef = useRef(values);
  valuesRef.current = values;

  useEffect(() => {
    pages.config.setValidityState(isValid);
  }, [isValid]);

  useEffect(() => {
    pages.config.registerOnSaveHandler((saveEvent) => {
      const config = toConfig(valuesRef.current);
      if (!config) {
        saveEvent.notifyFailure("Fix the highlighted settings first.");
        return;
      }

      const contentUrl = buildContentUrl(config);
      setSaving(true);
      setSaveError(undefined);
      pages.config
        .setConfig({ entityId: TAB_ENTITY_ID, suggestedDisplayName: TAB_NAME, contentUrl, websiteUrl: contentUrl })
        .then(() => saveEvent.notifySuccess())
        .catch((err) => {
          const message = err instanceof Error ? err.message : String(err);
          setSaveError(message);
          setSaving(false);
          saveEvent.notifyFailure(message);
        });
    });
  }, []);

  const set = (key: keyof FormValues) => (e: React.ChangeEvent<HTMLInputElement>) =>
    setValues((v) => ({ ...v, [key]: e.currentTarget.value }));
  const touch = (key: keyof FormValues) => () => setTouched((t) => ({ ...t, [key]: true }));

  /** Opens {SharePoint Site}/_api/{site|web}/id so the user can copy the GUID. */
  const checkInBrowser = (kind: "site" | "web") => {
    if (site) window.open(`${siteBase(site)}/_api/${kind}/id`, "_blank", "noopener,noreferrer");
  };

  const checkButton = (kind: "site" | "web") => (
    <Button variant="default" disabled={!site} onClick={() => checkInBrowser(kind)}>
      Check in Browser
    </Button>
  );

  return (
    <FullScreen>
      {/* Native fieldset disables every input/button inside while saving */}
      <fieldset disabled={saving} style={{ border: 0, padding: 0, margin: 0, minWidth: 0, width: "100%" }}>
        <Stack gap="md" ta="left">
          <Stack gap={4} ta="center">
            <Title order={3}>
              Set up {TAB_NAME}{" "}
              <Text span c="dimmed" size="sm" fw={400}>
                v{__APP_VERSION__}
              </Text>
            </Title>
            <Text c="dimmed">Fill in these settings, then select Save.</Text>
          </Stack>

          {saveError && (
            <Alert color="red" title="Couldn't save configuration">
              {saveError}
            </Alert>
          )}

          <TextInput
            label="Client ID"
            placeholder={GUID_PLACEHOLDER}
            required
            value={values.clientId}
            onChange={set("clientId")}
            onBlur={touch("clientId")}
            error={showError("clientId")}
          />

          <Select
            label="App folder"
            description="Where the trays and this tab exchange connection files"
            data={FOLDER_TYPE_OPTIONS}
            value={values.type}
            onChange={(value) => isFolderType(value) && setValues((v) => ({ ...v, type: value }))}
            allowDeselect={false}
            required
          />

          {values.type === "drive" && (
            <TextInput
              label="Drive ID"
              placeholder="b!…"
              required
              value={values.driveId}
              onChange={set("driveId")}
              onBlur={touch("driveId")}
              error={showError("driveId")}
            />
          )}

          {values.type === "site" && (
            <>
              <TextInput
                label="SharePoint Site"
                placeholder="https://contoso.sharepoint.com/sites/Team"
                required
                value={values.spSite}
                onChange={set("spSite")}
                onBlur={touch("spSite")}
                error={showError("spSite")}
                inputContainer={withButton(
                  <Button
                    variant="default"
                    disabled={!teamSiteUrl}
                    onClick={() => setValues((v) => ({ ...v, spSite: teamSiteUrl }))}
                  >
                    Auto detect
                  </Button>
                )}
              />

              <TextInput label="SharePoint host" value={spHost} readOnly variant="filled" />

              <TextInput
                label="Site ID"
                placeholder={GUID_PLACEHOLDER}
                required
                value={values.siteId}
                onChange={set("siteId")}
                onBlur={touch("siteId")}
                error={showError("siteId")}
                inputContainer={withButton(checkButton("site"))}
              />

              <TextInput
                label="Web ID"
                placeholder={GUID_PLACEHOLDER}
                required
                value={values.webId}
                onChange={set("webId")}
                onBlur={touch("webId")}
                error={showError("webId")}
                inputContainer={withButton(checkButton("web"))}
              />
            </>
          )}
        </Stack>
      </fieldset>
    </FullScreen>
  );
}
