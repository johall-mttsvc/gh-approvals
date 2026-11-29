import { useState, type FormEvent, type ReactNode } from "react";
import { pages } from "@microsoft/teams-js";
import { Alert, Button, Group, Stack, Text, TextInput, Title } from "@mantine/core";

import { FullScreen } from "../components/FullScreen";
import { ConfigDiagnostics, describeError, recordSaveDiagnostic } from "./ConfigDiagnostics";
import { useTeamsContext } from "../teams/TeamsContextProvider";
import { buildConfiguredUrl, type TabConfiguration } from "./params";

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const GUID_PLACEHOLDER = "00000000-0000-0000-0000-000000000000";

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

function validate(values: FormValues): FormErrors {
  const errors: FormErrors = {};
  if (!GUID_RE.test(values.clientId.trim())) errors.clientId = "Enter a valid client ID (GUID)";
  if (!parseSiteUrl(values.spSite)) errors.spSite = "Enter a SharePoint site URL, e.g. https://contoso.sharepoint.com/sites/Team";
  if (!GUID_RE.test(values.siteId.trim())) errors.siteId = "Enter a valid site ID (GUID)";
  if (!GUID_RE.test(values.webId.trim())) errors.webId = "Enter a valid web ID (GUID)";
  return errors;
}

/** Puts a button to the right of a Mantine input while keeping label/error placement. */
const withButton = (button: ReactNode) => (input: ReactNode) => (
  <Group gap="xs" wrap="nowrap" align="flex-start">
    <div style={{ flex: 1 }}>{input}</div>
    {button}
  </Group>
);

export function ConfigurationForm({ initial }: { initial: TabConfiguration }) {
  const { context } = useTeamsContext();
  const teamSiteUrl = context.sharePointSite?.teamSiteUrl ?? "";

  const [values, setValues] = useState<FormValues>(() => ({
    clientId: initial.clientId,
    spSite: teamSiteUrl || (initial.spHost ? `https://${initial.spHost}` : ""),
    siteId: initial.siteId,
    webId: initial.webId,
  }));
  const [submitted, setSubmitted] = useState(false);
  const [saving, setSaving] = useState(false);
  const [saveError, setSaveError] = useState<string>();

  const errors = submitted ? validate(values) : {};
  const site = parseSiteUrl(values.spSite);
  const spHost = site?.hostname ?? "";

  const set = (key: keyof FormValues) => (e: React.ChangeEvent<HTMLInputElement>) =>
    setValues((v) => ({ ...v, [key]: e.currentTarget.value }));

  /** Opens {SharePoint Site}/_api/{site|web}/id so the user can copy the GUID. */
  const checkInBrowser = (kind: "site" | "web") => {
    if (site) window.open(`${siteBase(site)}/_api/${kind}/id`, "_blank", "noopener,noreferrer");
  };

  async function handleSubmit(e: FormEvent) {
    e.preventDefault();
    setSubmitted(true);
    if (Object.keys(validate(values)).length > 0 || !site) return;

    setSaving(true);
    setSaveError(undefined);
    try {
      const contentUrl = buildConfiguredUrl({
        clientId: values.clientId,
        spHost: site.hostname,
        siteId: values.siteId,
        webId: values.webId,
      });

      // Static tabs only honor contentUrl/websiteUrl changes; Teams persists
      // them for this tab instance so every future load gets the params.
      try {
        await pages.config.setConfig({ contentUrl, websiteUrl: contentUrl });
      } catch (err) {
        recordSaveDiagnostic({ at: new Date().toISOString(), sentContentUrl: contentUrl, setConfig: { error: describeError(err) } });
        throw err;
      }

      // Record what Teams reports right after saving (shown under Diagnostics).
      let readBack: unknown;
      try {
        readBack = await pages.getConfig();
      } catch (err) {
        readBack = { error: describeError(err) };
      }
      recordSaveDiagnostic({ at: new Date().toISOString(), sentContentUrl: contentUrl, setConfig: "resolved", readBack });

      // Teams doesn't reload the frame itself; navigate to the saved URL.
      window.location.replace(contentUrl);
    } catch (err) {
      setSaveError(describeError(err));
      setSaving(false);
    }
  }

  const checkButton = (kind: "site" | "web") => (
    <Button variant="default" disabled={!site} onClick={() => checkInBrowser(kind)}>
      Check in Browser
    </Button>
  );

  return (
    <FullScreen>
      <form onSubmit={handleSubmit} style={{ width: "100%" }} noValidate>
        {/* Native fieldset disables every input/button inside while saving */}
        <fieldset disabled={saving} style={{ border: 0, padding: 0, margin: 0, minWidth: 0 }}>
        <Stack gap="md" ta="left">
          <Stack gap={4} ta="center">
            <Title order={3}>Set up GH Approvals</Title>
            <Text c="dimmed">This tab needs a few settings before it can be used.</Text>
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
            error={errors.clientId}
          />

          <TextInput
            label="SharePoint Site"
            placeholder="https://contoso.sharepoint.com/sites/Team"
            required
            value={values.spSite}
            onChange={set("spSite")}
            error={errors.spSite}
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
            error={errors.siteId}
            inputContainer={withButton(checkButton("site"))}
          />

          <TextInput
            label="Web ID"
            placeholder={GUID_PLACEHOLDER}
            required
            value={values.webId}
            onChange={set("webId")}
            error={errors.webId}
            inputContainer={withButton(checkButton("web"))}
          />

          {/* `loading` swaps the label for a spinner and disables the button */}
          <Button type="submit" loading={saving} disabled={saving}>
            Save
          </Button>
        </Stack>
        </fieldset>
      </form>
      <ConfigDiagnostics />
    </FullScreen>
  );
}
