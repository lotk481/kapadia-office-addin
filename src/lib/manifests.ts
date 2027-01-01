export const OUTLOOK_ADDIN_ID = "7c4e2a91-3b6f-4d18-9e55-2a8c1f0b47d3";
export const WORD_ADDIN_ID = "9f1d6c20-8a44-4e7b-b3c1-5d9e2a70f814";

function xmlEscape(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

const PANE_VERSION = "1.3.2";

function paneUrl(origin: string, query = ""): string {
  const suffix = query ? `/?v=${PANE_VERSION}&${query}` : `/?v=${PANE_VERSION}`;
  return xmlEscape(`${origin}${suffix}`);
}

function outlookButton(opts: {
  id: string;
  label: string;
  tip: string;
  url: string;
  pin?: boolean;
}): string {
  const pinning = opts.pin === undefined ? "" : `\n                    <SupportsPinning>${opts.pin ? "true" : "false"}</SupportsPinning>`;
  return `                <Control xsi:type="Button" id="${opts.id}">
                  <Label resid="${opts.label}"/>
                  <Supertip>
                    <Title resid="${opts.label}"/>
                    <Description resid="${opts.tip}"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16"/>
                    <bt:Image size="32" resid="Icon.32"/>
                    <bt:Image size="80" resid="Icon.80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <SourceLocation resid="${opts.url}"/>${pinning}
                  </Action>
                </Control>`;
}

export function outlookManifest(origin: string): string {
  const host = origin.replace(/\/$/, "");
  const e = xmlEscape(host);
  const readButtons = [
    outlookButton({ id: "OpenKapadiaRead", label: "TaskpaneButton.Label", tip: "TaskpaneButton.Tooltip", url: "Taskpane.Url" }),
  ].join("\n");
  const composeButtons = [
    outlookButton({ id: "OpenKapadiaCompose", label: "TaskpaneButton.Label", tip: "TaskpaneButton.Tooltip", url: "Taskpane.Url" }),
  ].join("\n");
  const readButtonsV11 = [
    outlookButton({ id: "OpenKapadiaReadV11", label: "TaskpaneButton.Label", tip: "TaskpaneButton.Tooltip", url: "Taskpane.Url", pin: true }),
  ].join("\n");
  const composeButtonsV11 = [
    outlookButton({ id: "OpenKapadiaComposeV11", label: "TaskpaneButton.Label", tip: "TaskpaneButton.Tooltip", url: "Taskpane.Url", pin: true }),
  ].join("\n");
  return `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xmlns:mailappor="http://schemas.microsoft.com/office/mailappversionoverrides/1.0"
  xsi:type="MailApp">
  <Id>${OUTLOOK_ADDIN_ID}</Id>
  <Version>1.3.2.0</Version>
  <ProviderName>Law Offices of Tejas S. Kapadia, PC</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Kapadia Law Outlook"/>
  <Description DefaultValue="Matter context, filing, templates, and pre-send checks for Kapadia Law."/>
  <IconUrl DefaultValue="${e}/icons/icon-64.png"/>
  <HighResolutionIconUrl DefaultValue="${e}/icons/icon-128.png"/>
  <SupportUrl DefaultValue="${paneUrl(host)}"/>
  <AppDomains>
    <AppDomain>${e}</AppDomain>
    <AppDomain>https://login.microsoftonline.com</AppDomain>
    <AppDomain>https://graph.microsoft.com</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Mailbox"/>
  </Hosts>
  <Requirements>
    <Sets>
      <Set Name="Mailbox" MinVersion="1.1"/>
    </Sets>
  </Requirements>
  <FormSettings>
    <Form xsi:type="ItemRead">
      <DesktopSettings>
        <SourceLocation DefaultValue="${paneUrl(host)}"/>
        <RequestedHeight>450</RequestedHeight>
      </DesktopSettings>
    </Form>
    <Form xsi:type="ItemEdit">
      <DesktopSettings>
        <SourceLocation DefaultValue="${paneUrl(host)}"/>
      </DesktopSettings>
    </Form>
  </FormSettings>
  <Permissions>ReadWriteMailbox</Permissions>
  <Rule xsi:type="RuleCollection" Mode="Or">
    <Rule xsi:type="ItemIs" ItemType="Message" FormType="Read"/>
    <Rule xsi:type="ItemIs" ItemType="Message" FormType="Edit"/>
  </Rule>
  <DisableEntityHighlighting>false</DisableEntityHighlighting>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Requirements>
      <bt:Sets DefaultMinVersion="1.3">
        <bt:Set Name="Mailbox"/>
      </bt:Sets>
    </Requirements>
    <Hosts>
      <Host xsi:type="MailHost">
        <DesktopFormFactor>
          <FunctionFile resid="Commands.Url"/>
          <ExtensionPoint xsi:type="MessageReadCommandSurface">
            <OfficeTab id="TabDefault">
              <Group id="KapadiaReadGroup">
                <Label resid="GroupLabel"/>
${readButtons}
              </Group>
            </OfficeTab>
          </ExtensionPoint>
          <ExtensionPoint xsi:type="MessageComposeCommandSurface">
            <OfficeTab id="TabDefault">
              <Group id="KapadiaComposeGroup">
                <Label resid="GroupLabel"/>
${composeButtons}
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16" DefaultValue="${e}/icons/icon-16.png"/>
        <bt:Image id="Icon.32" DefaultValue="${e}/icons/icon-32.png"/>
        <bt:Image id="Icon.80" DefaultValue="${e}/icons/icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Commands.Url" DefaultValue="${e}/commands.html"/>
        <bt:Url id="Taskpane.Url" DefaultValue="${paneUrl(host)}"/>
        <bt:Url id="Matter.Url" DefaultValue="${paneUrl(host, "tool=matter")}"/>
        <bt:Url id="File.Url" DefaultValue="${paneUrl(host, "tool=file")}"/>
        <bt:Url id="Template.Url" DefaultValue="${paneUrl(host, "tool=template")}"/>
        <bt:Url id="Guard.Url" DefaultValue="${paneUrl(host, "tool=guard")}"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GroupLabel" DefaultValue="Kapadia Law"/>
        <bt:String id="TaskpaneButton.Label" DefaultValue="Kapadia Law"/>
        <bt:String id="MatterButton.Label" DefaultValue="Matter"/>
        <bt:String id="FileButton.Label" DefaultValue="File"/>
        <bt:String id="TemplateButton.Label" DefaultValue="Templates"/>
        <bt:String id="GuardButton.Label" DefaultValue="Pre-Send"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="TaskpaneButton.Tooltip" DefaultValue="Open Kapadia Law matter tools."/>
        <bt:String id="MatterButton.Tooltip" DefaultValue="Show matter context from Case Milestones and related emails."/>
        <bt:String id="FileButton.Tooltip" DefaultValue="File this email and its attachments to the matter folder."/>
        <bt:String id="TemplateButton.Tooltip" DefaultValue="Insert a firm template into the draft."/>
        <bt:String id="GuardButton.Tooltip" DefaultValue="Check the draft before it is sent. Drafts are never sent automatically."/>
      </bt:LongStrings>
    </Resources>
    <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides/1.1" xsi:type="VersionOverridesV1_1">
      <Requirements>
        <bt:Sets DefaultMinVersion="1.5">
          <bt:Set Name="Mailbox"/>
        </bt:Sets>
      </Requirements>
      <Hosts>
        <Host xsi:type="MailHost">
          <DesktopFormFactor>
            <FunctionFile resid="Commands.Url"/>
            <ExtensionPoint xsi:type="MessageReadCommandSurface">
              <OfficeTab id="TabDefault">
                <Group id="KapadiaReadGroupV11">
                  <Label resid="GroupLabel"/>
${readButtonsV11}
                </Group>
              </OfficeTab>
            </ExtensionPoint>
            <ExtensionPoint xsi:type="MessageComposeCommandSurface">
              <OfficeTab id="TabDefault">
                <Group id="KapadiaComposeGroupV11">
                  <Label resid="GroupLabel"/>
${composeButtonsV11}
                </Group>
              </OfficeTab>
            </ExtensionPoint>
          </DesktopFormFactor>
        </Host>
      </Hosts>
      <Resources>
        <bt:Images>
          <bt:Image id="Icon.16" DefaultValue="${e}/icons/icon-16.png"/>
          <bt:Image id="Icon.32" DefaultValue="${e}/icons/icon-32.png"/>
          <bt:Image id="Icon.80" DefaultValue="${e}/icons/icon-80.png"/>
        </bt:Images>
        <bt:Urls>
          <bt:Url id="Commands.Url" DefaultValue="${e}/commands.html"/>
          <bt:Url id="Taskpane.Url" DefaultValue="${paneUrl(host)}"/>
          <bt:Url id="Matter.Url" DefaultValue="${paneUrl(host, "tool=matter")}"/>
          <bt:Url id="File.Url" DefaultValue="${paneUrl(host, "tool=file")}"/>
          <bt:Url id="Template.Url" DefaultValue="${paneUrl(host, "tool=template")}"/>
          <bt:Url id="Guard.Url" DefaultValue="${paneUrl(host, "tool=guard")}"/>
        </bt:Urls>
        <bt:ShortStrings>
          <bt:String id="GroupLabel" DefaultValue="Kapadia Law"/>
          <bt:String id="TaskpaneButton.Label" DefaultValue="Kapadia Law"/>
          <bt:String id="MatterButton.Label" DefaultValue="Matter"/>
          <bt:String id="FileButton.Label" DefaultValue="File"/>
          <bt:String id="TemplateButton.Label" DefaultValue="Templates"/>
          <bt:String id="GuardButton.Label" DefaultValue="Pre-Send"/>
        </bt:ShortStrings>
        <bt:LongStrings>
          <bt:String id="TaskpaneButton.Tooltip" DefaultValue="Open Kapadia Law matter tools."/>
          <bt:String id="MatterButton.Tooltip" DefaultValue="Show matter context from Case Milestones and related emails."/>
          <bt:String id="FileButton.Tooltip" DefaultValue="File this email and its attachments to the matter folder."/>
          <bt:String id="TemplateButton.Tooltip" DefaultValue="Insert a firm template into the draft."/>
          <bt:String id="GuardButton.Tooltip" DefaultValue="Check the draft before it is sent. Drafts are never sent automatically."/>
        </bt:LongStrings>
      </Resources>
    </VersionOverrides>
  </VersionOverrides>
</OfficeApp>
`;
}

function wordButton(opts: { id: string; label: string; tip: string; url: string }): string {
  return `                <Control xsi:type="Button" id="${opts.id}">
                  <Label resid="${opts.label}"/>
                  <Supertip>
                    <Title resid="${opts.label}"/>
                    <Description resid="${opts.tip}"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16"/>
                    <bt:Image size="32" resid="Icon.32"/>
                    <bt:Image size="80" resid="Icon.80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>KapadiaWordPane</TaskpaneId>
                    <SourceLocation resid="${opts.url}"/>
                  </Action>
                </Control>`;
}

export function wordManifest(origin: string): string {
  const host = origin.replace(/\/$/, "");
  const e = xmlEscape(host);
  const buttons = [
    wordButton({ id: "OpenWordPane", label: "TaskpaneButton.Label", tip: "TaskpaneButton.Tooltip", url: "Taskpane.Url" }),
  ].join("\n");
  return `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
  xsi:type="TaskPaneApp">
  <Id>${WORD_ADDIN_ID}</Id>
  <Version>1.3.2.0</Version>
  <ProviderName>Law Offices of Tejas S. Kapadia, PC</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Kapadia Law Word"/>
  <Description DefaultValue="Word drafting tools plus Outlook matter, filing, and draft checks for the open document."/>
  <IconUrl DefaultValue="${e}/icons/icon-64.png"/>
  <HighResolutionIconUrl DefaultValue="${e}/icons/icon-128.png"/>
  <SupportUrl DefaultValue="${paneUrl(host)}"/>
  <AppDomains>
    <AppDomain>${e}</AppDomain>
    <AppDomain>https://login.microsoftonline.com</AppDomain>
    <AppDomain>https://graph.microsoft.com</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Document"/>
  </Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue="${paneUrl(host)}"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <FunctionFile resid="Commands.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="KapadiaWordGroup">
                <Label resid="GroupLabel"/>
                <Icon>
                  <bt:Image size="16" resid="Icon.16"/>
                  <bt:Image size="32" resid="Icon.32"/>
                  <bt:Image size="80" resid="Icon.80"/>
                </Icon>
${buttons}
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16" DefaultValue="${e}/icons/icon-16.png"/>
        <bt:Image id="Icon.32" DefaultValue="${e}/icons/icon-32.png"/>
        <bt:Image id="Icon.80" DefaultValue="${e}/icons/icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Commands.Url" DefaultValue="${e}/commands.html"/>
        <bt:Url id="Taskpane.Url" DefaultValue="${paneUrl(host)}"/>
        <bt:Url id="Matter.Url" DefaultValue="${paneUrl(host, "tool=matter")}"/>
        <bt:Url id="File.Url" DefaultValue="${paneUrl(host, "tool=file")}"/>
        <bt:Url id="Template.Url" DefaultValue="${paneUrl(host, "tool=template")}"/>
        <bt:Url id="Guard.Url" DefaultValue="${paneUrl(host, "tool=guard")}"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GroupLabel" DefaultValue="Kapadia Law"/>
        <bt:String id="TaskpaneButton.Label" DefaultValue="Kapadia Law"/>
        <bt:String id="MatterButton.Label" DefaultValue="Matter"/>
        <bt:String id="FileButton.Label" DefaultValue="File"/>
        <bt:String id="TemplateButton.Label" DefaultValue="Templates"/>
        <bt:String id="GuardButton.Label" DefaultValue="Check Draft"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="TaskpaneButton.Tooltip" DefaultValue="Open firm drafting tools for this document."/>
        <bt:String id="MatterButton.Tooltip" DefaultValue="Show matter context and related Outlook emails for this document."/>
        <bt:String id="FileButton.Tooltip" DefaultValue="File this document or email attachments to the matter folder."/>
        <bt:String id="TemplateButton.Tooltip" DefaultValue="Insert a firm template into this Word document."/>
        <bt:String id="GuardButton.Tooltip" DefaultValue="Check this document before creating an unsent Outlook draft."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;
}

export function originFromRequest(request: Request): string {
  const url = new URL(request.url);
  const proto = request.headers.get("x-forwarded-proto") ?? url.protocol.replace(":", "");
  const host = request.headers.get("x-forwarded-host") ?? request.headers.get("host") ?? url.host;
  return `${proto}://${host}`;
}
