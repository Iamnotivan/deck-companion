// Writes manifest.xml for wherever the add-in files are hosted.
// Usage: node make-manifest.js https://your-host.example/deck-companion

const fs = require("fs");
const path = require("path");

const base = (process.argv[2] || "").replace(/\/+$/, "");
if (!/^https:\/\//.test(base)) {
  console.error("Give the HTTPS address where the add-in files are hosted.");
  process.exit(1);
}

const ADDIN_ID = "6f1c2b9e-4a7d-4c1e-9b2a-3d5e8f0a7c41"; // fixed: changing it makes Office treat it as a new add-in
const url = (file) => `${base}/${file}`;
const host = new URL(base).origin;

const manifest = `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">
  <Id>${ADDIN_ID}</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>Ivan Studios</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Deck Companion" />
  <Description DefaultValue="Browse the web and talk to an AI assistant without leaving your presentation." />
  <IconUrl DefaultValue="${url("assets/icon-32.png")}" />
  <HighResolutionIconUrl DefaultValue="${url("assets/icon-64.png")}" />
  <SupportUrl DefaultValue="https://ivanstudios.com" />
  <AppDomains>
    <AppDomain>${host}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Presentation" />
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.1">
      <Set Name="PowerPointApi" MinVersion="1.5" />
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="${url("taskpane.html")}" />
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Presentation">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="Title" />
            <Description resid="Tagline" />
            <LearnMoreUrl resid="SupportUrl" />
          </GetStarted>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="DeckCompanion.Group">
                <Label resid="Title" />
                <Icon>
                  <bt:Image size="16" resid="Icon16" />
                  <bt:Image size="32" resid="Icon32" />
                  <bt:Image size="80" resid="Icon80" />
                </Icon>
                <Control xsi:type="Button" id="DeckCompanion.Open">
                  <Label resid="Title" />
                  <Supertip>
                    <Title resid="Title" />
                    <Description resid="Tagline" />
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon16" />
                    <bt:Image size="32" resid="Icon32" />
                    <bt:Image size="80" resid="Icon80" />
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>DeckCompanion</TaskpaneId>
                    <SourceLocation resid="TaskpaneUrl" />
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Icon16" DefaultValue="${url("assets/icon-16.png")}" />
        <bt:Image id="Icon32" DefaultValue="${url("assets/icon-32.png")}" />
        <bt:Image id="Icon80" DefaultValue="${url("assets/icon-80.png")}" />
      </bt:Images>
      <bt:Urls>
        <bt:Url id="TaskpaneUrl" DefaultValue="${url("taskpane.html")}" />
        <bt:Url id="SupportUrl" DefaultValue="https://ivanstudios.com" />
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="Title" DefaultValue="Deck Companion" />
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="Tagline" DefaultValue="Browse the web and talk to an AI assistant without leaving your presentation." />
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;

fs.writeFileSync(path.join(__dirname, "manifest.xml"), manifest);
console.log(`manifest.xml written for ${base}`);
