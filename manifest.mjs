import { pathToFileURL } from 'node:url';

function manifestOrigin(value) {
  const url = typeof value === 'string' && URL.parse(value);
  if (!url || url.protocol !== 'https:' || !/^https:\/\/[^/?#@\\\s]+\/?$/i.test(value)) {
    throw new Error('APP_ORIGIN must be an HTTPS origin, without a path, credentials, query or fragment.');
  }
  return url.origin;
}

export function renderManifest(origin) {
  const base = manifestOrigin(origin).replace(/[&<>"']/g, (char) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;',
  })[char]);
  const sizes = [16, 32, 80];
  const buttonIcons = sizes.map((size) => `                  <bt:Image size="${size}" resid="Icon.${size}"/>`).join('\n');
  const imageResources = sizes.map((size) => `        <bt:Image id="Icon.${size}" DefaultValue="${base}/icon-${size}.png"/>`).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xsi:type="TaskPaneApp">
  <Id>ba7ab4cc-2cbd-429f-b183-a37487ed62ac</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>Sheet Studio</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Sheet Studio"/>
  <Description DefaultValue="Design dashboards and build them in Excel."/>
  <IconUrl DefaultValue="${base}/icon-32.png"/>
  <HighResolutionIconUrl DefaultValue="${base}/icon-64.png"/>
  <SupportUrl DefaultValue="${base}/"/>
  <Hosts>
    <Host Name="Workbook"/>
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.8">
      <Set Name="ExcelApi"/>
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="${base}/"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Workbook">
        <DesktopFormFactor>
          <FunctionFile resid="Taskpane.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="OpenUI.Excel.Group">
                <Label resid="Group.Label"/>
                <Icon>
${buttonIcons}
                </Icon>
                <Control xsi:type="Button" id="OpenUI.Excel.ShowPane">
                  <Label resid="Pane.Label"/>
                  <Supertip>
                    <Title resid="Pane.Label"/>
                    <Description resid="Pane.Tooltip"/>
                  </Supertip>
                  <Icon>
${buttonIcons}
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>OpenUI.Excel.Studio</TaskpaneId>
                    <SourceLocation resid="Taskpane.Url"/>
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
${imageResources}
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Taskpane.Url" DefaultValue="${base}/"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="Group.Label" DefaultValue="OpenUI"/>
        <bt:String id="Pane.Label" DefaultValue="Open Studio"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="Pane.Tooltip" DefaultValue="Open the Sheet Studio task pane."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  try {
    process.stdout.write(renderManifest(process.argv[2] ?? process.env.APP_ORIGIN));
  } catch (error) {
    console.error(error.message);
    console.error('Usage: node manifest.mjs https://your-addin-origin > manifest.xml');
    process.exitCode = 1;
  }
}
