"""Office Add-in XML manifest generator for DraftLab Microsoft Word Task Pane."""

from __future__ import annotations

from xml.sax.saxutils import escape

DEFAULT_ADDIN_GUID = "c8d3f2a1-7b4e-4d91-9e5a-2f6c8b1a4e73"
DEFAULT_PRODUCTION_BASE_URL = "https://biu-draft-studio-production.up.railway.app"


def build_word_manifest_xml(
    base_url: str = DEFAULT_PRODUCTION_BASE_URL,
    addin_id: str = DEFAULT_ADDIN_GUID,
) -> str:
    """Build a schema-valid Office TaskPaneApp v1.1 + VersionOverrides v1.0 manifest XML."""
    clean_base = (base_url or DEFAULT_PRODUCTION_BASE_URL).strip().rstrip("/")
    if not clean_base.startswith("https://"):
        # Office Add-ins require HTTPS URLs in manifests
        clean_base = "https://" + clean_base.removeprefix("http://").lstrip("/")

    b = escape(clean_base)
    gid = escape(addin_id.strip() or DEFAULT_ADDIN_GUID)

    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp
  xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
  xsi:type="TaskPaneApp">
  <Id>{gid}</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>DraftLab</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="DraftLab"/>
  <Description DefaultValue="Asisten laporan akademik Pure OOXML, sitasi DOI live, dan auditor dokumen langsung di Microsoft Word."/>
  <IconUrl DefaultValue="{b}/static/word-addin/icon-32.png"/>
  <HighResolutionIconUrl DefaultValue="{b}/static/word-addin/icon-64.png"/>
  <SupportUrl DefaultValue="{b}/"/>
  <AppDomains>
    <AppDomain>{b}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Document"/>
  </Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue="{b}/word-addin"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="GetStarted.Title"/>
            <Description resid="GetStarted.Description"/>
            <LearnMoreUrl resid="GetStarted.LearnMoreUrl"/>
          </GetStarted>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="DraftLab.Group">
                <Label resid="CommandsGroup.Label"/>
                <Icon>
                  <bt:Image size="16" resid="Icon.16x16"/>
                  <bt:Image size="32" resid="Icon.32x32"/>
                  <bt:Image size="80" resid="Icon.80x80"/>
                </Icon>
                <Control xsi:type="Button" id="DraftLab.OpenPaneButton">
                  <Label resid="TaskpaneButton.Label"/>
                  <Supertip>
                    <Title resid="TaskpaneButton.Label"/>
                    <Description resid="TaskpaneButton.Tooltip"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16x16"/>
                    <bt:Image size="32" resid="Icon.32x32"/>
                    <bt:Image size="80" resid="Icon.80x80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>DraftLabPaneId</TaskpaneId>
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
        <bt:Image id="Icon.16x16" DefaultValue="{b}/static/word-addin/icon-16.png"/>
        <bt:Image id="Icon.32x32" DefaultValue="{b}/static/word-addin/icon-32.png"/>
        <bt:Image id="Icon.80x80" DefaultValue="{b}/static/word-addin/icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="GetStarted.LearnMoreUrl" DefaultValue="{b}/"/>
        <bt:Url id="Taskpane.Url" DefaultValue="{b}/word-addin"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GetStarted.Title" DefaultValue="DraftLab siap di Word"/>
        <bt:String id="CommandsGroup.Label" DefaultValue="DraftLab"/>
        <bt:String id="TaskpaneButton.Label" DefaultValue="Buka DraftLab"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="GetStarted.Description" DefaultValue="Klik tab Home lalu tombol Buka DraftLab untuk membuat template Pure OOXML, menyisipkan sitasi DOI live, dan mengaudit dokumen aktif."/>
        <bt:String id="TaskpaneButton.Tooltip" DefaultValue="Buka panel asisten DraftLab: Template PDF murni, Auto-Drafting + Sitasi DOI Live, serta Audit dan Koreksi Otomatis dokumen Word."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
'''
