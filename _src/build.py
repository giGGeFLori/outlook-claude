#!/usr/bin/env python3
"""Baut die Add-in-Seite nach ./site. Aufruf: build.py <basis-url> (z. B. https://name.github.io/outlook-claude)"""
import sys, shutil, datetime, pathlib
from PIL import Image, ImageDraw, ImageFont

CLIENT_ID = "d8df9c33-34a5-4052-88ea-334b285f2ed3"   # Entra-App "Claude Outlook Graph (lokal)", kein Geheimnis
TENANT_ID = "a4e4afbe-9b2f-4eda-bda3-e1dfd2669952"
ADDIN_ID = "5f0c2a7e-3b64-4d0e-9a41-7c1d2e8b6f30"
VERSION = "1.0.0.0"

base = sys.argv[1].rstrip("/")
root = pathlib.Path(__file__).parent
src, out = root / "src", root / "site"
out.mkdir(exist_ok=True)
build = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d %H:%M")

html = (src / "taskpane.html").read_text()
for k, v in {"__CLIENT_ID__": CLIENT_ID, "__TENANT_ID__": TENANT_ID, "__BUILD__": build}.items():
    assert k in html, k
    html = html.replace(k, v)
(out / "taskpane.html").write_text(html)
shutil.copy(src / "msal-browser.min.js", out)
shutil.copy(src / "msal-LICENSE.txt", out)
(out / "index.html").write_text("<!DOCTYPE html><meta charset=utf-8><title>Outlook-Add-in</title><p>Diese Seite ist die Oberfläche eines privaten Outlook-Add-ins. Sie enthält keine Daten.</p>")
(out / ".nojekyll").write_text("")

for size in (16, 32, 64, 80, 128):
    s = size * 4
    im = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([0, 0, s - 1, s - 1], radius=s // 5, fill=(217, 72, 15, 255))
    w = max(s // 9, 4)
    d.arc([s * 0.24, s * 0.24, s * 0.76, s * 0.76], start=45, end=315, fill=(255, 255, 255, 255), width=w)
    im.resize((size, size), Image.LANCZOS).save(out / f"icon-{size}.png")

def overrides(ns, typ, pin, inner=""):
    return f"""<VersionOverrides xmlns="{ns}" xsi:type="{typ}">
    <Requirements><bt:Sets DefaultMinVersion="1.5"><bt:Set Name="Mailbox"/></bt:Sets></Requirements>
    <Hosts><Host xsi:type="MailHost"><DesktopFormFactor>
      <ExtensionPoint xsi:type="MessageReadCommandSurface">
        <OfficeTab id="TabDefault"><Group id="claudeGroup"><Label resid="Group.Label"/>
          <Control xsi:type="Button" id="claudeOpenPane"><Label resid="Button.Label"/>
            <Supertip><Title resid="Button.Label"/><Description resid="Button.Tip"/></Supertip>
            <Icon><bt:Image size="16" resid="Icon.16"/><bt:Image size="32" resid="Icon.32"/><bt:Image size="80" resid="Icon.80"/></Icon>
            <Action xsi:type="ShowTaskpane"><SourceLocation resid="Pane.Url"/>{pin}</Action>
          </Control>
        </Group></OfficeTab>
      </ExtensionPoint>
    </DesktopFormFactor></Host></Hosts>
    <Resources>
      <bt:Images><bt:Image id="Icon.16" DefaultValue="{base}/icon-16.png"/><bt:Image id="Icon.32" DefaultValue="{base}/icon-32.png"/><bt:Image id="Icon.80" DefaultValue="{base}/icon-80.png"/></bt:Images>
      <bt:Urls><bt:Url id="Pane.Url" DefaultValue="{base}/taskpane.html"/></bt:Urls>
      <bt:ShortStrings><bt:String id="Group.Label" DefaultValue="Claude"/><bt:String id="Button.Label" DefaultValue="Claude"/></bt:ShortStrings>
      <bt:LongStrings><bt:String id="Button.Tip" DefaultValue="Claude-Spalte zu dieser Mail öffnen"/></bt:LongStrings>
    </Resources>
    {inner}
  </VersionOverrides>"""

v11 = overrides("http://schemas.microsoft.com/office/mailappversionoverrides/1.1", "VersionOverridesV1_1", "<SupportsPinning>true</SupportsPinning>")
v10 = overrides("http://schemas.microsoft.com/office/mailappversionoverrides", "VersionOverridesV1_0", "", v11)
host = "/".join(base.split("/")[:3])
manifest = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:mailappor="http://schemas.microsoft.com/office/mailappversionoverrides/1.0" xsi:type="MailApp">
  <Id>{ADDIN_ID}</Id>
  <Version>{VERSION}</Version>
  <ProviderName>XR Family Office</ProviderName>
  <DefaultLocale>de-DE</DefaultLocale>
  <DisplayName DefaultValue="Claude"/>
  <Description DefaultValue="Anweisungen zur ausgewählten Mail an Claude im XR-Projekt geben."/>
  <IconUrl DefaultValue="{base}/icon-64.png"/>
  <HighResolutionIconUrl DefaultValue="{base}/icon-128.png"/>
  <SupportUrl DefaultValue="{base}/index.html"/>
  <AppDomains><AppDomain>{host}</AppDomain></AppDomains>
  <Hosts><Host Name="Mailbox"/></Hosts>
  <Requirements><Sets><Set Name="Mailbox" MinVersion="1.5"/></Sets></Requirements>
  <FormSettings><Form xsi:type="ItemRead"><DesktopSettings><SourceLocation DefaultValue="{base}/taskpane.html"/><RequestedHeight>450</RequestedHeight></DesktopSettings></Form></FormSettings>
  <Permissions>ReadItem</Permissions>
  <Rule xsi:type="RuleCollection" Mode="Or"><Rule xsi:type="ItemIs" ItemType="Message" FormType="Read"/></Rule>
  <DisableEntityHighlighting>false</DisableEntityHighlighting>
  {v10}
</OfficeApp>
"""
(out / "manifest.xml").write_text(manifest)
print("ok", base, build)
