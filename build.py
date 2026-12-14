#!/usr/bin/env python3
"""Build the add-in into dist/.  Usage: python3 build.py https://your-host.example/path"""
import json, sys, os, shutil, uuid
from email.message import EmailMessage
from email.utils import format_datetime, make_msgid
from datetime import datetime
from PIL import Image, ImageDraw, ImageFont

HOST = (sys.argv[1] if len(sys.argv) > 1 else "https://HOST-EINTRAGEN").rstrip("/")
ROOT = os.path.dirname(os.path.abspath(__file__))
D = os.path.join(ROOT, "dist"); os.makedirs(D + "/assets", exist_ok=True); os.makedirs(D + "/testmails", exist_ok=True); os.makedirs(D + "/daten", exist_ok=True)

mails = json.load(open(f"{ROOT}/data/emails.json", encoding="utf-8"))
ts = open(f"{ROOT}/data/stundenliste.csv", encoding="utf-8").read()
pl = open(f"{ROOT}/data/planstaende.csv", encoding="utf-8").read()

html = open(f"{ROOT}/src/taskpane.template.html", encoding="utf-8").read()
html = html.replace("/*__EMAILS__*/[]", json.dumps(mails, ensure_ascii=False))
html = html.replace('/*__TS__*/""', json.dumps(ts, ensure_ascii=False))
html = html.replace('/*__PLANS__*/""', json.dumps(pl, ensure_ascii=False))
open(f"{D}/taskpane.html", "w", encoding="utf-8").write(html)
open(f"{D}/index.html", "w", encoding="utf-8").write(html)

# icons: red tab + white "N" on ink square
for s in (16, 32, 64, 80, 128):
    im = Image.new("RGBA", (s, s), (18, 18, 18, 255)); d = ImageDraw.Draw(im)
    d.rectangle([0, 0, max(2, s // 6), s * 2 // 3], fill=(227, 18, 11, 255))
    try: f = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", int(s * .62))
    except Exception: f = ImageFont.load_default()
    d.text((s * .58, s * .52), "N", font=f, fill="white", anchor="mm")
    im.save(f"{D}/assets/icon-{s}.png")

# test mails as .eml (drag into Outlook, or send/forward)
for m in mails:
    e = EmailMessage()
    e["From"] = f'{m["fromName"]} <{m["from"]}>'; e["To"] = m["to"]; e["Subject"] = m["subject"]
    e["Date"] = format_datetime(datetime.fromisoformat(m["date"])); e["Message-ID"] = make_msgid(domain="demo.sanera")
    e.set_content(m["body"])
    safe = " ".join("".join(c if c.isalnum() or c in " -_" else " " for c in m["subject"]).split())[:60]
    open(f'{D}/testmails/{m["id"]} {safe}.eml', "wb").write(bytes(e))

shutil.copy(f"{ROOT}/data/stundenliste.csv", f"{D}/daten/stundenliste.csv")
shutil.copy(f"{ROOT}/data/planstaende.csv", f"{D}/daten/planstaende.csv")

ID = "6f1c2a7e-4b8d-4e3a-9c51-5a0d2e7b9f13"
def cmd(pin):
    return f'''<Hosts><Host xsi:type="MailHost"><DesktopFormFactor>
        <ExtensionPoint xsi:type="MessageReadCommandSurface">
          <OfficeTab id="TabDefault"><Group id="saneraGroup"><Label resid="GroupLabel"/>
            <Control xsi:type="Button" id="saneraOpenPane"><Label resid="BtnLabel"/>
              <Supertip><Title resid="BtnLabel"/><Description resid="BtnTip"/></Supertip>
              <Icon><bt:Image size="16" resid="Icon16"/><bt:Image size="32" resid="Icon32"/><bt:Image size="80" resid="Icon80"/></Icon>
              <Action xsi:type="ShowTaskpane"><SourceLocation resid="PaneUrl"/>{"<SupportsPinning>true</SupportsPinning>" if pin else ""}</Action>
            </Control></Group></OfficeTab>
        </ExtensionPoint></DesktopFormFactor></Host></Hosts>
      <Resources>
        <bt:Images><bt:Image id="Icon16" DefaultValue="{HOST}/assets/icon-16.png"/><bt:Image id="Icon32" DefaultValue="{HOST}/assets/icon-32.png"/><bt:Image id="Icon80" DefaultValue="{HOST}/assets/icon-80.png"/></bt:Images>
        <bt:Urls><bt:Url id="PaneUrl" DefaultValue="{HOST}/taskpane.html"/></bt:Urls>
        <bt:ShortStrings><bt:String id="GroupLabel" DefaultValue="Sanera"/><bt:String id="BtnLabel" DefaultValue="Nachtrag-Assistent"/></bt:ShortStrings>
        <bt:LongStrings><bt:String id="BtnTip" DefaultValue="Mail klassifizieren, Projekt und Änderungsmaßnahme zuordnen, Aufstellung erstellen."/></bt:LongStrings>
      </Resources>'''
manifest = f'''<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:mailappor="http://schemas.microsoft.com/office/mailappversionoverrides/1.0" xsi:type="MailApp">
  <Id>{ID}</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>Sanera</ProviderName>
  <DefaultLocale>de-DE</DefaultLocale>
  <DisplayName DefaultValue="Sanera Nachtrag-Assistent"/>
  <Description DefaultValue="Klassifiziert Projektmails, ordnet sie Änderungsmaßnahmen zu und gleicht Stundenlisten und Planstände für einen prüffähigen Honorarnachtrag ab."/>
  <IconUrl DefaultValue="{HOST}/assets/icon-64.png"/>
  <HighResolutionIconUrl DefaultValue="{HOST}/assets/icon-128.png"/>
  <SupportUrl DefaultValue="{HOST}/taskpane.html"/>
  <AppDomains><AppDomain>{HOST.split("/")[0]}//{HOST.split("/")[2]}</AppDomain><AppDomain>https://api.anthropic.com</AppDomain></AppDomains>
  <Hosts><Host Name="Mailbox"/></Hosts>
  <Requirements><Sets><Set Name="Mailbox" MinVersion="1.1"/></Sets></Requirements>
  <FormSettings><Form xsi:type="ItemRead"><DesktopSettings><SourceLocation DefaultValue="{HOST}/taskpane.html"/><RequestedHeight>450</RequestedHeight></DesktopSettings></Form></FormSettings>
  <Permissions>ReadWriteMailbox</Permissions>
  <Rule xsi:type="RuleCollection" Mode="Or"><Rule xsi:type="ItemIs" ItemType="Message" FormType="Read"/></Rule>
  <DisableEntityHighlighting>false</DisableEntityHighlighting>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Requirements><bt:Sets DefaultMinVersion="1.3"><bt:Set Name="Mailbox"/></bt:Sets></Requirements>
    {cmd(False)}
    <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides/1.1" xsi:type="VersionOverridesV1_1">
      <Requirements><bt:Sets DefaultMinVersion="1.5"><bt:Set Name="Mailbox"/></bt:Sets></Requirements>
      {cmd(True)}
    </VersionOverrides>
  </VersionOverrides>
</OfficeApp>
'''
open(f"{D}/manifest.xml", "w", encoding="utf-8").write(manifest)
print("built", D, "host", HOST)
