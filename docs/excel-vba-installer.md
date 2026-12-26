# Installer Registry Contract for PL Tools

PL Tools reads its settings only from the per-user registry location below. Any installer that prepares a user's PC (for example the separate Excel add-in installer used for company deployment) writes these values. Users can also set them in the add-in (PL Tools tab menus and the Developer tab), which writes the same keys.

Do not put a real SMTP server, company domain, or recipient list in this public repository. Keep them in the internal installer.

## Where the values live

```text
HKEY_CURRENT_USER\Software\VB and VBA Program Settings\PL_Suite\App_PPT
```

Every PowerPoint value lives in `App_PPT`, PowerPoint's own section, so it can be installed and configured on its own. Other PL Suite apps (the Excel add-in, say) keep their own values elsewhere, even for the same font or SMTP server.

From VBA, write them with `SaveSetting "PL_Suite", "<section>", "<key>", <value>`.

| Key | Section | Written by the installer | Purpose |
| --- | --- | --- | --- |
| `SMTPServer` | `App_PPT` | Yes | SMTP server address |
| `SMTPPort` | `App_PPT` | Yes | SMTP server port (1-65535) |
| `EmailDomain` | `App_PPT` | Yes | Domain combined with the Windows user name, for example `@example.com` |
| `KoreanFont` | `App_PPT` | Yes | Font for East Asian (Korean, Chinese, Japanese) text; shown as "Asian Font" in Apply Font > Font Settings |
| `EnglishFont` | `App_PPT` | Yes | Font for English text and numbers |
| `SecurityStampDefault` | `App_PPT` | Optional | Company default for the slide stamp text |
| `SecurityStampText`, `StampColor`, `SkipFirstSlides`, `DividerTop`, `DividerWeight`, `DividerColor`, `TitleFontSize`, `RedHighlightColor`, `PageNumberFormat`, `TableLineColor`, `TableLineWeight`, `BadgeFillColor`, `BadgeSize`, `BadgeStyle` | `App_PPT` | No | Preferences set in the add-in's PL Tools tab menus (Add Title > Title Settings and Stamp Settings; Table Settings: Line Color, Line Weight, Highlight Color; Badge Settings; Page Numbers: Skip First, Format) |
| `CommonImported` | `App_PPT` | No | Set by the add-in after its one-time copy of the old `Common` values |

Rules:

- Write only `PL_Suite`. Do not write the old `PLToolsPPTAddin\Settings` key. PL Tools moves any values left there to `PL_Suite` once at start-up (without overwriting existing `PL_Suite` values) and then deletes the old key.
- Write PowerPoint's values to `App_PPT`, not `Common`. Since 1.5.2 PowerPoint reads `Common` only once, on its first start, to copy values a PC already had there into `App_PPT` (existing `App_PPT` values win, and `Common` is left as it is); after that, `Common` no longer affects PowerPoint.
- The sender email is not stored. PowerPoint builds it as `LCase(Windows USERNAME) + EmailDomain`.
- There is no registry schema version and no setup `.bat` search; PL Tools does not check either.
- Store no password or authentication token. Confirm the allowed sending method with IT/security before using the SMTP settings.

## Registering the add-in

Copy the signed `.ppam` to `%APPDATA%\Microsoft\AddIns`, then register it through PowerPoint with late binding (no object-library reference needed):

```vb
Set pptAddIn = pptApp.AddIns.Add(addInPath)   ' only creates the AddIn object
pptAddIn.Loaded = -1                          ' -1 = msoTrue
pptAddIn.Registered = -1                      ' persist in the registry
pptAddIn.AutoLoad = -1                        ' load on every PowerPoint start
```

Read `Loaded`, `Registered`, and `AutoLoad` back afterwards to confirm the registration. See Microsoft Learn: [AddIns.Add](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.addins.add), [AddIn.Registered](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.addin.registered), [AddIn.Loaded](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.addin.loaded), and [AddIn.AutoLoad](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.addin.autoload).
