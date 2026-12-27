# PL Tools Release Process

The source is public in this repository, and signed installers are published on its GitHub Releases.

Since 1.5.6, `Check for Updates` and the daily update check query this repository's releases (`https://github.com/KwangBeomPark/03_vba_PPT_Addin`, set by `cUPDATE_OWNER` and `cUPDATE_REPOSITORY` in `src/vba/Mod08_Update.bas`). Versions 1.5.5 and earlier query `KwangBeomPark/PLToolsPPTAddin-Releases`, which no longer exists, so they never see a newer release: users on those versions must install 1.5.6 or later once by hand. The `v1.5.5` release in this repository predates the move and carries only the installer `App03_PLToolsPPTAddin_Setup_v1_5_5.exe`; from 1.5.6 on, a release without `PLToolsPPTAddin-v<version>.ppam` makes Check for Updates report that the release does not contain the add-in file. The release rules below describe this update channel's asset contract.

## Release contract

Every production release must satisfy all of these rules:

1. Use a three-part tag such as `v1.3.0`.
2. Set `PL_TOOLS_VERSION` in `src/vba/Mod08_Update.bas` to the same version without the leading `v`.
3. Build and compile the PowerPoint add-in from the matching source commit using `scripts/Build-Addin.ps1`.
4. Digitally sign the VBA project using the approved code-signing certificate.
5. Preserve existing release files. Prepare each new version separately; never overwrite or prune signed files as part of packaging.
6. Upload exactly four assets: the three update-channel files `PLToolsPPTAddin-v<version>.ppam`, `build-manifest.v<version>.json` and `SHA256SUMS.v<version>.txt`, and the signed installer `App03_PLToolsPPTAddin_Setup_v<x_y_z>.exe` (see Installer below; `SHA256SUMS` does not cover it, so its SHA-256 goes in the release notes). The update client only looks for the `.ppam`; the installer is for first installs and for users on 1.5.5 or earlier, whose update check cannot see this repository. PPTM files are local inputs, not public release assets.
7. Create a draft, verify its four uploaded assets, then publish it as a full release. Keep failed or incomplete uploads as drafts.
8. Include the source commit SHA and user-facing changes in the release notes.

The update client rejects tags that are not `vMAJOR.MINOR.PATCH`, unexpected asset names or URLs, missing asset sizes, missing SHA-256 digests, and downloads whose size or digest does not match GitHub's release metadata.

## Pre-release verification

1. Run `powershell -ExecutionPolicy Bypass -File scripts\Test-StaticChecks.ps1`.
2. Import every module listed in the README, including `Mod08_Update.bas`.
3. Run `Debug > Compile VBAProject` in PowerPoint.
4. Test the add-in buttons in PowerPoint, including `Developer > Check for Updates`.
5. Confirm every ribbon icon actually renders. An invalid `imageMso` fails silently as a blank
   icon, and the static checks can only prove the value is well-formed, not that it exists.
   `Test-StaticChecks.ps1` prints the full `imageMso` inventory for this walkthrough. Drop the
   `Send via Notes`, `Apply Font`, `Settings`, `Add Title` and `Table Settings` menus so the child icons are
   rendered too.
6. Confirm the version constant, release tag, and asset filename match exactly, and that the
   update channel repository exists and is public: `gh repo view KwangBeomPark/03_vba_PPT_Addin --json visibility`
   must answer `PUBLIC`. The static checks pin the name but cannot see GitHub; 1.5.5 and earlier
   pointed at a repository that no longer exists.
7. Confirm the VBA signature is valid after the final `.ppam` file is saved.
8. Press at least one new or changed ribbon button through the real ribbon, not with
   `Application.Run`: `python scripts\test_badge_ribbon_live.py --ppam <signed ppam>` does this
   for `Add Badge`. In 1.5.4 every test ran the macro directly and passed while the ribbon
   button (an `idQ` control) never called its VBA callback.

## Staging and packaging

PowerPoint cannot open a `.ppam` for editing (`Presentations.Open` refuses add-in files), so a staged PPAM can be signed but never saved. Sign the PPTM instead:

1. Open `release/PLToolsPPTAddin_v<x_y_z>.pptm` in PowerPoint, run `Debug > Compile VBAProject`, then `Tools > Digital Signature` with the Certum code-signing certificate, and save. With SimplySign Desktop, use the **CSP** driver for VBA signing.
2. Confirm the signature: the saved PPTM must contain `ppt/vbaProjectSignature*.bin` parts, and PowerPoint must report `Presentation.VBASigned = True` for it. A larger file size is not evidence.
3. Run `scripts/Package-SignedAddin.ps1 -StageOnly -Version v<x_y_z> -SourcePptmPath release\PLToolsPPTAddin_v<x_y_z>.pptm`. It only switches the package content type to add-in and copies `vbaProject.bin` and the signature parts unchanged, into a unique `build/addin-stage-*` directory; existing `release/` files are not modified.
4. Check that the staged PPAM's `vbaProject.bin` and every signature part are byte-identical to the signed PPTM (only `[Content_Types].xml` may differ). Do not modify its ZIP container after this step. Then obtain its SHA-256 and explicitly attest those exact bytes:

```powershell
$finalPpam = '<final PPAM path verified in PowerPoint>'
$verifiedHash = (Get-FileHash -LiteralPath $finalPpam -Algorithm SHA256).Hash
powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts\Package-SignedAddin.ps1 `
  -PackageOnly -Version v1_7_1 -SignedPpamPath $finalPpam -OfficeVerifiedSha256 $verifiedHash
if ($LASTEXITCODE -ne 0) { throw 'Packaging failed; existing official files must be preserved.' }
```

The script inspects the add-in content type and known VBA signature parts, copies the exact attested bytes, and generates a checksum list covering the PPAM and manifest. It does **not** cryptographically validate VBA signatures. The manifest explicitly records user attestation and `cryptographically_verified_by_script=false`. It cannot infer the binary's source commit/version: `source.commit=null`, both source verification fields are false, and `remaining_publication_gates` records the unresolved provenance. Establish the matching reviewed clean source commit and verify its version before any publication. Existing differing PPAM or metadata prevents promotion of the entire candidate set; use a new version. Overwrite and user AddIns installation switches are rejected.

Run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts\Test-ReleasePackaging.ps1` for isolated neutral-fixture tests. These tests prove packaging protections; they do not prove Office behavior or signature validity.

## Publishing example

Publication is a separate user action. Run this only after the final Office verification and successful packaging. Name the repository explicitly, and never use `--clobber`. The release notes must identify the source commit in this repository and verified user-facing changes. GitHub's generated source archives are separate from uploaded assets.

```powershell
$ErrorActionPreference = 'Stop'
$version = '1.7.1'
$tag = 'v' + $version
$repo = 'KwangBeomPark/03_vba_PPT_Addin'
$installer = 'App03_PLToolsPPTAddin_Setup_v' + $version.Replace('.', '_') + '.exe'
$names = @("PLToolsPPTAddin-v$version.ppam", "build-manifest.v$version.json", "SHA256SUMS.v$version.txt", $installer)
$localPath = @{}
foreach ($name in $names) {
  $folder = if ($name -ceq $installer) { 'build\installer' } else { 'release' }
  $localPath[$name] = (Get-Item -LiteralPath (Join-Path $folder $name)).FullName
}
$assets = @($names | ForEach-Object { $localPath[$_] })
gh release create $tag @assets --repo $repo --draft --title "PL Tools PowerPoint Add-in $tag" --notes-file "scratch\release_notes_$tag.md"
if ($LASTEXITCODE -ne 0) { throw 'Draft creation failed. Inspect the draft; do not overwrite or publish it.' }

$draftText = gh release view $tag --repo $repo --json tagName,isDraft,isPrerelease,assets
if ($LASTEXITCODE -ne 0) { throw 'Cannot inspect draft.' }
$draft = $draftText | ConvertFrom-Json
if ($draft.tagName -cne $tag -or -not $draft.isDraft -or $draft.isPrerelease -or @($draft.assets).Count -ne 4) { throw 'Unexpected draft identity/state/asset count.' }
foreach ($asset in $draft.assets) {
  if ($asset.name -cnotin $names -or $asset.state -cne 'uploaded') { throw 'Unexpected or incomplete asset.' }
  $local = Get-Item -LiteralPath $localPath[$asset.name]
  $digest = 'sha256:' + (Get-FileHash -LiteralPath $local.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
  if ($asset.size -ne $local.Length -or $asset.digest -cne $digest) { throw 'Uploaded size or digest mismatch.' }
}

# Download all selected assets to a unique inspection directory; inspect exact names and bytes.
$verifyDir = Join-Path 'build' ('publication-check-' + [guid]::NewGuid().ToString('N'))
gh release download $tag --repo $repo --dir $verifyDir
if ($LASTEXITCODE -ne 0) { throw 'Draft download failed; keep it as a draft.' }
$downloads = @(Get-ChildItem -LiteralPath $verifyDir -File)
if ($downloads.Count -ne 4) { throw 'Downloaded asset count is not four.' }
foreach ($file in $downloads) {
  if ($file.Name -cnotin $names -or (Get-FileHash -LiteralPath $file.FullName).Hash -cne (Get-FileHash -LiteralPath $localPath[$file.Name]).Hash) { throw 'Downloaded names or bytes differ.' }
}
# Verify the downloaded final PPAM's VBA signature in PowerPoint before the next command.
# Stop here if Office verification fails or has not been performed.
```

After the downloaded PPAM has passed Office verification, run the publication action separately:

```powershell
gh release edit $tag --repo $repo --draft=false --latest
if ($LASTEXITCODE -ne 0) { throw 'Publication failed; inspect the existing release without replacing assets.' }
gh release view $tag --repo $repo --json tagName,isDraft,isPrerelease,assets
if ($LASTEXITCODE -ne 0) { throw 'Post-publication verification unavailable.' }
```

Confirm the published tag, full-release state, exact four asset names, upload state, sizes, and SHA-256 digests still match the verified draft. Keep the downloaded inspection files for review. This procedure is not an automated publisher; missing assets or failed verification require inspection before any publication action.

Do not upload source archives, credentials, internal configuration, unsigned builds, or real presentation files. The add-in downloads and verifies an update but never installs or executes it automatically.

## Installer

`installer/setup.iss` wraps the packaged, signed `release/PLToolsPPTAddin-v<version>.ppam` in a per-user Inno Setup installer. The packaged name keeps the dotted `-v<version>` form because Check for Updates looks for exactly that asset name; the installer and the installed file use `_v<x_y_z>`:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\Build-Installer.ps1
```

`Build-Installer.ps1` runs ISCC with the `plsign` sign tool (`signtool` with the Certum certificate and a DigiCert timestamp) and checks the result. Signing must happen inside ISCC (`SignTool=plsign`, `SignedUninstaller=yes`): that also signs the uninstaller and the setup engine copy Setup extracts to `%TEMP%\is-*.tmp`. Signing only the finished EXE afterwards leaves that copy unsigned, and with Smart App Control on, Windows stops Setup with "Error 4551: An Application Control policy has blocked this file" (this happened to the first 1.5.1 installer).

The output is `build/installer/App03_PLToolsPPTAddin_Setup_v<x_y_z>.exe` (for example `..._Setup_v1_5_1.exe`). It installs `%APPDATA%\Microsoft\AddIns\App03_PLToolsPPTAddin_v<x_y_z>.ppam` and registers `HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\App03_PLToolsPPTAddin_v<x_y_z>` (`Path`, `AutoLoad=1`); the `App03` prefix lets the internal Excel installer find the installed version, and that installer runs this setup from the app share (since 1.5.3), so the version shows in the file name and in PowerPoint's Add-ins list (underscores, because PowerPoint mis-parses add-in names with extra dots). After the new file and registration are confirmed, it deletes the other versions' `PLToolsPPTAddin_v<x_y_z>.ppam` files and registrations 1.5.0's fixed-name `PLToolsPPTAddin.ppam`, and every other `App03*.ppam` file and `App03*` registration (older copies the Excel installer placed), so they leave the Add-ins list and only one PL Tools ribbon loads, refuses to run while PowerPoint is open, and writes no company settings. The installer and its Apps-list entry use `assets/icons/PLToolsPPTAddin.ico` (16-256 px; regenerate with `python scripts/make_installer_icon.py assets/icons`). The installer's Authenticode signature is separate from the VBA signature inside the PPAM. Before publishing, run the installer once on a PC with Smart App Control on and confirm Setup reaches its first page.
