# ECC desktop source baseline

The parent tree preserves Classic. This subdirectory contains the eccV1.5 desktop host source. Source.txt lists the explicitly selected inputs. The desktop and release copies use identical process identity and ownership checks. Run Tools/Test-PreviousMinecraftLaunch.ps1 in Windows PowerShell to check restart protection with disposable processes.

Run inside eccV1.5 so global.json selects the same .NET SDK 10.0.405 as both workflow jobs. Check the selected SDK with dotnet --version. Update the SDK pin and workflow together when reviewing a new compiler.

On Windows x64 with that SDK, PowerShell 7 and Node.js installed, run from this directory:

    pwsh -NoProfile -File Tools/Test-EccSourceCheckout.ps1

For an offline build, supply -SdkArchive with the matching WebView2 SDK nupkg from a trusted cache. The script verifies SHA-512 and bundled notices, builds the host into an isolated obj folder, compares release identities and runs offline discovery fixtures. Desktop/Ecc.Version.props defines the semantic version. eccV1.5 is the marketing name. Version metadata does not authorize installation.

This reproduces the host build, not a redistributable game server bundle. The existing private preview builder requires additional local artwork, game catalogs, hardware libraries and prerequisites. Do not publish these or substitute operational Config files. Resolve licensing, obtain clean inputs and review packaging separately. Keep private credentials, profiling data, runtime directories and user profiles out of Git. Add new source files explicitly after review, as untracked paths are ignored by default.

## Windows update candidates

Run Tools/Build-EccUpdate.ps1 with an empty -OutputDirectory and optional -SdkArchive. The builder produces only unsigned candidates. The former signing switch has been retired. The ZIP contains an application overlay for an existing compatible portable installation. It excludes game data, user settings, runtimes and test files. Use numeric X.Y.Z for Stable and X.Y.Z-beta.N for Beta. A release tag must be v followed by the exact version. Release assets share the basename ECC-{version}-win-x64 and require .zip, .json and .json.sig. The signature covers the exact UTF-8 manifest bytes using RSA SHA-256 PKCS#1 v1.5. Keep the public SPKI PEM at Desktop/Host/Ecc.UpdatePublicKey.pem. With no enrolled key, ordinary builds run but cannot accept an update.

Require a pull request and passing build on development and main. Restrict ecc-signing to main and require manual approval from the repository owner. The solo owner can approve their own dispatch. Automated builds have no signing access. The isolated build job creates the unsigned candidate without access to the signing key. For a manually requested signed candidate on main, a separate signing job waits for ecc-signing approval before signing the manifest. Store ECC_UPDATE_SIGNING_KEY_PEM only in that environment. Never put the private key in source, packages or ecc-ci. Review the exact revision, workflow, scripts and unsigned candidate before approving the signing job. The workflow never publishes automatically. Publication, trust rotation and installation require separate review.

Startup checks begin after the desktop opens. Stable is the default. Config/EccUpdates.json holds channel and automatic check preferences. Downloads are staged below Requirements/Updates and revalidated on reuse. Signing enrollment, installation and rollback are separate gates.

### Phase 2 acceptance and rotation

The signed manifest requires schema 1, dataSchema 1, minUpdater 1 and win-x64. Desktop/Host/Ecc.UpdateFiles.txt defines the exact application file set. A change to that set requires a compatible transition release before a new layout. ECC-build-receipt.json is CI evidence only. It lists the source revision when running in Actions, version, digest and paths. Do not use it as a trust anchor.

From a trusted source checkout, run Tools/Test-EccUpdatePackage.ps1 -Zip <candidate> -Version <expected> -Channel Stable with the matching .json and .json.sig beside it. This developer check requires the .NET 10 SDK. It compiles the desktop verifier using this checkout's inventory and public keys and never executes candidate code. No developer SDK is needed for in-app checks. Verification does not grant installation or authorize a downgrade.

Enroll only a public key in source. For a planned rotation, add the replacement public key as Desktop/Host/Ecc.UpdateNextPublicKey.pem and list it in Source.txt. Sign that transition build with the existing primary key. After distribution, promote the replacement to primary, remove the secondary entry and sign with the replacement key. Clients that missed the transition require a separately trusted bootstrap. If compromise is suspected, freeze releases and re-establish trust separately. Never approve a new key solely through a compromised signer.

### Desktop update and recovery

The first installation that supports handoff must come from a complete offline package. An overlay cannot retrofit the launcher utilities, external verifier inventory or signing trust into older installations. Development folders are ineligible. Keep the same portable folder and launcher when installing. Avoid starting ECC a second time while the worker runs.

From the local interactive desktop, disable browser sharing, stop game servers, resolve recoveries, stop recording and finish edits and jobs. In Updates choose a verified newer release or verify an offline ZIP with its matching manifest and signature. Review the exact version and approve restart locally. ECC checks again before closing. The worker takes a verified backup in Backups/EccUpdates and the replacement must open the dashboard, load settings and read the complete profile list. The updater records outcomes in Backups/EccUpdates/History.jsonl. Previous updater backups and Requirements/Updates staging are excluded from recursive backups.

If startup is interrupted, first confirm the worker and ECC have exited. From the portable folder use Windows PowerShell to run the following local script. Do not remove Pending.txt.

    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tools\Recover-EccUpdate.ps1

For a manual rollback after a committed update, use the Updates control or run that script with -Rollback -Version followed by the previous version recorded in Previous.txt beside the newest Committed.txt. Manual rollback restores application files while retaining subsequent user settings and profiles. Failed installation recovery restores the verified snapshot. Leave ECC closed if verification fails. Never use the developer signing folder as an update source.

## Preparing a release for review

The repository LICENSE applies to original ECC code and documentation. Keep third-party material under its own notices. Start.bat at the repository root launches Classic. Test updates from the installed eccV1.5 desktop launcher. Stable is the default. To test the next published beta from Beta 1, opt into Beta on a disposable installation. The installed version manages the first upgrade. Stop recording and browser sharing before confirming the restart. Startup can download verified assets automatically. Installation requires confirmation and stopped servers.

Request signing when manually dispatching the workflow on a reviewed revision of main after checking the ecc-signing environment reviewers, branch restrictions and publisher key match. Download the signed artifact from the separate signing job into a clean local directory. Verify from a trusted checkout of the same revision with PowerShell 7.4 or newer.

    ./Tools/Prepare-EccRelease.ps1 -ArtifactDirectory <directory> -Revision <full-commit-sha> -Verbose

This command checks the receipt, signature, package inventory and version offline. The receipt is a cross-check. Confirm the workflow revision independently. Only after authorization to upload a draft, add -CreateDraft with GitHub CLI authenticated. This targets darkjesusmn/Etherium-Command-Center and uploads only the ZIP, manifest and detached signature. It never publishes. Verify the target revision, tag, prerelease flag, notes and assets. A draft is invisible to the update feed. Publication and testing a published build require separate approval. A developer tool, Git or GitHub account is unnecessary on client machines.
