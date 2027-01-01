$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
if (-not ('Ecc.Diagnostics' -as [type])) { Import-Module (Join-Path $PSScriptRoot 'Diagnostics.psm1') }
# =============================================================================
# ProfileManager.psm1  -  Game profile auto-generation, loading & safety checks
# PowerShell 5.1 compatible. No external dependencies.
# =============================================================================


# -----------------------------------------------------------------------------
#  SAFETY RULES  -  enforced at profile load AND command add time
# -----------------------------------------------------------------------------
# NOTE: 'player' is intentionally NOT in this list.
# The word 'players' (list online players) is a safe, read-only status command.
# We only block targeting commands that act ON a specific player.
$script:ForbiddenKeywords    = @('kick','ban','tp','teleport','op','deop',
                                  'whitelist','give','take','pardon','unban')
$script:ForbiddenPlaceholder = '\{player\}'

function _GetWindowsLocalLowPath {
    try {
        $localAppData = [Environment]::GetFolderPath('LocalApplicationData')
        if (-not [string]::IsNullOrWhiteSpace($localAppData)) {
            $appDataRoot = Split-Path -Parent $localAppData
            if (-not [string]::IsNullOrWhiteSpace($appDataRoot)) {
                return (Join-Path $appDataRoot 'LocalLow')
            }
        }
    } catch { }

    if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) {
        return (Join-Path $env:USERPROFILE 'AppData\LocalLow')
    }

    return ''
}

# -----------------------------------------------------------------------------
#  BUILT-IN GAME TEMPLATES
#
#  Fields reference:
#    Prefix          - short Discord command prefix (e.g. PZ, MC, HY)
#    StopMethod      - processKill | processName | stdin
#                        processKill  = kill the launcher PID + full child tree
#                        processName  = kill all processes matching ProcessName
#                        stdin        = send StdinStopCommand then wait/kill
#    ProcessName     - name of the real game process (used by processName stop
#                      and the fallback PID-tracker in ServerManager)
#    StdinStop       - command sent to stdin when StopMethod = stdin
#    SaveMethod      - none | stdin | http
#    StdinSave       - command sent to stdin for save
#    SaveWaitSeconds - seconds to wait after save before kill
#    RconPort        - default RCON port (0 = not supported)
#    RconPassword    - always blank; user fills via GUI
#    ExeHints        - ordered list of filenames to look for as the launcher
#    MinRamGB        - JVM -Xms value (Java games only)
#    MaxRamGB        - JVM -Xmx value (Java games only)
#    ExtraCommands   - hashtable of additional Discord commands beyond the
#                      four base ones (start/stop/restart/status)
#
#  Every game template MUST have at least:
#    save    - trigger a world save
#    players - list online players (read-only, always safe)
#
#  Games that support RCON should expose players via RCON where possible.
#  Games without RCON use SendCommand (stdin) or Status fallbacks.
# -----------------------------------------------------------------------------
$script:KnownGames = @{

    # -------------------------------------------------------------------------
    #  PROJECT ZOMBOID
    #  - Launched via StartServer64.bat (cmd.exe /c wrapper)
    #  - The real game process is ZuluPlatformx64Architecture
    #  - StopMethod = processKill kills the cmd wrapper and its child tree,
    #    which includes the Zulu JVM.  processName is unreliable here because
    #    multiple Java-based games on the same machine could share a JVM name.
    #  - Save is sent over stdin before the kill.
    #  - RCON is available on port 27015 (Steam RCON protocol).
    # -------------------------------------------------------------------------
    'ProjectZomboid' = @{
        Prefix          = 'PZ'
        StopMethod      = 'processKill'
        ProcessName     = 'ZuluPlatformx64Architecture'
        StdinStop       = ''
        SaveMethod      = 'stdin'
        StdinSave       = 'save'
        SaveWaitSeconds = 20
        RconPort        = 27015
        RconPassword    = ''
        ConfigRoot      = '%USERPROFILE%\Zomboid\Server'
        # PZ log structure (confirmed from live server logs):
        #
        #   %USERPROFILE%\Zomboid\Logs\
        #       <YYYY-MM-DD_HH-MM>\              <- one subfolder per server session
        #           <date>_DebugLog-server.txt    <- startup, save, crash, world events  ** PRIMARY **
        #           <date>_user.txt               <- player join, disconnect, auth fail  ** PRIMARY **
        #           <date>_chat.txt               <- chat messages and faction events
        #           <date>_cmd.txt                <- admin commands run on the server
        #           <date>_pvp.txt                <- combat and safety zone events
        #           <date>_PerkLog.txt            <- player skill snapshot on login
        #           <date>_ClientActionLog.txt    <- per-player vehicle/item actions (too noisy)
        #
        # LogStrategy = 'PZSessionFolder':
        #   The log reader finds %USERPROFILE%\Zomboid\Logs, gets the newest subfolder
        #   (subfolders are named by date so sort descending = newest first), then tails
        #   *_DebugLog-server.txt AND *_user.txt from inside that folder.
        #   When a new session starts the folder name changes; the reader must reopen.
        #   The install folder Logs\ only contains useless Steam overlay logs - ignore it.
        LogStrategy        = 'PZSessionFolder'
        ServerLogRoot      = ''   # populated at profile-gen time: %USERPROFILE%\Zomboid\Logs
        ServerLogSubDir    = ''   # not fixed - reader resolves newest session subfolder
        ServerLogFile      = ''   # not fixed - reader uses wildcard patterns below
        ServerLogFileDebug = '*_DebugLog-server.txt'
        ServerLogFileUser  = '*_user.txt'
        ServerLogFileChat  = '*_chat.txt'
        ExeHints        = @(
            'StartServer64.bat',
            'StartServer64_nosteam.bat',
            'StartServer32.bat',
            'ProjectZomboidServer.bat',
            'start-server.bat'
        )
        MinRamGB        = $null
        MaxRamGB        = $null
        StartupTimeoutSeconds = 600
        ExtraCommands   = @{
            save    = @{ Type = 'SendCommand'; Command = 'save'    }
            players = @{ Type = 'SendCommand'; Command = 'players' }
        }
    }

    # -------------------------------------------------------------------------
    #  HYTALE
    #  - Pre-release / private beta server. Launcher is a JAR file.
    #  - No RCON protocol; all control is via stdin.
    #  - Requires AOT cache and asset zip passed via launch args.
    # -------------------------------------------------------------------------
    'Hytale' = @{
        Prefix          = 'HY'
        StopMethod      = 'stdin'
        ProcessName     = 'java'

        # stdin control
        StdinStop       = 'stop'
        SaveMethod      = 'none'
        StdinSave       = ''
        SaveWaitSeconds = 0

        # No RCON
        RconPort        = 0
        RconPassword    = ''

        # Logging
        LogStrategy     = 'NewestFile'
        ServerLogSubDir = 'logs'
        ServerLogFile   = '*_server.log'

        # Executable + memory
        ExeHints        = @('HytaleServer.jar')
        Executable      = 'HytaleServer.jar'
        MinRamGB        = $null
        MaxRamGB        = $null

        # NEW REQUIRED FIELDS
        AOTCache        = 'HytaleServer.aot'
        AssetFile       = 'Assets.zip'

        # Extra commands
        ExtraCommands   = @{
            players = @{ Type = 'SendCommand'; Command = 'who'    }
        }
    }

    # -------------------------------------------------------------------------
    #  MINECRAFT  (Vanilla / Paper / Purpur / Spigot / Forge / NeoForge / Fabric)
    #  - Usually launched as a JAR directly via java.exe.
    #  - ECC can also launch a profile with Executable = java or java.exe when
    #    the pack expects a direct Java command line instead of a jar target.
    #  - stdin stop ('stop') is clean and saves the world automatically.
    #  - Explicit save-all before stop is still sent for safety.
    #  - RCON on 25575 is standard; players/list routed via RCON.
    # -------------------------------------------------------------------------
    'Minecraft' = @{
        Prefix          = 'MC'
        StopMethod      = 'stdin'
        ProcessName     = 'java'
        StdinStop       = 'stop'
        SaveMethod      = 'stdin'
        StdinSave       = 'save-all'
        SaveWaitSeconds = 15
        RconPort        = 25575
        RconPassword    = ''
        ServerLogSubDir = 'logs'
        ServerLogFile   = 'latest.log'
        ExeHints        = @(
            'server.jar',
            'minecraft_server*.jar',
            'fabric-server*.jar',
            'fabric*.jar',
            'forge*.jar',
            'neoforge*.jar',
            'paper*.jar',
            'spigot*.jar',
            'purpur*.jar',
            'java.exe'
        )
        MinRamGB        = $null
        MaxRamGB        = $null
        ExtraCommands   = @{
            save    = @{ Type = 'SendCommand'; Command = 'save-all' }
            players = @{ Type = 'Rcon';        Command = 'list'     }
        }
    }

    # -------------------------------------------------------------------------
    #  PALWORLD (2026 Modern Profile)
    #  - Launches via PalServer.exe (UE5 dedicated server)
    #  - REST API required for save/status/players/info
    #  - REST password auto-loaded from PalWorldSettings.ini (RESTAPIKey)
    #  - Stop = processKill (no stdin pipe)
    # -------------------------------------------------------------------------
    'Palworld' = @{
        Prefix          = 'PW'

        # --- PROCESS / EXECUTABLE ---
        Executable      = 'PalServer.exe'
        ProcessName     = 'PalServer-Win64-Shipping'
        FolderPath      = ''

        # LaunchArgs are UI‑generated; this is only a fallback
        LaunchArgs      = '-port=8211 -players=32 -useperfthreads -NoAsyncLoadingThread -UseMultithreadForDS -restapiport=8212'

        # --- REST API (AUTO‑LOADED FROM INI) ---
        RestEnabled     = $true
        RestHost        = '127.0.0.1'
        RestPort        = 8212
        RestPassword    = ''          # Manager fills this from INI: RESTAPIKey=
        RestProtocol    = 'http'

        # --- STOP / SAVE BEHAVIOR ---
        StopMethod      = 'processKill'
        SaveMethod      = 'rest'
        SaveWaitSeconds = 10

        # --- LOGGING ---
        LogStrategy     = 'NewestFile'
        ServerLogSubDir = 'Pal\Saved\Logs'
        ServerLogFile   = '*.log'

        # --- RCON (OPTIONAL FALLBACK) ---
        RconHost        = '127.0.0.1'
        RconPort        = 25575
        RconPassword    = ''          # Auto-loaded from INI if present

        # --- RAM LIMITS ---
        MinRamGB        = $null
        MaxRamGB        = $null

        # --- REST COMMANDS ---
        ExtraCommands   = @{
            save    = @{ Type = 'Rest'; Endpoint = '/v1/api/save';        Method = 'POST' }
            players = @{ Type = 'Rest'; Endpoint = '/v1/api/players';     Method = 'GET'  }
            info    = @{ Type = 'Rest'; Endpoint = '/v1/api/server/info'; Method = 'GET'  }
            status  = @{ Type = 'Rest'; Endpoint = '/v1/api/server/state';Method = 'GET'  }
        }

        # --- EXECUTABLE HINTS ---
        ExeHints = @(
            'PalServer.exe',
            'PalServer-Win64-Shipping.exe',
            'PalServer-Win64-Test-Cmd.exe'
        )
    }

    # -------------------------------------------------------------------------
    #  7 DAYS TO DIE  (Alpha 21 / 1.x dedicated server)
    #
    #  Launch details:
    #    - 7DaysToDieServer.exe is launched directly with -dedicated and a
    #      -configfile pointing at serverconfig.xml in the install folder.
    #    - RedirectStandardInput is enabled so stdin commands work correctly.
    #    - The Unity engine writes timestamped logs to the install folder root:
    #      output_log_dedi__YYYY-MM-DD__HH-MM-SS.txt
    #    - ServerManager expands the $LOGFILE token in LaunchArgs at launch time.
    #    - SteamAppId 251570 is injected into the process environment.
    #
    #  Stop / Save:
    #    - StopMethod = 'stdin' sends 'shutdown' to the console, waits 25s,
    #      then force-kills if needed.  processKill alone can corrupt saves.
    #    - SaveMethod = 'stdin' sends 'saveworld' before the stop sequence.
    #      On large worlds this can take several seconds - hence 25s wait.
    #
    #  Telnet (preferred for save/players/version commands):
    #    - 7DTD uses its own plain-text Telnet protocol on port 8081.
    #      Our Invoke-RconCommand speaks Source RCON (binary), which is
    #      incompatible.  Use Type = 'Telnet' for all console commands.
    #    - Enable in serverconfig.xml:
    #        <property name="TelnetEnabled"  value="true"/>
    #        <property name="TelnetPort"     value="8081"/>
    #        <property name="TelnetPassword" value="yourpassword"/>
    #    - TelnetPassword must not be empty - the server rejects passwordless
    #      connections when TelnetEnabled is true.
    #
    #  Log strategy:
    #    - LogStrategy = 'NewestFile' - log filename is timestamped each run.
    #      GUI tails the newest output_log_dedi__*.txt automatically.
    # -------------------------------------------------------------------------
    '7DaysToDie' = @{
        Prefix          = 'DZ'

        # --- PROCESS / EXECUTABLE ---
        Executable      = '7DaysToDieServer.exe'
        ProcessName     = '7DaysToDieServer'
        HideConsoleWindow = $true
        FolderPath      = ''

        # $LOGFILE is expanded at launch time to a timestamped filename.
        # -dedicated MUST be last per the official startserver.bat.
        LaunchArgs      = '-logfile "$LOGFILE" -quit -batchmode -nographics -configfile=serverconfig.xml -dedicated'

        # SteamAppId injected into process environment before launch
        SteamAppId      = '251570'

        # --- STOP / SAVE BEHAVIOR ---
        StopMethod       = 'stdin'
        StdinStopCommand = 'shutdown'
        SaveMethod       = 'stdin'
        StdinSaveCommand = 'saveworld'
        SaveWaitSeconds  = 25

        # --- RCON (NOT SUPPORTED - 7DTD uses Telnet, not Source RCON) ---
        RconHost        = '127.0.0.1'
        RconPort        = 0
        RconPassword    = ''

        # --- TELNET ---
        TelnetHost      = '127.0.0.1'
        TelnetPort      = 8081
        TelnetPassword  = ''   # must match TelnetPassword in serverconfig.xml

        # --- LOGGING ---
        LogStrategy     = 'NewestFile'
        ServerLogSubDir = ''
        ServerLogFile   = 'output_log_dedi__*.txt'

        # --- RAM (display only for .exe servers) ---
        MinRamGB        = $null
        MaxRamGB        = $null

        # --- EXECUTABLE HINTS ---
        ExeHints        = @(
            '7DaysToDieServer.exe',
            'startserver.bat',
            'startdedicated.bat',
            'start.bat'
        )

        # --- EXTRA COMMANDS ---
        # All routed via Telnet - much more reliable than stdin on 7DTD.
        ExtraCommands   = @{
            save    = @{ Type = 'Telnet'; Command = 'saveworld'   }
            players = @{ Type = 'Telnet'; Command = 'listplayers' }
            version = @{ Type = 'Telnet'; Command = 'version'     }
        }
    }

    # -------------------------------------------------------------------------
    #  SINGLE PLAYER TARKOV (SPT / TUSHANKA)
    #  - SPT.Server.exe is installed under SPT_Runtime.
    #  - The server has no ECC command protocol; process control is used.
    #  - ECC reads the server's Logs directory using the newest log file.
    # -------------------------------------------------------------------------
    'SPT' = @{
        Prefix          = 'SPT'
        StopMethod      = 'processKill'
        ProcessName     = 'SPT.Server'
        SaveMethod      = 'none'
        SaveWaitSeconds = 10
        LogStrategy     = 'NewestFile'
        ServerLogSubDir = 'SPT_Runtime\user\logs\spt'
        ServerLogFile   = '*.log'
        ExeHints        = @('SPT.Server.lnk', 'SPT_Runtime\SPT.Server.exe', 'SPT.Server.exe')
        ExtraCommands   = @{
            save    = @{ Type = 'Status'; Command = '' }
            players = @{ Type = 'Status'; Command = '' }
        }
    }

    # -------------------------------------------------------------------------
    #  VALHEIM
    #  - Launched via valheim_server.exe or a bat wrapper.
    #  - No RCON support in vanilla; process kill is the only stop method.
    #  - The game auto-saves on a timer; no explicit save command available.
    #  - Players: no native command; Status fallback reports running state.
    # -------------------------------------------------------------------------
    'Valheim' = @{
        Prefix          = 'VH'
        StopMethod      = 'ProcessKill'
        ProcessName     = 'valheim_server'
        SaveMethod      = 'none'
        SaveWaitSeconds = 15

        LogStrategy     = 'SingleFile'
        ServerLogSubDir = ''
        ServerLogFile   = 'valheim_output.log'

        ExeHints        = @(
            'valheim_server.exe',
            'start_headless_server.bat',
            'start_server.bat'
        )

        ExtraCommands   = @{
            save    = @{ Type = 'Status'; Command = '' }
            players = @{ Type = 'Status'; Command = '' }
        }
    }

    # -------------------------------------------------------------------------
    #  TERRARIA  (TShock or vanilla dedicated server)
    #  - Launched via TerrariaServer.exe or a bat.
    #  - stdin 'save' and 'exit' are supported in both vanilla and TShock.
    #  - TShock exposes a REST API but we default to stdin for compatibility.
    #  - 'playing' lists online players in vanilla; TShock uses the same.
    # -------------------------------------------------------------------------
    'Terraria' = @{
        Prefix          = 'TR'
        StopMethod      = 'stdin'
        ProcessName     = 'TerrariaServer'
        StdinStop       = 'exit'
        SaveMethod      = 'stdin'
        StdinSave       = 'save'
        SaveWaitSeconds = 15
        RconPort        = 0
        RconPassword    = ''
        # Vanilla TerrariaServer.exe has no log file - output is stdout only.
        # TShock (the popular server mod) writes to logs\server.log inside the install folder.
        # If running vanilla, ServerLogPath will exist but file won't be created - that is expected.
        ServerLogSubDir = 'logs'
        ServerLogFile   = 'server.log'
        ExeHints        = @(
            'TerrariaServer.exe',
            'TerrariaServer.bat',
            'start-server.bat'
        )
        MinRamGB        = $null
        MaxRamGB        = $null
        ExtraCommands   = @{
            save    = @{ Type = 'SendCommand'; Command = 'save'    }
            players = @{ Type = 'SendCommand'; Command = 'playing' }
        }
    }

    # -------------------------------------------------------------------------
    #  RUST
    #  - Launched via RustDedicated.exe.
    #  - RCON on 28016 (WebSocket RCON - not supported by our TCP RCON client).
    #    We use stdin fallback for save/players.
    #  - Send quit only through the owned console. Never fall back to a kill.
    # -------------------------------------------------------------------------
    'Rust' = @{
        Prefix          = 'RS'
        StopMethod      = 'stdin'
        ProcessName     = 'RustDedicated'
        StdinStop       = 'quit'
        SaveMethod      = 'stdin'
        StdinSave       = 'server.save'
        SaveWaitSeconds = 15
        RconPort        = 0
        RconPassword    = ''
        # Rust does not write a log file by default.
        # The -logFile launch argument tells Unity where to write output.
        # We default LaunchArgs to include -logFile so the file exists after first start.
        # Actual path: <FolderPath>\logs\RustDedicated.log  (created by Unity on start)
        ServerLogSubDir = 'logs'
        ServerLogFile   = 'RustDedicated.log'
        # Default LaunchArgs injects -logFile so logs\RustDedicated.log is created automatically.
        # The GUI pre-populates LaunchArgs with this value when generating a Rust profile.
        DefaultLaunchArgs = '-logFile logs/RustDedicated.log'
        ExeHints        = @(
            'RustDedicated.exe',
            'start_rust.bat',
            'start.bat'
        )
        MinRamGB        = $null
        MaxRamGB        = $null
        ExtraCommands   = @{
            save    = @{ Type = 'SendCommand'; Command = 'server.save'       }
            players = @{ Type = 'SendCommand'; Command = 'playerlist'        }
        }
    }

    # -------------------------------------------------------------------------
    #  ARK: SURVIVAL EVOLVED / ASA
    #  - Launched via ShooterGameServer.exe or ArkAscendedServer.exe.
    #  - RCON on 32330 is standard.
    #  - 'saveworld' and 'listplayers' are valid RCON commands.
    # -------------------------------------------------------------------------
    'Ark' = @{
        Prefix          = 'ARK'
        # No verified automatic shutdown transport for either edition.
        StopMethod      = 'manual'
        ProcessName     = ''
        StdinStop       = ''
        SaveMethod      = 'none'
        StdinSave       = ''
        SaveWaitSeconds = 20
        RconPort        = 32330
        RconPassword    = ''
        ServerLogSubDir = 'ShooterGame\Saved\Logs'
        ServerLogFile   = 'ShooterGame.log'
        ExeHints        = @(
            'ShooterGameServer.exe',
            'ArkAscendedServer.exe',
            'start_ark.bat',
            'start.bat'
        )
        MinRamGB        = $null
        MaxRamGB        = $null
        ExtraCommands   = @{
            save    = @{ Type = 'Rcon'; Command = 'saveworld'   }
            players = @{ Type = 'Rcon'; Command = 'listplayers' }
        }
    }

    # -------------------------------------------------------------------------
    #  SATISFACTORY  (1.0+)
    #
    #  Control method: HTTPS API on the game port (default 7777).
    #  The API uses self-signed TLS and Bearer token auth.
    #
    #  Setup (one-time, in the in-game Server Manager console tab):
    #    server.GenerateAPIToken
    #  Copy the printed token into the profile's SatisfactoryApiToken field
    #  via the GUI Profile Editor, or set it directly in the JSON.
    #
    #  Alternatively, launch the server with:
    #    -ini:Engine:[SystemSettings]:FG.DedicatedServer.AllowInsecureLocalAccess=1
    #  and leave SatisfactoryApiToken blank — local requests will be
    #  accepted without a token.
    #
    #  Save:    API function 'SaveGame'         (Admin privilege)
    #  Status:  API function 'QueryServerState' (no auth needed)
    #  Players: API function 'QueryServerState' returns numConnectedPlayers
    #  Stop:    API function 'Shutdown'         (Admin privilege) clean save+quit
    #
    #  Because the API handles a clean shutdown (including a final save),
    #  StopMethod is 'SatisfactoryApi' which calls Shutdown before any kill.
    #  Named saves require an explicit console request. Leave automatic saves to the game.
    #
    #  Log path:    <InstallFolder>\FactoryGame\Saved\Logs\FactoryGame.log
    #               Relative to the install folder - works on any machine.
    #
    #  Config path: %LOCALAPPDATA%\FactoryGame\Saved\Config\Windows
    #               NOTE: configs are stored in the USER profile, NOT the
    #               install folder. %LOCALAPPDATA% expands at profile-gen time
    #               to the correct path on any machine.
    #
    #  Ports (1.1+):  -Port=7777  -ReliablePort=8888
    #  (Ports 15000 and 15777 are no longer used as of 1.0.)
    # -------------------------------------------------------------------------
    'Satisfactory' = @{
        Prefix          = 'SF'

        # --- PROCESS / EXECUTABLE ---
        Executable      = 'FactoryServer.exe'
        ProcessName     = 'FactoryServer-Win64-Shipping'
        FolderPath      = ''

        # Standard launch args for 1.1+.  -log writes FactoryGame.log.
        # -unattended suppresses interactive prompts on a headless box.
        LaunchArgs      = '-Port=7777 -ReliablePort=8888 -log -unattended'

        # --- SATISFACTORY HTTPS API ---
        SatisfactoryApiHost  = '127.0.0.1'
        SatisfactoryApiPort  = 7777
        # Paste the output of server.GenerateAPIToken here.
        # Leave blank if launching with AllowInsecureLocalAccess=1.
        SatisfactoryApiToken = ''

        # --- STOP / SAVE ---
        StopMethod       = 'SatisfactoryApi'
        StdinStopCommand = ''
        SaveMethod       = 'none'
        StdinSaveCommand = ''
        SaveWaitSeconds  = 20

        # --- RCON (not supported) ---
        RconHost        = '127.0.0.1'
        RconPort        = 0
        RconPassword    = ''

        # --- LOGGING ---
        # FactoryGame.log lives INSIDE the install folder under FactoryGame\Saved\Logs.
        # ServerLogSubDir is relative to FolderPath — New-GameProfile joins them at
        # profile-gen time, so this works correctly on any machine.
        # LogStrategy NewestFile: FactoryGame.log is always the current-session log.
        LogStrategy     = 'NewestFile'
        ServerLogSubDir = 'FactoryGame\Saved\Logs'
        ServerLogFile   = 'FactoryGame.log'

        # --- CONFIG ---
        # On Windows the dedicated server writes its ini files to TWO locations:
        #
        # Primary (confirmed):  %LOCALAPPDATA%\FactoryGame\Saved\Config\Windows
        #   Game.ini, GameUserSettings.ini, Engine.ini live here.
        #   %LOCALAPPDATA% is expanded at profile-gen time by ExpandEnvironmentVariables
        #   so it resolves correctly on every machine automatically.
        #
        # Secondary (install folder):  FactoryGame\Saved\Config\WindowsServer
        #   Only created after first graceful shutdown. May or may not exist.
        #   The GUI Config Editor checks the profile's FolderPath as a fallback
        #   so these files are accessible even without being listed in ConfigRoot.
        #
        # We point ConfigRoot at the primary AppData location since that is where
        # the real settings are. The secondary path is discovered automatically.
        ConfigRoot      = '%LOCALAPPDATA%\FactoryGame\Saved\Config\Windows'

        # --- MEMORY ---
        MinRamGB        = $null
        MaxRamGB        = $null

        # --- EXECUTABLE HINTS ---
        ExeHints        = @(
            'FactoryServer.exe',
            'Start_FactoryServer.bat',
            'start.bat'
        )

        # --- EXTRA COMMANDS ---
        ExtraCommands   = @{
            players = @{ Type = 'SatisfactoryApi'; Function = 'QueryServerState' }
            status  = @{ Type = 'SatisfactoryApi'; Function = 'QueryServerState' }
        }
    }

}

# =============================================================================
#  HELPER: Derive a short prefix from any game name
#  "Project Zomboid" -> "PZ"
#  "7DaysToDie"      -> "7DT" (first char of each word)
#  "Hytale"          -> "HY"
# =============================================================================
function Get-AutoPrefix {
    param([string]$GameName)

    # Strip leading digits/punctuation from each word before taking initials
    # so "7 Days to Die" -> words [Days, to, Die] -> DTD, not 7DT.
    $words = @(($GameName -split '\s+') |
             Where-Object { $_ -ne '' } |
             ForEach-Object { $_ -replace '^[^A-Za-z]+', '' } |
             Where-Object { $_ -ne '' })

    if ($words.Count -ge 2) {
        $letters = ($words | Select-Object -First 4 |
                    ForEach-Object { $_[0].ToString().ToUpper() }) -join ''
        if ($letters.Length -ge 2) { return $letters }
    }

    if ($words.Count -eq 1) {
        $word  = $words[0]
        $upper = ($word.ToCharArray() | Where-Object { [char]::IsUpper($_) }) -join ''
        if ($upper.Length -ge 2) { return $upper.Substring(0, [Math]::Min(3, $upper.Length)) }
        return $word.Substring(0, [Math]::Min(3, $word.Length)).ToUpper()
    }

    # Final fallback: strip non-letters and take first 3
    $clean = ($GameName -replace '[^A-Za-z]', '')
    if ($clean.Length -ge 2) { return $clean.Substring(0, [Math]::Min(3, $clean.Length)).ToUpper() }
    return $GameName.Substring(0, [Math]::Min(3, $GameName.Length)).ToUpper()
}

# =============================================================================
#  HELPER: Detect the best executable / launch file in a folder
# =============================================================================
function _GetRelativeExecutablePath {
    param(
        [string]$BaseFolder,
        [string]$TargetPath
    )

    if ([string]::IsNullOrWhiteSpace($BaseFolder) -or [string]::IsNullOrWhiteSpace($TargetPath)) { return '' }

    try {
        $baseFull = [System.IO.Path]::GetFullPath($BaseFolder).TrimEnd('\')
        $targetFull = [System.IO.Path]::GetFullPath($TargetPath)
        $needle = "$baseFull\"
        if ($targetFull.StartsWith($needle, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $targetFull.Substring($needle.Length)
        }
        if ($targetFull.Equals($baseFull, [System.StringComparison]::OrdinalIgnoreCase)) {
            return [System.IO.Path]::GetFileName($targetFull)
        }
    } catch { }

    try { return [System.IO.Path]::GetFileName($TargetPath) } catch { return '' }
}

function _PublishMinecraftBatchDiscovery {
    param($Discovery)
    # One scalar-only summary per discovery, never a candidate path or command.
    # Optional observers cannot invalidate a chosen launch or its fallback.
    try { [Ecc.Diagnostics]::MinecraftBatchDiscovery($Discovery.Outcome,$Discovery.Considered,$Discovery.Absent,$Discovery.Empty,$Discovery.Unreadable,$Discovery.Unsupported,$Discovery.Recognized,$Discovery.Unvisited,$Discovery.FailureKind) } catch { }
    try { _PLog ('Minecraft batch discovery: outcome={0}; considered={1}, absent={2}, empty={3}, unreadable={4}, unsupported={5}, recognized={6}, unvisited={7}; read category={8}. Fallback is not proof that every candidate was readable; no batch was executed.' -f $Discovery.Outcome,$Discovery.Considered,$Discovery.Absent,$Discovery.Empty,$Discovery.Unreadable,$Discovery.Unsupported,$Discovery.Recognized,$Discovery.Unvisited,$Discovery.FailureKind) DEBUG } catch { }
}

function _TryGetMinecraftJavaLaunchFromBatch {
    param([string]$FolderPath)

    $result = [ordered]@{
        Found      = $false
        Executable = ''
        LaunchArgs = ''
        SourceFile = ''
        Discovery  = [ordered]@{Outcome='fallback';Considered=0;Absent=0;Empty=0;Unreadable=0;Unsupported=0;Recognized=0;Unvisited=3;FailureKind='none'}
    }

    $discovery=$result.Discovery
    try {
    try { $folderPresent=-not [string]::IsNullOrWhiteSpace($FolderPath) -and (Test-Path -LiteralPath $FolderPath) }
    catch { $discovery.Outcome='folder_unavailable';$discovery.FailureKind='probe';throw }
    if (-not $folderPresent) {
        $discovery.Outcome='folder_absent'
        return [pscustomobject]$result
    }

    foreach ($candidateName in @('run.bat','start-server.bat','start.bat')) {
        $candidatePath = Join-Path $FolderPath $candidateName
        $discovery.Considered++;$discovery.Unvisited--
        try { $present=Test-Path -LiteralPath $candidatePath }
        catch { $discovery.Unreadable++;$discovery.FailureKind='probe';$discovery.Outcome='candidate_unavailable';throw }
        if (-not $present) { $discovery.Absent++;continue }

        $raw = ''
        try { $raw = Get-Content -LiteralPath $candidatePath -Raw -ErrorAction Stop } catch {
            $discovery.Unreadable++
            $discovery.FailureKind='other'
            if ($_.Exception -is [System.UnauthorizedAccessException]) { $discovery.FailureKind='access' }
            elseif ($_.Exception -is [System.IO.IOException]) { $discovery.FailureKind='io' }
            continue
        }
        if ([string]::IsNullOrWhiteSpace($raw)) { $discovery.Empty++;continue }

        $lines = @($raw -split "(`r`n|`n|`r)")
        foreach ($lineRaw in $lines) {
            $line = $lineRaw.Trim()
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            if ($line.StartsWith('REM', [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($line.StartsWith('::', [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($line -notmatch '^(?i:java(?:\.exe)?)\b') { continue }

            $launchArgs = ($line -replace '^(?i:java(?:\.exe)?)\s*', '').Trim()
            if ([string]::IsNullOrWhiteSpace($launchArgs)) { continue }

            $launchArgs = ($launchArgs -replace '\s+%[\*\d]+\s*$', '').Trim()
            if ([string]::IsNullOrWhiteSpace($launchArgs)) { continue }

            $result.Found = $true
            $result.Executable = 'java'
            $result.LaunchArgs = $launchArgs
            $result.SourceFile = $candidateName
            $discovery.Recognized++;$discovery.Outcome='recognized'
            return [pscustomobject]$result
        }
        $discovery.Unsupported++
    }

    if ($discovery.Unreadable -gt 0) { $discovery.Outcome='fallback_uncertain' }
    return [pscustomobject]$result
    } finally { _PublishMinecraftBatchDiscovery $discovery }
}

function _EnsureMinecraftNoGuiArg {
    param([string]$LaunchArgs)

    $trimmed = if ($null -ne $LaunchArgs) { "$LaunchArgs".Trim() } else { '' }
    if ([string]::IsNullOrWhiteSpace($trimmed)) { return 'nogui' }
    if ($trimmed -match '(^|\s)nogui(\s|$)') { return $trimmed }
    return ($trimmed + ' nogui').Trim()
}

function Resolve-MinecraftLaunchProfile {
    param(
        [string]$FolderPath,
        [string]$DetectedExecutable = '',
        [string]$CurrentLaunchArgs = '',
        $Operation
    )

    $result = [ordered]@{
        LaunchType       = 'simple-jar'
        Executable       = if ([string]::IsNullOrWhiteSpace($DetectedExecutable)) { 'server.jar' } else { $DetectedExecutable }
        LaunchArgs       = _EnsureMinecraftNoGuiArg -LaunchArgs $CurrentLaunchArgs
        SourceFile       = ''
        Detail           = 'Using standard Minecraft jar launch.'
        BatchDiscovery   = $null
    }

    if ([string]::IsNullOrWhiteSpace($FolderPath) -or -not (Test-Path -LiteralPath $FolderPath)) {
        return [pscustomobject]$result
    }

    $batchLaunch = _TryGetMinecraftJavaLaunchFromBatch -FolderPath $FolderPath
    $result.BatchDiscovery = $batchLaunch.Discovery
    $hasVariables = Test-Path -LiteralPath (Join-Path $FolderPath 'variables.txt')
    $hasJvmArgs = Test-Path -LiteralPath (Join-Path $FolderPath 'user_jvm_args.txt')
    $hasWinArgs = @(Get-ProfileDiscoveryFiles -FolderPath $FolderPath -Filter 'win_args.txt' -Recurse -Operation $Operation | Select-Object -First 1).Count -gt 0

    if ($batchLaunch.Found -and ($hasVariables -or $hasJvmArgs -or $hasWinArgs)) {
        $result.LaunchType = 'pack-wrapper'
        $result.Executable = $batchLaunch.Executable
        $result.LaunchArgs = _EnsureMinecraftNoGuiArg -LaunchArgs $batchLaunch.LaunchArgs
        $result.SourceFile = $batchLaunch.SourceFile
        $result.Detail = "Resolved pack-managed Java launch from $($batchLaunch.SourceFile)."
        return [pscustomobject]$result
    }

    $exeName = ''
    try { $exeName = [System.IO.Path]::GetFileName([string]$DetectedExecutable) } catch { $exeName = [string]$DetectedExecutable }
    if ($exeName -and $exeName.Equals('java.exe', [System.StringComparison]::OrdinalIgnoreCase)) {
        $result.LaunchType = 'direct-java'
        $result.Executable = 'java'
        $result.LaunchArgs = _EnsureMinecraftNoGuiArg -LaunchArgs $CurrentLaunchArgs
        $result.Detail = 'Using direct Java executable launch.'
        return [pscustomobject]$result
    }

    $result.LaunchType = 'simple-jar'
    $result.Executable = if ([string]::IsNullOrWhiteSpace($DetectedExecutable)) { 'server.jar' } else { $DetectedExecutable }
    $result.LaunchArgs = _EnsureMinecraftNoGuiArg -LaunchArgs $CurrentLaunchArgs
    $result.Detail = 'Using standard jar launch.'
    return [pscustomobject]$result
}

function _GetExecutableCandidateScore {
    param(
        [System.IO.FileInfo]$File,
        [string]$BaseFolder,
        [string]$Hint = '',
        [int]$HintOrder = 0
    )

    if ($null -eq $File) { return [int]::MinValue }

    $relativePath = _GetRelativeExecutablePath -BaseFolder $BaseFolder -TargetPath $File.FullName
    $depth = 0
    if (-not [string]::IsNullOrWhiteSpace($relativePath)) {
        $depth = @($relativePath -split '[\\/]' | Where-Object { $_ -ne '' }).Count - 1
    }

    $score = 0
    $nameLower = $File.Name.ToLowerInvariant()
    $relativeLower = if ($relativePath) { $relativePath.ToLowerInvariant() } else { '' }
    $dirLower = if ($File.DirectoryName) { $File.DirectoryName.ToLowerInvariant() } else { '' }

    if (-not [string]::IsNullOrWhiteSpace($Hint)) {
        $score += 5000 - ($HintOrder * 100)
        if ($relativePath -ieq $Hint) { $score += 500 }
        elseif ($File.Name -like $Hint) { $score += 350 }
    }

    switch ($File.Extension.ToLowerInvariant()) {
        '.bat' { $score += 250 }
        '.cmd' { $score += 225 }
        '.exe' { $score += 200 }
        '.jar' { $score += 175 }
        default { $score += 50 }
    }

    if ($nameLower -match 'server|dedicated|headless') { $score += 250 }
    if ($nameLower -match '^start') { $score += 125 }
    if ($nameLower -match 'shipping') { $score += 100 }
    if ($relativeLower -match 'binaries\\win64|bin\\|server\\|dedicated\\') { $score += 90 }

    if ($nameLower -match 'steamcmd|steamservice|steamerrorreporter|steamwebhelper') {
        $score -= 6000
    }
    if ($nameLower -match 'install|update|uninstall|setup|redist|prereq|crashhandler|crashreport|easyanticheat|eac') {
        $score -= 5000
    }
    if ($dirLower -match 'redist|prereq|easyanticheat') {
        $score -= 3000
    }

    $score -= ($depth * 40)
    return $score
}

function Get-ProfileDiscoveryFiles {
    param([string]$FolderPath,[string]$Filter,$Operation,[switch]$Recurse)
    if(-not $Operation){Get-ChildItem -LiteralPath $FolderPath -File -Filter $Filter -Recurse:$Recurse -ErrorAction SilentlyContinue;return}
    $pending=[Collections.Generic.Queue[string]]::new();$pending.Enqueue($FolderPath);$visited=0
    while($pending.Count){
        $Operation.ThrowIfCancellationRequested();$directory=$pending.Dequeue();$visited++
        if($visited -gt 10000){throw "Discovery exceeds 10,000 folders. Select a more specific server folder: $FolderPath"}
        $Operation.Report('Scanning '+$Filter+' in '+$directory)
        try{
            $relativeParent=[IO.Path]::GetDirectoryName($Filter)
            $searchDirectory=if($relativeParent){[IO.Path]::Combine($directory,$relativeParent)}else{$directory}
            if(-not $relativeParent -or [IO.Directory]::Exists($searchDirectory)){
            foreach($file in [IO.Directory]::EnumerateFiles($searchDirectory,[IO.Path]::GetFileName($Filter))){
                $Operation.ThrowIfCancellationRequested()
                if(([IO.File]::GetAttributes($file) -band ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)) -eq 0){[IO.FileInfo]::new($file)}
            }
            }
            if($Recurse){foreach($child in [IO.Directory]::EnumerateDirectories($directory)){
                $Operation.ThrowIfCancellationRequested()
                if(([IO.File]::GetAttributes($child) -band ([IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)) -eq 0){
                    if($visited+$pending.Count -ge 10000){throw 'Discovery exceeds 10,000 folders. Select a more specific server folder.'}
                    $pending.Enqueue($child)
                }
            }}
        }catch{$Operation.ThrowIfCancellationRequested();throw "Could not scan folder '$directory': $($_.Exception.Message)"}
    }
}

function Find-ServerExecutable {
    param(
        [string]$FolderPath,
        [string[]]$Hints = @(),
        $Operation
    )
    if($Operation){$Operation.ThrowIfCancellationRequested();$Operation.Report('Checking executable folder: '+$FolderPath)}
    if (-not (Test-Path -LiteralPath $FolderPath)) { return $null }
    $hintList = @($Hints)

    $candidates = New-Object 'System.Collections.Generic.List[object]'
    $seenPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $addCandidate = {
        param(
            [System.IO.FileInfo]$File,
            [string]$HintValue = '',
            [int]$HintIndex = 0
        )

        if ($null -eq $File) { return }
        $relativePath = _GetRelativeExecutablePath -BaseFolder $FolderPath -TargetPath $File.FullName
        if ([string]::IsNullOrWhiteSpace($relativePath)) { return }
        if ($relativePath -match '(?:^|[\\/])(?:old(?:[ _.-][^\\/]*)?|\.ecc-(?:server-update-|[^\\/]*staging)[^\\/]*|(?:[^\\/]*[ _.-])?(?:backups?|archives?|archived|bak|rollback)(?:[ _.-][^\\/]*)?)[\\/]') { return }
        if (-not $seenPaths.Add($relativePath)) { return }

        $score = _GetExecutableCandidateScore -File $File -BaseFolder $FolderPath -Hint $HintValue -HintOrder $HintIndex
        $candidates.Add([pscustomobject]@{
            RelativePath = $relativePath
            Score = $score
            Depth = @($relativePath -split '[\\/]' | Where-Object { $_ -ne '' }).Count - 1
            Name = $File.Name
        }) | Out-Null
    }

    # Avoid using filesystem enumeration order to choose between installations.
    $selectCandidate = {
        $ranked = @($candidates | Sort-Object @{ Expression = 'Score'; Descending = $true }, Depth, Name | Select-Object -First 2)
        if ($ranked.Count -gt 1 -and $ranked[0].Score -eq $ranked[1].Score -and $ranked[0].Depth -eq $ranked[1].Depth) {
            throw [IO.InvalidDataException]::new('Several launch files match equally. Choose the specific server folder and launch file.')
        }
        return $ranked[0].RelativePath
    }
    # Try hints first (in order given by template)
    for ($i = 0; $i -lt $hintList.Count; $i++) {
        $hint = $hintList[$i]
        foreach ($found in @(Get-ProfileDiscoveryFiles -FolderPath $FolderPath -Filter $hint -Operation $Operation)) {
            & $addCandidate -File $found -HintValue $hint -HintIndex $i
        }
    }
    if ($candidates.Count -gt 0) {
        return (& $selectCandidate)
    }

    for ($i = 0; $i -lt $hintList.Count; $i++) {
        $hint = $hintList[$i]
        foreach ($found in @(Get-ProfileDiscoveryFiles -FolderPath $FolderPath -Filter $hint -Recurse -Operation $Operation)) {
            & $addCandidate -File $found -HintValue $hint -HintIndex $i
        }
    }
    if ($candidates.Count -gt 0) {
        return (& $selectCandidate)
    }

    # Fallback: gather both top-level and nested candidates, then choose the
    # best overall match so wrapper roots (for example SteamCMD) do not win
    # over an actual server executable stored one folder deeper.
    foreach ($pattern in @('*.bat','*.cmd','*.exe','*.jar')) {
        foreach ($found in @(Get-ProfileDiscoveryFiles -FolderPath $FolderPath -Filter $pattern -Operation $Operation)) {
            & $addCandidate -File $found
        }
    }
    foreach ($pattern in @('*.bat','*.cmd','*.exe','*.jar')) {
        foreach ($found in @(Get-ProfileDiscoveryFiles -FolderPath $FolderPath -Filter $pattern -Recurse -Operation $Operation)) {
            & $addCandidate -File $found
        }
    }
    if ($candidates.Count -gt 0) {
        return (& $selectCandidate)
    }

    return $null
}

# =============================================================================
#  HELPER: Match a folder/game name against the KnownGames dictionary
#  Returns the dictionary key (e.g. 'ProjectZomboid') or $null
# =============================================================================
function Resolve-KnownGame {
    param([string]$FolderName)
    $lower      = $FolderName.ToLowerInvariant()
    $lowerNoSpc = $lower -replace '[\s\-_]+', ''

    # Additional alias table so variant spellings hit the right template
    $aliases = @{
        'zomboid'       = 'ProjectZomboid'
        'projectzomboid'= 'ProjectZomboid'
        'hytale'        = 'Hytale'
        'minecraft'     = 'Minecraft'
        'palworld'      = 'Palworld'
        '7days'            = '7DaysToDie'
        '7daystodieserver' = '7DaysToDie'
        '7daystodie'       = '7DaysToDie'
        'sevendays'        = '7DaysToDie'
        'sdtd'             = '7DaysToDie'
        '7dtd'             = '7DaysToDie'
        'valheim'       = 'Valheim'
        'spt'           = 'SPT'
        'tushanka'      = 'SPT'
        'singleplayertarkov' = 'SPT'
        'terraria'      = 'Terraria'
        'tshock'        = 'Terraria'
        'rust'          = 'Rust'
        'rustdedicated' = 'Rust'
        'ark'           = 'Ark'
        'arksurvival'   = 'Ark'
        'arkascended'   = 'Ark'
        'satisfactory'  = 'Satisfactory'
        'factoryserver' = 'Satisfactory'
    }

    # An exact alias must win before fuzzy matching. "Tarkov" contains
    # "ark", and hashtable iteration order is not stable across processes.
    if ($aliases.ContainsKey($lowerNoSpc)) { return $aliases[$lowerNoSpc] }
    $best = ''
    foreach ($alias in $aliases.Keys) {
        # Prefer the most specific match in decorated server folder names too.
        if ($lowerNoSpc.Contains($alias) -and ($alias.Length -gt $best.Length -or
            ($alias.Length -eq $best.Length -and $alias -lt $best))) {
            $best = $alias
        }
    }
    if ($best) { return $aliases[$best] }

    # Fall back to checking all known game keys and their prefixes
    foreach ($key in $script:KnownGames.Keys) {
        $keyLower    = $key.ToLower()
        $prefixLower = $script:KnownGames[$key].Prefix.ToLower()
        if ($lower      -match $keyLower    -or
            $lowerNoSpc -match $keyLower    -or
            $lower      -match $prefixLower -or
            $lowerNoSpc -match $prefixLower) {
            return $key
        }
    }

    return $null
}

function _GetKnownGameFromProfile {
    param([System.Collections.IDictionary]$Profile)

    if (-not $Profile) { return $null }

    $candidateNames = New-Object 'System.Collections.Generic.List[string]'
    foreach ($field in @('KnownGame','GameName')) {
        if (($Profile.Keys -contains $field) -and -not [string]::IsNullOrWhiteSpace("$($Profile[$field])")) {
            $candidateNames.Add("$($Profile[$field])") | Out-Null
        }
    }

    foreach ($candidateName in $candidateNames) {
        if ($script:KnownGames.ContainsKey($candidateName)) {
            return $candidateName
        }
        $resolved = Resolve-KnownGame -FolderName $candidateName
        if ($resolved) { return $resolved }
    }

    $prefix = if (($Profile.Keys -contains 'Prefix') -and -not [string]::IsNullOrWhiteSpace("$($Profile.Prefix)")) {
        "$($Profile.Prefix)".ToUpperInvariant()
    } else {
        ''
    }

    switch ($prefix) {
        'PZ'  { return 'ProjectZomboid' }
        'HY'  { return 'Hytale' }
        'MC'  { return 'Minecraft' }
        'PW'  { return 'Palworld' }
        'DZ'  { return '7DaysToDie' }
        'VH'  { return 'Valheim' }
        'TR'  { return 'Terraria' }
        'RS'  { return 'Rust' }
        'ARK' { return 'Ark' }
        'SF'  { return 'Satisfactory' }
    }

    return $null
}

function _CollectStringValues {
    param(
        [object]$Value,
        [System.Collections.Generic.List[string]]$List,
        [System.Collections.Generic.HashSet[string]]$Seen
    )

    if ($null -eq $Value) { return }

    if ($Value -is [string]) {
        $candidate = $Value.Trim()
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and $Seen.Add($candidate)) {
            $List.Add($candidate) | Out-Null
        }
        return
    }

    if ($Value -is [System.Collections.IDictionary]) {
        foreach ($key in @('value','Value','values','Values','items','Items')) {
            if ($Value.Contains($key)) {
                _CollectStringValues -Value $Value[$key] -List $List -Seen $Seen
                return
            }
        }
        return
    }

    if ($Value -is [psobject]) {
        foreach ($propName in @('value','Value','values','Values','items','Items')) {
            $prop = $Value.PSObject.Properties[$propName]
            if ($prop) {
                _CollectStringValues -Value $prop.Value -List $List -Seen $Seen
                return
            }
        }
    }

    if ($Value -is [System.Collections.IEnumerable]) {
        foreach ($item in $Value) {
            _CollectStringValues -Value $item -List $List -Seen $Seen
        }
    }
}

function _GetNormalizedExeHints {
    param([System.Collections.IDictionary]$Profile)

    # A bound edition must not reacquire its sibling's launchers on reload.
    if($Profile.EditionId -in 'ase','asa','bed'){
        return ,([string[]]@([IO.Path]::GetFileName([string]$Profile.Executable)))
    }
    $list = New-Object 'System.Collections.Generic.List[string]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    if ($Profile -and ($Profile.Keys -contains 'ExeHints')) {
        _CollectStringValues -Value $Profile.ExeHints -List $list -Seen $seen
    }

    if ($list.Count -eq 0 -and $Profile -and ($Profile.Keys -contains 'Executable')) {
        $exeName = [System.IO.Path]::GetFileName("$($Profile.Executable)")
        if (-not [string]::IsNullOrWhiteSpace($exeName) -and $seen.Add($exeName)) {
            $list.Add($exeName) | Out-Null
        }
    }

    $knownGame = _GetKnownGameFromProfile -Profile $Profile
    if ($knownGame -and $script:KnownGames.ContainsKey($knownGame)) {
        foreach ($hint in @($script:KnownGames[$knownGame].ExeHints)) {
            $candidate = "$hint".Trim()
            if (-not [string]::IsNullOrWhiteSpace($candidate) -and $seen.Add($candidate)) {
                $list.Add($candidate) | Out-Null
            }
        }
    }

    return ,([string[]]$list.ToArray())
}

function Get-EccFikaInstallation {
    param([System.Collections.IDictionary]$Profile)
    # Only the exact manager supported by Start-FikaHeadlessManager is relevant.
    # No recursive scan, logs, process names or other profile folders are consulted.
    $result=@{Status='Unsupported';Root='';Path='';Message='This is not an SPT profile.'}
    if ((_GetKnownGameFromProfile $Profile) -ne 'SPT') { return $result }
    $stream=$null
    try {
        $folder=[Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)
        if ([string]::IsNullOrWhiteSpace($folder) -or -not [IO.Path]::IsPathRooted($folder)) {
            $result.Status='Unknown';$result.Message='SPT folder is empty or relative.';return $result
        }
        $result.Root=[IO.Path]::GetFullPath($folder).TrimEnd('\','/')
        $result.Path=Join-Path $result.Root 'FikaHeadlessManager.exe'
        $attributes=[IO.File]::GetAttributes($result.Path)
        if (($attributes -band [IO.FileAttributes]::ReparsePoint) -or ($attributes -band [IO.FileAttributes]::Directory)) {
            $result.Status='Ambiguous';$result.Message='Manager path is a link or directory.';return $result
        }
        $stream=[IO.File]::Open($result.Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
        # Reject empty/name-only remnants. Inspect the bounded PE signature only.
        $header=New-Object byte[] 64
        if ($stream.Read($header,0,64) -ne 64 -or $header[0] -ne 0x4d -or $header[1] -ne 0x5a) {
            $result.Status='Ambiguous';$result.Message='Manager is not a Windows executable.';return $result
        }
        $offset=[BitConverter]::ToInt32($header,60)
        if ($offset -lt 64 -or $offset -gt ($stream.Length-4)) {
            $result.Status='Ambiguous';$result.Message='Manager executable header is invalid.';return $result
        }
        [void]$stream.Seek($offset,[IO.SeekOrigin]::Begin)
        $signature=New-Object byte[] 4
        if ($stream.Read($signature,0,4) -ne 4 -or [BitConverter]::ToUInt32($signature,0) -ne 0x4550) {
            $result.Status='Ambiguous';$result.Message='Manager executable signature is invalid.';return $result
        }
        $result.Status='Detected';$result.Message='Fika Headless Manager executable detected in this SPT folder.'
    } catch [IO.FileNotFoundException] {
        $result.Status='Missing';$result.Message='Fika Headless Manager is not installed at the supported path.'
    } catch [IO.DirectoryNotFoundException] {
        $result.Status='Unknown';$result.Message='SPT folder is unavailable.'
    } catch {
        $result.Status='Unknown';$result.Message='Fika installation could not be inspected: '+$_.Exception.Message
    } finally { if($stream){$stream.Dispose()} }
    return $result
}

function Update-EccFikaAutoEnable {
    param([System.Collections.IDictionary]$Profile,$Detection)
    if (-not $Detection) { $Detection=Get-EccFikaInstallation $Profile }
    $changed=$false;$folder=''
    try {$folder=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)).TrimEnd('\','/')}catch{}
    if ($Detection.Status -eq 'Detected' -and (_GetKnownGameFromProfile $Profile) -eq 'SPT' -and
        $folder -ieq $Detection.Root -and $Profile.FikaAutoEnableSuppressed -ne $true -and $Profile.EnableFikaHeadlessManager -ne $true) {
        $Profile.EnableFikaHeadlessManager=$true;$changed=$true
        _PLog "[$($Profile.Prefix)] Fika Headless Manager detected; enabled for this profile. Save Changes to persist." -Level INFO
    }
    if ($Detection.Status -in @('Unknown','Ambiguous')) {
        _PLog "[$($Profile.Prefix)] Fika detection $($Detection.Status): $($Detection.Message) Existing Fika setting retained." -Level WARN
    }
    return @{Changed=$changed;Detection=$Detection}
}

function Set-EccFikaManualChoice {
    param([System.Collections.IDictionary]$Profile,[bool]$Enabled)
    $Profile.EnableFikaHeadlessManager=$Enabled
    # Persisted by ordinary Save Changes; a manual OFF beats future detection.
    $Profile.FikaAutoEnableSuppressed=-not $Enabled
}

function _NormalizeProfileSchema {
    param([System.Collections.IDictionary]$Profile)

    if (-not $Profile) { return }

    $Profile['ExeHints'] = _GetNormalizedExeHints -Profile $Profile

    # Satisfactory's API port is game-specific. Older profile generation wrote
    # these fields into every profile, which made a non-Satisfactory server
    # appear to own port 7777 when Satisfactory was running.
    $knownGame = ''
    try { $knownGame = _GetKnownGameFromProfile -Profile $Profile } catch { $knownGame = '' }
    if ($knownGame -in 'Hytale','Satisfactory' -or $Profile.SaveMethod -eq 'SatisfactoryApi') {
        Initialize-EccDesktopShutdown -Profile $Profile
    }
    if ($knownGame -eq 'SPT' -and -not ($Profile.Keys -contains 'EnableFikaHeadlessManager')) {
        $Profile.EnableFikaHeadlessManager=$false
    }
    if ($knownGame -ne 'Satisfactory') {
        foreach ($key in @('SatisfactoryApiHost','SatisfactoryApiPort','SatisfactoryApiToken')) {
            if ($Profile.Keys -contains $key) { [void]$Profile.Remove($key) }
        }
    }

    if (-not ($Profile.Keys -contains 'BlockStartIfRamPercentUsed')) {
        $Profile['BlockStartIfRamPercentUsed'] = 0
    }
    if (-not ($Profile.Keys -contains 'BlockStartIfFreeRamBelowGB')) {
        $Profile['BlockStartIfFreeRamBelowGB'] = 0
    }
    if (-not ($Profile.Keys -contains 'StartupTimeoutSeconds')) {
        if ($knownGame -eq 'ProjectZomboid') {
            $Profile['StartupTimeoutSeconds'] = 600
        } else {
            $Profile['StartupTimeoutSeconds'] = 300
        }
    }
    if (-not ($Profile.Keys -contains 'ShutdownIfNoPlayersAfterStartupMinutes')) {
        $Profile['ShutdownIfNoPlayersAfterStartupMinutes'] = 0
    }
    if (-not ($Profile.Keys -contains 'ShutdownIfEmptyAfterLastPlayerLeavesMinutes')) {
        $Profile['ShutdownIfEmptyAfterLastPlayerLeavesMinutes'] = 0
    }
}

function Assert-EccDesktopServerFiles {
    param([string]$Folder,[string]$Executable,[string]$KnownGame,[scriptblock]$LocalPath)
    # Check the selected launch target even for Custom. A server installed
    # alongside a player client remains usable when its own launcher is chosen.
    $games=@(
        @{Name='Valheim';Folder='Valheim';Clients='valheim.exe';Servers='valheim_server.exe','start_headless_server.bat'}
        @{Name='7 Days to Die';Folder='7 Days To Die';Clients='7DaysToDie.exe','7DaysToDie_EAC.exe','7dLauncher.exe';Servers='7DaysToDieServer.exe','startdedicated.bat'}
        @{Name='Palworld';Folder='Palworld';Clients='Palworld.exe','Palworld-Win64-Shipping.exe';Servers='PalServer.exe','PalServer-Win64-Shipping.exe'}
        @{Name='Satisfactory';Folder='Satisfactory';Clients='FactoryGame.exe','FactoryGame-Win64-Shipping.exe','FactoryGameSteam.exe';Servers='FactoryServer.exe','FactoryServer-Win64-Shipping.exe'}
        @{Name='Project Zomboid';Folder='ProjectZomboid';Clients='ProjectZomboid64.exe','ProjectZomboid32.exe','ProjectZomboid.exe','ProjectZomboid64.bat','ProjectZomboid64ShowConsole.bat','ProjectZomboidOpenGLDebug64.bat';Servers='StartServer64.bat','StartServer64_nosteam.bat','StartServer32.bat'}
        @{Name='Minecraft';Clients='MinecraftLauncher.exe','Minecraft.exe','Minecraft.Windows.exe','MinecraftLauncherBeta.exe';Servers='server.jar','bedrock_server.exe','run.bat','start.bat'}
        @{Name='Hytale';Clients='HytaleClient.exe','HytaleLauncher.exe','Hytale-Launcher.exe';Servers='HytaleServer.jar','Server\HytaleServer.jar'}
        @{Name='SPT';Clients='SPT.Launcher.exe','Aki.Launcher.exe','EscapeFromTarkov.exe','BsgLauncher.exe';Servers='SPT.Server.exe','SPT_Runtime\SPT.Server.exe','Aki.Server.exe','SPT.Server.Core.dll'}
        @{Name='Terraria';Clients='Terraria.exe';Servers='TerrariaServer.exe','TerrariaServer.bat','tModLoaderServer.exe','start-tModLoaderServer.bat'}
        @{Name='Rust';Clients='RustClient.exe','Rust.exe';Servers='RustDedicated.exe'}
        @{Name='ARK';Clients='ShooterGame.exe','ArkAscended.exe','ArkAscended_BE.exe','ShooterGame_BE.exe';Servers='ShooterGameServer.exe','ArkAscendedServer.exe','ShooterGame\Binaries\Win64\ShooterGameServer.exe','ShooterGame\Binaries\Win64\ArkAscendedServer.exe'}
    )
    $file=[IO.Path]::GetFileName($Executable.Trim().Trim('"').TrimEnd(' ','.'))
    $root=$Folder.TrimEnd('\','/')
    # Imported launch paths bypass the picker. Never accept a recovery copy as a server.
    $inactive='(?:^|[\\/])(?:old(?:[ _.-][^\\/]*)?|\.ecc-(?:server-update-|[^\\/]*staging)[^\\/]*|(?:[^\\/]*[ _.-])?(?:backups?|archives?|archived|bak|rollback)(?:[ _.-][^\\/]*)?)(?:[\\/]|$)'
    if($root -match $inactive -or ($Executable -and [IO.Path]::GetDirectoryName($Executable) -match $inactive)){
        throw [IO.InvalidDataException]::new('Select the active server installation and launcher outside backup or archive folders.')
    }
    $batch=''
    $clientServer=$false
    if($file -match '\.(bat|cmd)$' -and $root -and $LocalPath){
        $path=& $LocalPath ([IO.Path]::Combine($root,$Executable))
        if(!$path.StartsWith($root+'\',[StringComparison]::OrdinalIgnoreCase)){throw [IO.InvalidDataException]::new('Choose a server launcher inside the selected server folder.')}
        if([IO.File]::Exists($path)){
            if(([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReparsePoint) -or [IO.FileInfo]::new($path).Length -gt 1MB){
                throw [IO.InvalidDataException]::new('Choose a local server BAT or CMD file under 1 MB without links.')
            }
            # Inspect literal launch commands only. Never run a script or echo its arguments.
            if(-not ('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot 'ConfigFiles.cs') -ErrorAction Stop}
            $text=[Ecc.ConfigFiles]::Read($path,$null).Text
            if($Executable -ieq 'ProjectZomboidServer.bat'){
                $clientServer=Test-EccPzGameServerLayout $text
            }
            $batch=($text -split '\r?\n' | Where-Object {
                $_ -match '^\s*@?\s*(?:start\s|call\s|"?[^\s"]+\.exe\b|"[^"]+\.exe")' -and $_ -notmatch '^\s*@?\s*(?:rem\b|::|echo\b)'
            }) -join "`n"
        }
    }
    if($batch -match '(?<!\S)zombie\.gameStates\.MainScreenState(?=\s|$)'){
        throw [IO.InvalidDataException]::new('This BAT starts the Project Zomboid player client. Choose a server launcher.')
    }
    if($file -eq 'ProjectZomboidServer.bat' -and !$clientServer){
        throw [IO.InvalidDataException]::new('Select the original ProjectZomboidServer.bat containing the supported GameServer command.')
    }
    foreach($game in $games){
        $suggestion=if($game.Folder){"Open Steam Library > Tools, install $($game.Name) Dedicated Server and choose $($game.Servers[0]) from its server folder."}
                    else{"Follow the $($game.Name) setup guide and choose the dedicated server launcher, such as $($game.Servers[0])."}
        foreach($client in $game.Clients){
            if($file -eq $client -or ($batch -and $batch -match ('(?im)(?:^@?|[\s"\\/]|%~dp0)'+[regex]::Escape($client)+'(?=$|[\s"&|])'))){
                throw [IO.InvalidDataException]::new("$client starts the player client. $suggestion")
            }
        }
        if(!$root -or ($KnownGame -eq 'SPT' -and $game.Name -ne 'SPT')){continue}
        $clientFolder=$game.Folder -and [IO.Path]::GetFileName($root) -eq $game.Folder
        foreach($client in $game.Clients){if([IO.File]::Exists([IO.Path]::Combine($root,$client))){$clientFolder=$true;break}}
        if(!$clientFolder){continue}
        # The client distribution includes a server BAT. It is evidence only
        # for that explicit choice, never a permit to launch other client files.
        $hasServer=$clientServer -and $game.Name -eq 'Project Zomboid'
        foreach($server in $game.Servers){if([IO.File]::Exists([IO.Path]::Combine($root,$server))){$hasServer=$true;break}}
        if(!$hasServer -and $game.Name -eq 'Minecraft' -and [IO.Directory]::Exists($root) -and
            @([IO.Directory]::EnumerateFiles($root,'*.jar')|Where-Object {[IO.Path]::GetFileName($_) -match '^(minecraft[_-]server|paper|spigot|purpur|fabric-server-launch|forge-server)([._-][a-z0-9.+_-]+)?\.jar$'}|Select-Object -First 1).Count){$hasServer=$true}
        if(!$hasServer){throw [IO.InvalidDataException]::new("This looks like the $($game.Name) player client folder. $suggestion")}
    }
}

function Assert-EccEditionIdentity {
    param([System.Collections.IDictionary]$Profile,[switch]$Bind,[switch]$Launch,[switch]$PassThru,[switch]$EditorTarget)
    if($EditorTarget -and ($Bind -or $Launch -or $PassThru)){throw 'Editor target selection cannot validate a launch.'}
    # Keep the existing family keys. Only an explicit create or launcher selection
    # can bind a new edition. Discovery, profile reads and restarts never migrate it.
    $names=@{'bedrock_server.exe'='bed';'TerrariaServer.exe'='terraria';'RustDedicated.exe'='rust'
        'ShooterGameServer.exe'='ase';'ArkAscendedServer.exe'='asa'}
    $games=@{bed='Minecraft';terraria='Terraria';rust='Rust';ase='Ark';asa='Ark'}
    $exe=[string]$Profile.Executable
    $leaf=[IO.Path]::GetFileName($exe)
    $id=$names[$leaf]
    if($Profile.Contains('EditionId') -and ($Profile.EditionId -isnot [string] -or $Profile.EditionId -cne $id)){
        throw [IO.InvalidDataException]::new('The launcher does not match the saved edition. Restore the original launcher or create a separate profile.')
    }
    if(!$Profile.KnownGame -and !$Profile.EditionId){return}
    if(!$id){
        if($Profile.KnownGame -eq 'Minecraft' -and $exe -match '(\.jar|^java(?:\.exe)?)$' -and
            [IO.File]::Exists([IO.Path]::Combine($Profile.FolderPath,'bedrock_server.exe'))){
            throw [IO.InvalidDataException]::new('Both Java and Bedrock servers were found. Choose a separate Java folder.')
        }
        if($Profile.KnownGame -in 'Ark','Terraria','Rust'){
            throw [IO.InvalidDataException]::new('Select the dedicated server EXE to verify this edition. Keep custom launchers in a separate Custom profile.')
        }
        return
    }
    if($games[$id] -ne $Profile.KnownGame){
        throw [IO.InvalidDataException]::new('The selected server executable belongs to another game. Check the profile and edition.')
    }
    $root=[IO.Path]::GetFullPath([string]$Profile.FolderPath).TrimEnd('\')
    $target=[IO.Path]::GetFullPath([IO.Path]::Combine($root,$exe))
    if($root -notmatch '^[a-z]:\\.' -or !($target.StartsWith($root+'\',[StringComparison]::OrdinalIgnoreCase)) -or
        $exe -match '(^|[\\/])\.\.([\\/]|$)|[. ]([\\/]|$)'){
        throw [IO.InvalidDataException]::new('Select the dedicated executable inside the active local server folder.')
    }
    function Test-EditionMarker([string]$Path,[switch]$Directory){
        $part=[IO.Path]::GetPathRoot($Path)
        foreach($segment in $Path.Substring($part.Length).Split('\')){
            $part=[IO.Path]::Combine($part,$segment)
            try{$attr=[IO.File]::GetAttributes($part)}
            catch [IO.FileNotFoundException]{return $false}
            catch [IO.DirectoryNotFoundException]{return $false}
            if($attr -band [IO.FileAttributes]::ReparsePoint){throw [IO.InvalidDataException]::new('Choose a package without links or junctions.')}
        }
        if($Directory){return [bool]($attr -band [IO.FileAttributes]::Directory)}
        return !($attr -band [IO.FileAttributes]::Directory) -and [IO.FileInfo]::new($Path).Length -gt 0
    }
    if(!(Test-EditionMarker $target)){throw [IO.InvalidDataException]::new('The selected dedicated server executable is missing or empty.')}
    $bin=[IO.Path]::GetDirectoryName($target)
    $package=$bin
    if($id -in 'ase','asa'){$package=$bin -replace '\\ShooterGame\\Binaries\\Win64$',''}
    # Repeat setup's local depot check on every use. Never treat a manifest
    # filename as proof of installation or inspect a shared Steam library.
    $depots=@{rust='258550';ase='376030';asa='2430930'}
    foreach($dir in @($root,$package)|Select-Object -Unique){
        foreach($other in $depots.Keys){
            if($other -eq $id){continue}
            $acf="appmanifest_$($depots[$other]).acf"
            if((Test-EditionMarker "$dir\$acf") -or (Test-EditionMarker "$dir\steamapps\$acf")){
                throw [IO.InvalidDataException]::new('The Steam server package and launcher disagree. Choose a separate installation and verify the app ID.')
            }
        }
    }
    foreach($dir in @($root,$bin,$package,"$package\ShooterGame\Binaries\Win64")|Select-Object -Unique){
        foreach($other in $names.Keys){
            if($names[$other] -ne $id -and (Test-EditionMarker "$dir\$other")){
                throw [IO.InvalidDataException]::new('Mixed server packages detected. Choose a separate folder for each game and edition.')
            }
        }
    }
    $evidence=switch($id){
        bed {
            if($Profile.LaunchArgs -match '(?:^|\s)(?:-X[mxs]|-jar\b|nogui\b|@.*\.txt)' -or $Profile.StdinSaveCommand -eq 'save-all'){
                throw [IO.InvalidDataException]::new('Bedrock cannot use Java arguments or save-all. Review launch and save settings.')
            }
            if([IO.Directory]::EnumerateFiles($bin,'*.jar')|Where-Object {[IO.Path]::GetFileName($_) -match '^(server|minecraft[_-]server|paper|spigot|purpur|fabric-server|forge-server)([._-].*)?\.jar$'}|Select-Object -First 1){
                throw [IO.InvalidDataException]::new('Both Java and Bedrock servers were found. Choose a separate Bedrock folder.')
            }
            Test-EditionMarker "$bin\server.properties"
        }
        terraria {(Test-EditionMarker "$bin\TerrariaServer.exe.config") -or (Test-EditionMarker "$bin\serverconfig.txt")}
        rust {(Test-EditionMarker "$bin\RustDedicated_Data\boot.config") -or (Test-EditionMarker "$bin\RustDedicated_Data\globalgamemanagers")}
        default {
            $clients=if($id -eq 'asa'){'ShooterGame.exe','ShooterGame_BE.exe'}else{'ArkAscended.exe','ArkAscended_BE.exe'}
            foreach($client in $clients){
                if((Test-EditionMarker "$bin\$client") -or (Test-EditionMarker "$package\$client")){
                    throw [IO.InvalidDataException]::new('The ARK player client belongs to another edition. Select the separate server package.')
                }
            }
            (Test-EditionMarker "$package\ShooterGame\Content" -Directory) -or
                (Test-EditionMarker "$package\ShooterGame\Saved\Config\WindowsServer\GameUserSettings.ini")
        }
    }
    if(!$evidence){
        $marker=@{bed='server.properties';terraria='TerrariaServer.exe.config or serverconfig.txt';rust='RustDedicated_Data with boot.config or globalgamemanagers'
            ase='ShooterGame content or WindowsServer settings';asa='ShooterGame content or WindowsServer settings'}[$id]
        throw [IO.InvalidDataException]::new("Check the full server package. Missing $marker.")
    }
    $process=[IO.Path]::GetFileNameWithoutExtension($leaf)
    if(!$Bind -and $Profile.ProcessName -and $Profile.ProcessName -ne $process){
        throw [IO.InvalidDataException]::new('The saved process does not match this edition. Select the matching dedicated server EXE before starting.')
    }
    if($Launch -and !(($Profile.StopMethod -eq 'manual' -and $Profile.KnownGame -eq 'Ark') -or
        ($Profile.StopMethod -eq 'stdin' -and ![string]::IsNullOrWhiteSpace($Profile.StdinStopCommand)))){
        throw [IO.InvalidDataException]::new('Review shutdown in Server Manager. Choose a graceful console command or manual shutdown for ARK. Forced shutdown is unavailable.')
    }
    if($Launch -or $PassThru -or $EditorTarget){
        $timer=[Diagnostics.Stopwatch]::StartNew()
        try{
            $plan=Get-EccEditionRuntime $Profile $id $root $package $bin -EditorTarget:$EditorTarget
            if($EditorTarget){return $plan}
            if($Launch -and $Profile.EccDesktop.port -and [string]$Profile.EccDesktop.port -ne [string]$plan.gamePort){
                throw [IO.InvalidDataException]::new('The profile game port differs from the launch settings. Match the game port before starting.')
            }
            if($Launch -and $Profile.StopMethod -eq 'manual' -and $Profile.EnableAutoRestart){
                throw [IO.InvalidDataException]::new('Disable automatic restart before starting a server with manual shutdown.')
            }
            if($PassThru){$plan}
        }catch [IO.InvalidDataException]{throw}
        catch{throw [IO.InvalidDataException]::new('The edition settings could not be verified. Check local file access, working directory and launch arguments.')}
        finally{
            try{_PLog ("Edition $id launch settings check took $($timer.ElapsedMilliseconds) ms. No game started by this check.") DEBUG}catch{}
        }
    }
    if($Bind){$Profile.EditionId=$id;$Profile.ProcessName=$process;$Profile.ExeHints=[string[]]@($leaf)}
}

function Get-EccEditionRuntime($Profile,$Id,$Root,$Package,$Bin,[switch]$EditorTarget){
    # Called inside Assert-EccEditionIdentity after checking the EXE and package.
    # Return the resolved ports and local config only. Never return command text,
    # credentials, world names or config contents to a caller.
    function InvalidEdition([string]$Message){throw [IO.InvalidDataException]::new($Message)}
    function Resolve-EditionPath([string]$Path,[string]$Base){
        if(!$Path -or $Path -match '^[\\/]|^[a-z]:[^\\/]|[. ]([\\/]|$)|[?*"<>\x00-\x1f]|(^|[\\/])\.\.([\\/]|$)' -or
            ($Path -replace '^[a-z]:','') -match ':'){InvalidEdition 'Use a direct local path without wildcards or parent traversal.'}
        $full=[IO.Path]::GetFullPath([IO.Path]::Combine($Base,$Path))
        if($full -notmatch '^[a-z]:\\' -or [IO.DriveInfo]::new($full.Substring(0,1)).DriveType -ne 'Fixed'){InvalidEdition 'Choose a local fixed drive.'}
        return $full.TrimEnd('\')
    }
    function Read-EditionSettings([string]$Path,[string[]]$Keys,[switch]$Optional,[switch]$Rust,[switch]$Ark){
        $map=@{}
        if(!(Test-EditionMarker $Path)){
            if($Optional -and ![IO.File]::Exists($Path) -and ![IO.Directory]::Exists($Path)){return $map}
            InvalidEdition 'The selected configuration is missing or empty. Check the active file before starting.'
        }
        if(-not ('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot 'ConfigFiles.cs') -ErrorAction Stop}
        $text=[Ecc.ConfigFiles]::Read($Path,$null).Text
        if($text -match '\x00'){InvalidEdition 'Invalid server configuration. Check the text encoding.'}
        $pattern=if($Rust){'^\s*([a-z0-9_.-]+)\s+(.*?)\s*$'}else{'^\s*([a-z0-9_.-]+)\s*=\s*(.*?)\s*$'}
        $section=''
        foreach($line in $text -split '\r\n?|\n'){
            if($Ark){
                if($line -match '^\s*\[([^\]]+)\]'){$section=$Matches[1];continue}
                if($section -notin 'ServerSettings','URL'){continue}
            }
            if($line -notmatch $pattern -or $Matches[1] -notin $Keys){continue}
            $name=$Matches[1];$value=$Matches[2]
            if($map.ContainsKey($name)){InvalidEdition 'Repeated setting in the active server configuration. Keep one value for each identity, world and port.'}
            if($Rust -and $value -match '^"([^"]+)"$'){$value=$Matches[1]}
            $map[$name]=$value
        }
        return $map
    }
    function Read-EditionPort($Value,[int]$Default=0){
        if($null -eq $Value -and $Default){return $Default}
        if([string]$Value -notmatch '^[1-9][0-9]{0,4}$' -or [int]$Value -gt 65535){InvalidEdition 'Check the game and query port settings. Use a single number from 1 to 65535 for each port.'}
        return [int]$Value
    }
    function Get-EditionArgument([string]$Name){
        $matchesForKey=@(for($i=0;$i -lt $tokens.Count;$i++){
            if($tokens[$i] -eq $Name){
                if($i+1 -ge $tokens.Count){InvalidEdition "Supply a value for $Name."}
                $tokens[$i+1].Trim('"')
            }elseif($tokens[$i].StartsWith($Name+'=',[StringComparison]::OrdinalIgnoreCase)){
                $tokens[$i].Substring($Name.Length+1).Trim('"')
            }
        })
        if($matchesForKey.Count -gt 1){InvalidEdition "Repeated $Name argument. Keep a single value."}
        if($matchesForKey.Count){return $matchesForKey[0]}
    }
    $working=if($Profile.WorkingDirectory){Resolve-EditionPath $Profile.WorkingDirectory $Root}else{$Root}
    if($working -notin $Bin,$Package -or !(Test-EditionMarker $working -Directory)){
        InvalidEdition 'Use the dedicated executable folder as the working directory, or the selected ARK installation root.'
    }
    $line=[string]$Profile.LaunchArgs
    if($line.Length -gt 8192 -or $line -match '[\x00-\x1f]' -or ($line.Length-$line.Replace('"','').Length)%2 -or
        $Profile.CaptureOutputMode -eq 'ShellRedirect'){InvalidEdition 'Use direct EXE launch with balanced quotes and native console capture.'}
    $tokens=@([Ecc.LaunchTokens]::Tokenize($line))
    # Resolve one target for editing and launch. Invalid settings must remain
    # repairable, but an editor result can never stand in for launch checks.
    switch($Id){
        bed {$config="$Bin\server.properties"}
        terraria {
            $selected=Get-EditionArgument '-config'
            if(!$selected -or $tokens -match '^-(?:world|port|worldpath|autocreate)(?:=|$)'){
                InvalidEdition 'Pass one Terraria -config file. Keep the existing world and port in that file without command-line overrides.'
            }
            $config=Resolve-EditionPath $selected $working
            if($config -notmatch '\.txt$'){InvalidEdition 'Choose the active Terraria text configuration for -config.'}
        }
        rust {
            $identity=Get-EditionArgument '+server.identity'
            if('-batchmode' -notin $tokens -or $identity -notmatch '^[a-z0-9_-][a-z0-9._-]{0,63}$' -or !$identity -or $identity.EndsWith('.')){
                InvalidEdition 'Add -batchmode and one stable +server.identity folder name for Rust.'
            }
            $config="$Bin\server\$identity\cfg\server.cfg"
        }
        default {$config="$Package\ShooterGame\Saved\Config\WindowsServer\GameUserSettings.ini"}
    }
    if($Profile.EccDesktop.config){
        $chosen=Resolve-EditionPath $Profile.EccDesktop.config $Root
        if($chosen -ne $config -and !($Id -in 'ase','asa' -and $chosen -eq "$Package\ShooterGame\Saved\Config\WindowsServer\Game.ini")){
            InvalidEdition 'The saved config path differs from the active launch configuration. Select the matching file.'
        }
    }
    if($EditorTarget){return @{edition=$Id;configPath=$config}}
    $udp=@();$tcp=@();$bindAddress='';$defaultPort=$false
    switch($Id){
        bed {
            $settings=Read-EditionSettings $config @('level-name','server-port','server-portv6','enable-rcon')
            if($settings['level-name'] -match '[\\/:*?"<>|\x00-\x1f]|[. ]$' -or ($settings.ContainsKey('level-name') -and !$settings['level-name'])){
                InvalidEdition 'Use a single local world folder name for Bedrock level-name.'
            }
            if($settings['enable-rcon'] -eq 'true' -or $Profile.EccDesktop.protocol -eq 'RCON' -or $Profile.RconPassword){
                InvalidEdition 'Bedrock cannot use a Java RCON profile. Review the selected edition and command route.'
            }
            $gamePort=Read-EditionPort $settings['server-port'] 19132
            $defaultPort=!$settings.ContainsKey('server-port')
            $udp=@($gamePort,(Read-EditionPort $settings['server-portv6'] 19133))
        }
        terraria {
            $settings=Read-EditionSettings $config @('world','port','maxplayers')
            if(!$settings.world -or $settings.world -notmatch '\.wld$' -or !(Test-EditionMarker (Resolve-EditionPath $settings.world $working))){
                InvalidEdition 'Set world to an existing local .wld file before unattended Terraria startup.'
            }
            $gamePort=Read-EditionPort $settings.port 7777
            $defaultPort=!$settings.ContainsKey('port')
            $tcp=@($gamePort)
        }
        rust {
            $settings=Read-EditionSettings $config @('server.identity','server.port','server.queryport','rcon.port','server.ip') -Optional -Rust
            if($settings.ContainsKey('server.identity') -and $settings['server.identity'] -ne $identity){InvalidEdition 'Rust identity differs between server.cfg and the command line.'}
            foreach($key in 'server.port','server.queryport','rcon.port'){
                $value=Get-EditionArgument "+$key"
                if($null -eq $value){continue}
                if($settings.ContainsKey($key) -and $settings[$key] -ne $value){InvalidEdition 'Rust ports differ between server.cfg and the command line.'}
                $settings[$key]=$value
            }
            $gamePort=Read-EditionPort $settings['server.port'] 28015
            $defaultPort=!$settings.ContainsKey('server.port')
            $cliBind=Get-EditionArgument '+server.ip'
            if($cliBind -and $settings.ContainsKey('server.ip') -and $cliBind -ne $settings['server.ip']){
                InvalidEdition 'Rust server.ip differs between the active configuration and launch options.'
            }
            $bindAddress=if($settings.ContainsKey('server.ip')){$settings['server.ip']}else{$cliBind}
            if($bindAddress){
                $address=$null
                if($bindAddress -notmatch '^[a-f0-9:.]+$' -or ![Net.IPAddress]::TryParse($bindAddress,[ref]$address)){
                    InvalidEdition 'Check the Rust server.ip bind address.'
                }
                $bindAddress=$address.ToString()
            }
            if(!$settings['server.queryport']){InvalidEdition 'Set an explicit +server.queryport for Rust, separate from the game port.'}
            $udp=@($gamePort,(Read-EditionPort $settings['server.queryport']))
            if($settings.ContainsKey('rcon.port')){$tcp=@(Read-EditionPort $settings['rcon.port'])}
        }
        default {
            $settings=Read-EditionSettings $config @('Port','QueryPort','RCONPort','RCONEnabled') -Optional -Ark
            $parts=([string]$tokens[0]).Trim('"').Split('?')
            if($parts[0] -notmatch '^[a-z0-9_][a-z0-9_./-]*$' -or $parts[0].Contains('..') -or
                ($Id -eq 'ase' -and $parts[0] -match '_WP$') -or ($Id -eq 'asa' -and $parts[0] -eq 'TheIsland')){
                InvalidEdition 'Choose a map for the selected ARK edition before launching.'
            }
            $options=@{}
            foreach($part in $parts){
                if($part -notmatch '^(Port|QueryPort|RCONPort)=(.*)$'){continue}
                if($options.ContainsKey($Matches[1])){InvalidEdition 'Repeated ARK port option.'}
                $options[$Matches[1]]=$Matches[2]
            }
            if($Id -eq 'ase'){
                if($tokens -match '^-(?:port|queryport)(?:=|$)' -or !$options.Port -or !$options.QueryPort){InvalidEdition 'Set separate Evolved ?Port and ?QueryPort options on the map.'}
                $gamePort=Read-EditionPort $options.Port
                if($gamePort -eq 65535){InvalidEdition 'Leave space for the adjacent Evolved peer port.'}
                $udp=@($gamePort,($gamePort+1),(Read-EditionPort $options.QueryPort))
            }else{
                if($options.Port -or $options.QueryPort -or $tokens -match '^-queryport(?:=|$)'){InvalidEdition 'Use Ascended -port with its own map. Remove Evolved port options.'}
                $gamePort=Read-EditionPort (Get-EditionArgument '-port')
                $udp=@($gamePort)
            }
            if(($settings.ContainsKey('Port') -and $settings.Port -ne [string]$gamePort) -or
                ($Id -eq 'ase' -and $settings.ContainsKey('QueryPort') -and $settings.QueryPort -ne $options.QueryPort) -or
                ($settings.ContainsKey('RCONPort') -and $options.ContainsKey('RCONPort') -and $settings.RCONPort -ne $options.RCONPort)){
                InvalidEdition 'ARK server INI ports differ from the launch options. Check this edition and its active WindowsServer settings.'
            }
            if($options.ContainsKey('RCONPort')){$tcp=@(Read-EditionPort $options.RCONPort)}
            elseif($settings.RCONEnabled -eq 'true'){$tcp=@(Read-EditionPort $settings.RCONPort 32330)}
        }
    }
    $ports=@($udp)+@($tcp)
    if(@($ports|Select-Object -Unique).Count -ne $ports.Count){InvalidEdition 'Use separate ports for the game, query, peer, IPv6 and command listeners.'}
    return @{edition=$Id;gamePort=$gamePort;gamePortDefaulted=$defaultPort;udp=$udp;tcp=$tcp;configPath=$config;bindAddress=[string]$bindAddress}
}

function Initialize-EccDesktopShutdown {
    param([System.Collections.IDictionary]$Profile)
    # Legacy stores may have only the prefix. An explicit game takes priority
    # over a reused prefix. Keep invalid stop settings visible for preflight.
    $game=([string]$Profile.KnownGame).Trim()
    if(!$game){
        $game=([string]$Profile.GameName).Trim()
        if($Profile.Prefix -eq 'SF'){$game='Satisfactory'}
        elseif($Profile.Prefix -eq 'HY'){$game='Hytale'}
    }
    if($game -eq 'Satisfactory' -or $Profile.SaveMethod -eq 'SatisfactoryApi'){
        # Never synthesize a named save when loading an older profile.
        $Profile.SaveMethod='none'
        $Profile.StdinSaveCommand=''
        $Profile.StdinSave=''
        $save='(?:^|[;|\r\n])\s*/*\s*(?:api\s*[:\s]\s*)?(?:server\.)?save(?:game)?(?=[\s;|]|$)'
        foreach($map in $Profile.Commands,$Profile.ExtraCommands){
            if($map -isnot [System.Collections.IDictionary]){continue}
            foreach($key in @($map.Keys)){
                $entry=$map[$key]
                if($key -match $save -or $entry.Function -match $save -or
                   $entry.Command -match $save -or $entry.StdinCommand -match $save -or
                   ($entry -is [string] -and $entry -match $save)){
                    [void]$map.Remove($key)
                }
            }
        }
        if($game -ne 'Hytale'){return}
    }
    # Retire the old pre-stop backup and keep Hytale's graceful console stop.
    if($game -ne 'Hytale'){return}
    $Profile.StopMethod='stdin'
    $Profile.SaveMethod='none'
    $Profile.StdinSaveCommand=''
    $Profile.StdinSave=''
    # Mirror Send-ServerStdin for legacy aliases and chained console commands.
    $backupPattern='(?:^|[;|\r\n])\s*/*\s*(?:api\s*[:\s]\s*)?(?:server\.)?backups?(?=[\s;|]|$)'
    foreach($map in $Profile.Commands,$Profile.ExtraCommands){
        if($map -isnot [System.Collections.IDictionary]){continue}
        foreach($key in @($map.Keys)){
            if($key -match $backupPattern -or $map[$key].Command -match $backupPattern -or
               $map[$key].StdinCommand -match $backupPattern -or $map[$key] -match $backupPattern){
                [void]$map.Remove($key)
            }
        }
    }
    if([string]::IsNullOrWhiteSpace([string]$Profile.SaveWaitSeconds)){$Profile.SaveWaitSeconds=0}
    $Profile.StdinPreferWindow=$false
    $Profile.StdinStopCommand='stop'
    $Profile.StdinStop='stop'
}

function Initialize-EccProfileSchema {
    param([System.Collections.IDictionary]$Profile)
    # Startup and later profile-store reads must assign identical defaults,
    # otherwise unchanged legacy profiles falsely fail editor conflict checks.
    _NormalizeProfileSchema -Profile $Profile
    [void](Update-EccFikaAutoEnable $Profile)
}

function _PLog {
    param(
        [string]$Msg,
        [ValidateSet('INFO','WARN','ERROR','DEBUG')][string]$Level = 'INFO'
    )

    $writeLog = Get-Command -Name 'Write-Log' -ErrorAction SilentlyContinue
    if ($writeLog) {
        try {
            Write-Log -Message $Msg -Level $Level -Source 'ProfileManager'
            return
        } catch { }
    }

    if ($Level -eq 'DEBUG') { return }

    $color = switch ($Level) {
        'ERROR' { 'Red' }
        'WARN'  { 'Yellow' }
        default { 'Cyan' }
    }
    try { Write-Host "[ProfileManager][$Level] $Msg" -ForegroundColor $color } catch { }
}

function _FormatProfileDiffValue {
    param([object]$Value)

    if ($null -eq $Value) { return '<null>' }

    $serializable = ConvertTo-SerializableObject -Obj $Value
    if ($serializable -is [string] -or $serializable -is [ValueType]) {
        $text = "$serializable"
    } else {
        try {
            $jsonText = @($serializable | ConvertTo-Json -Depth 6 -Compress)
            $text = ($jsonText -join '')
        } catch {
            $text = "$serializable"
        }
    }

    $text = ($text -replace '\s+', ' ').Trim()
    if ($text.Length -gt 160) {
        return $text.Substring(0, 160) + '...'
    }
    return $text
}

function _FlattenProfileForDiff {
    param(
        [object]$Value,
        [string]$Path = ''
    )

    $result = @{}
    $serializable = ConvertTo-SerializableObject -Obj $Value

    if ($null -eq $serializable) {
        $result[$Path] = '<null>'
        return $result
    }

    if ($serializable -is [System.Collections.IDictionary]) {
        foreach ($key in @($serializable.Keys | Sort-Object)) {
            $childPath = if ([string]::IsNullOrWhiteSpace($Path)) { [string]$key } else { "$Path.$key" }
            $childMap = _FlattenProfileForDiff -Value $serializable[$key] -Path $childPath
            foreach ($childKey in $childMap.Keys) { $result[$childKey] = $childMap[$childKey] }
        }
        return $result
    }

    if ($serializable -is [System.Collections.IEnumerable] -and $serializable -isnot [string]) {
        $result[$Path] = _FormatProfileDiffValue -Value $serializable
        return $result
    }

    $result[$Path] = _FormatProfileDiffValue -Value $serializable
    return $result
}

function _GetProfileDiffSummary {
    param(
        [object]$Before,
        [object]$After,
        [int]$MaxEntries = 25
    )

    $beforeMap = _FlattenProfileForDiff -Value $Before
    $afterMap = _FlattenProfileForDiff -Value $After
    $allKeys = @((@($beforeMap.Keys) + @($afterMap.Keys)) | Sort-Object -Unique)
    $diffs = New-Object 'System.Collections.Generic.List[string]'

    foreach ($key in $allKeys) {
        $hasBefore = $beforeMap.ContainsKey($key)
        $hasAfter = $afterMap.ContainsKey($key)
        $beforeValue = if ($hasBefore) { $beforeMap[$key] } else { '<missing>' }
        $afterValue = if ($hasAfter) { $afterMap[$key] } else { '<missing>' }

        if ($beforeValue -ne $afterValue) {
            $diffs.Add("${key}: $beforeValue -> $afterValue") | Out-Null
        }
    }

    if ($diffs.Count -le $MaxEntries) {
        return ,($diffs.ToArray())
    }

    $truncated = New-Object 'System.Collections.Generic.List[string]'
    foreach ($item in ($diffs | Select-Object -First $MaxEntries)) {
        $truncated.Add($item) | Out-Null
    }
    $truncated.Add("... $($diffs.Count - $MaxEntries) more change(s)") | Out-Null
    return ,($truncated.ToArray())
}

function Resolve-KnownGameFromFolderDetailed {
    param(
        [string]$FolderPath,
        [string]$PreferredGameName = '',
        [string]$DisplayName = '',
        $Operation
    )

    $fallbackKeys = New-Object 'System.Collections.Generic.List[string]'
    foreach ($candidateName in @($PreferredGameName, $DisplayName, (Split-Path $FolderPath -Leaf))) {
        if ([string]::IsNullOrWhiteSpace($candidateName)) { continue }
        $candidateKey = Resolve-KnownGame -FolderName $candidateName
        if ($candidateKey -and -not $fallbackKeys.Contains($candidateKey)) {
            $fallbackKeys.Add($candidateKey) | Out-Null
        }
    }

    $result = [ordered]@{
        KnownGame  = $null
        Resolution = 'generic'
        Detail     = ''
        BestScore  = 0
        Candidates = @()
    }

    if (-not (Test-Path -LiteralPath $FolderPath)) {
        if ($fallbackKeys.Count -gt 0) {
            $result.KnownGame = $fallbackKeys[0]
            $result.Resolution = 'fallback'
            $result.Detail = "Folder missing; fallback candidates=$($fallbackKeys -join ', ')"
        } else {
            $result.Detail = 'Folder missing and no fallback candidate was resolved.'
        }
        return [pscustomobject]$result
    }

    $genericHintPatterns = @(
        '^start\.bat$',
        '^start-server\.bat$',
        '^startdedicated\.bat$',
        '^server\.exe$'
    )

    $signatureMap = @{
        'ProjectZomboid' = @('ProjectZomboid64.json', 'ProjectZomboid32.json', 'media\lua', 'media\maps')
        'Hytale'         = @('HytaleServer.aot', 'Assets.zip')
        'Minecraft'      = @('server.properties', 'eula.txt')
        'Palworld'       = @('Pal\Saved\Config\WindowsServer\PalWorldSettings.ini', 'Saved\Config\WindowsServer\PalWorldSettings.ini', 'Pal\Binaries\Win64\PalServer-Win64-Shipping.exe', 'Binaries\Win64\PalServer-Win64-Shipping.exe')
        '7DaysToDie'     = @('serverconfig.xml', '7DaysToDieServer_Data\boot.config', '7DaysToDie_Data\boot.config')
        # BepInEx is shared by many Unity games (including SPT), so it is not
        # sufficient to identify Valheim on its own.
        'Valheim'        = @('valheim_server_Data\boot.config')
        'SPT'            = @('SPT_Runtime\SPT.Server.exe', 'EscapeFromTarkov.exe', 'BepInEx\plugins\spt\spt-core.dll')
        'Terraria'       = @('TerrariaServer.exe.config', 'tshock')
        'Rust'           = @('RustDedicated_Data', 'Bundles')
        'Ark'            = @('ShooterGame\Binaries\Win64', 'ShooterGame\Saved\Config')
        'Satisfactory'   = @('Engine\Binaries\Win64\FactoryServer-Win64-Shipping.exe', 'FactoryGame\Binaries\Win64\FactoryServer-Win64-Shipping.exe', 'FactoryGame\Saved\Config\WindowsServer')
    }

    $bestKey = $null
    $bestScore = 0
    $bestReasons = @()
    $candidateSummaries = New-Object 'System.Collections.Generic.List[string]'

    foreach ($key in $script:KnownGames.Keys) {
        if($Operation){$Operation.ThrowIfCancellationRequested();$Operation.Report('Checking game template: '+$key)}
        $template = $script:KnownGames[$key]
        $score = 0
        $reasons = New-Object 'System.Collections.Generic.List[string]'

        foreach ($hint in @($template.ExeHints)) {
            if ([string]::IsNullOrWhiteSpace($hint)) { continue }
            $hintName = [System.IO.Path]::GetFileName($hint).ToLowerInvariant()
            $hintScore = 120
            $nestedHintScore = 100
            if ($genericHintPatterns | Where-Object { $hintName -match $_ }) {
                $hintScore = 15
                $nestedHintScore = 10
            }
            $match = Get-ProfileDiscoveryFiles -FolderPath $FolderPath -Filter $hint -Operation $Operation | Select-Object -First 1
            if ($match) {
                $score += $hintScore
                $reasons.Add("exe(top)=$hint") | Out-Null
                break
            }
            $nestedMatch = Get-ProfileDiscoveryFiles -FolderPath $FolderPath -Filter $hint -Recurse -Operation $Operation | Select-Object -First 1
            if ($nestedMatch) {
                $score += $nestedHintScore
                $reasons.Add("exe(nested)=$hint") | Out-Null
                break
            }
        }

        if ($template.ContainsKey('Executable') -and -not [string]::IsNullOrWhiteSpace("$($template.Executable)")) {
            $exeCandidate = Join-Path $FolderPath "$($template.Executable)"
            if (Test-Path -LiteralPath $exeCandidate) {
                $score += 120
                $reasons.Add("template-exe=$($template.Executable)") | Out-Null
            }
        }

        foreach ($relativePath in @($signatureMap[$key])) {
            if ([string]::IsNullOrWhiteSpace($relativePath)) { continue }
            if (Test-Path -LiteralPath (Join-Path $FolderPath $relativePath)) {
                $score += 45
                $reasons.Add("signature=$relativePath") | Out-Null
            }
        }

        if ($fallbackKeys.Contains($key)) {
            $score += 10
            $reasons.Add('name-fallback') | Out-Null
        }

        if ($score -gt 0 -or $reasons.Count -gt 0) {
            $candidateSummaries.Add("${key}: score=$score reasons=$($reasons -join ',')") | Out-Null
        }

        if ($score -gt $bestScore) {
            $bestScore = $score
            $bestKey = $key
            $bestReasons = @($reasons.ToArray())
        }
    }

    $result.Candidates = @($candidateSummaries.ToArray())
    $result.BestScore = $bestScore

    if ($bestScore -ge 40 -and -not [string]::IsNullOrWhiteSpace($bestKey)) {
        $result.KnownGame = $bestKey
        $result.Resolution = 'signature'
        $result.Detail = if ($bestReasons.Count -gt 0) { $bestReasons -join ', ' } else { 'signature score threshold met' }
        return [pscustomobject]$result
    }

    if ($fallbackKeys.Count -gt 0) {
        $result.KnownGame = $fallbackKeys[0]
        $result.Resolution = 'fallback'
        $result.Detail = "fallback candidates=$($fallbackKeys -join ', ')"
        return [pscustomobject]$result
    }

    $result.Detail = 'no supported game signature matched'
    return [pscustomobject]$result
}

function Resolve-KnownGameFromFolder {
    param(
        [string]$FolderPath,
        [string]$PreferredGameName = '',
        [string]$DisplayName = '',
        $Operation
    )
    $details = Resolve-KnownGameFromFolderDetailed -FolderPath $FolderPath -PreferredGameName $PreferredGameName -DisplayName $DisplayName -Operation $Operation
    return $details.KnownGame
}

function Resolve-ProfileSourceFolder {
    param(
        [string]$FolderPath,
        [string]$PreferredGameName = '',
        [string]$DisplayName = '',
        $Operation
    )

    $result = [ordered]@{
        FolderPath = $FolderPath
        Reason     = 'selected-folder'
        KnownGame  = $null
        Detail     = ''
    }

    if ([string]::IsNullOrWhiteSpace($FolderPath) -or -not (Test-Path -LiteralPath $FolderPath)) {
        return [pscustomobject]$result
    }

    $selectedResolution = Resolve-KnownGameFromFolderDetailed -FolderPath $FolderPath -PreferredGameName $PreferredGameName -DisplayName $DisplayName -Operation $Operation
    $result.KnownGame = $selectedResolution.KnownGame
    $result.Detail = $selectedResolution.Detail

    $preferredKnownGame = $null
    foreach ($nameCandidate in @($PreferredGameName, $DisplayName, (Split-Path $FolderPath -Leaf))) {
        if ([string]::IsNullOrWhiteSpace($nameCandidate)) { continue }
        $resolved = Resolve-KnownGame -FolderName $nameCandidate
        if (-not [string]::IsNullOrWhiteSpace($resolved)) {
            $preferredKnownGame = $resolved
            break
        }
    }

    $searchRoots = New-Object 'System.Collections.Generic.List[string]'
    $steamCommon = Join-Path $FolderPath 'steamapps\common'
    if (Test-Path -LiteralPath $steamCommon) {
        $searchRoots.Add($steamCommon) | Out-Null
    }
    if ((Split-Path $FolderPath -Leaf).Equals('common', [System.StringComparison]::OrdinalIgnoreCase)) {
        $searchRoots.Add($FolderPath) | Out-Null
    }

    if ($searchRoots.Count -eq 0) {
        return [pscustomobject]$result
    }

    $bestChild = $null
    $bestChildResolution = $null
    $bestChildScore = [int]::MinValue

    foreach ($searchRoot in $searchRoots) {
        foreach ($child in @(Get-ChildItem -LiteralPath $searchRoot -Directory -ErrorAction SilentlyContinue)) {
            if($Operation){$Operation.ThrowIfCancellationRequested();$Operation.Report('Checking server folder: '+$child.FullName)}
            $childResolution = Resolve-KnownGameFromFolderDetailed -FolderPath $child.FullName -PreferredGameName $PreferredGameName -DisplayName $child.Name -Operation $Operation
            $candidateScore = [int]$childResolution.BestScore

            if ($preferredKnownGame -and $childResolution.KnownGame -eq $preferredKnownGame) {
                $candidateScore += 1000
            } elseif (-not [string]::IsNullOrWhiteSpace($childResolution.KnownGame)) {
                $candidateScore += 200
            }

            if ($candidateScore -gt $bestChildScore) {
                $bestChild = $child.FullName
                $bestChildResolution = $childResolution
                $bestChildScore = $candidateScore
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($bestChild)) {
        return [pscustomobject]$result
    }

    $shouldUseChild = $false
    if ($preferredKnownGame -and $bestChildResolution.KnownGame -eq $preferredKnownGame) {
        $shouldUseChild = $true
    } elseif (($selectedResolution.BestScore -lt 40 -or [string]::IsNullOrWhiteSpace($selectedResolution.KnownGame)) -and $bestChildResolution.BestScore -ge 40) {
        $shouldUseChild = $true
    }

    if (-not $shouldUseChild) {
        return [pscustomobject]$result
    }

    $result.FolderPath = $bestChild
    $result.Reason = 'steam-common-child'
    $result.KnownGame = $bestChildResolution.KnownGame
    $result.Detail = "Selected '$FolderPath' but resolved server folder '$bestChild' ($($bestChildResolution.Detail))"
    return [pscustomobject]$result
}

# =============================================================================
#  Auto-generate a profile object from a folder path (does NOT save to disk)
# =============================================================================
function _GetEccLaunchModelFailureType {
    param([Exception]$Failure)
    while ($Failure -and $Failure.InnerException -and
        ($Failure -is [Management.Automation.RuntimeException] -or $Failure -is [Reflection.TargetInvocationException])) {
        $Failure=$Failure.InnerException
    }
    if ($Failure -is [OperationCanceledException]) { return 'cancelled' }
    if ($Failure -is [ObjectDisposedException]) { return 'object_disposed' }
    if ($Failure -is [InvalidOperationException]) { return 'invalid_operation' }
    return 'other'
}

function New-GameProfile {
    param(
        [string]$FolderPath,
        [string]$GameName   = '',
        [string]$KnownGame  = '',
        [string]$Prefix     = '',
        [string]$Executable = '',
        [string]$LaunchArgs = '',
        [switch]$ForceGeneric,
        $Operation
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan1 = [Ecc.Diagnostics]::Begin('function:New-GameProfile', 'ProfileManager.psm1:1545', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        try {
        if (-not (Test-Path -LiteralPath $FolderPath)) {
        throw "Folder not found: $FolderPath"
    }

    $operatorSelected = ![string]::IsNullOrWhiteSpace($Executable)
    if (-not $ForceGeneric -and !$operatorSelected) {
        $originalFolderPath = $FolderPath
        $resolvedSourceFolder = Resolve-ProfileSourceFolder -FolderPath $FolderPath -PreferredGameName $KnownGame -DisplayName $GameName -Operation $Operation
        if ($resolvedSourceFolder -and -not [string]::IsNullOrWhiteSpace($resolvedSourceFolder.FolderPath)) {
            $FolderPath = $resolvedSourceFolder.FolderPath
            if (-not $GameName) {
                $GameName = (Split-Path $FolderPath -Leaf)
            }
            if (-not $originalFolderPath.Equals($FolderPath, [System.StringComparison]::OrdinalIgnoreCase)) {
                # Folder selection is already functional state; optional output
                # must neither expose private paths nor prevent model generation.
                try{_PLog 'ECC selected a more specific server folder using the existing discovery result. The in-memory profile will use that folder; no file has been saved.' DEBUG}catch{}
            }
        }
    }

    # Derive game name from folder name if not supplied
    if (-not $GameName) {
        $GameName = (Split-Path $FolderPath -Leaf)
    }

    # Detect the supported game from folder signatures first so custom display
    # names and renamed install folders still resolve to the correct template.
    $resolution = if ($ForceGeneric) {
        [pscustomobject]@{
            KnownGame = $null
            Resolution = 'forced-generic'
            Detail = 'Custom profile creation bypassed known-game detection.'
            BestScore = 0
            Candidates = @()
        }
    } else {
        Resolve-KnownGameFromFolderDetailed -FolderPath $FolderPath -PreferredGameName $KnownGame -DisplayName $GameName -Operation $Operation
    }
    $knownKey = if ($ForceGeneric) { $null } else { $resolution.KnownGame }
    $template = if ($knownKey) { $script:KnownGames[$knownKey] } else { $null }
    $templateGameName = if ($knownKey) { $knownKey } else { $GameName }

    # Use authored decisions rather than display names, candidate lists, paths or
    # resolver details. _PLog delegates canonical mode policy to the shared writer;
    # its absent-writer DEBUG path stays quiet instead of bypassing that policy.
    try{
        $generationDecision=if($ForceGeneric){'the caller explicitly requested a generic profile'}elseif($template){'folder discovery and the current selection matched a supported template'}else{'no supported template was selected, so the existing generic fallback is used'}
        _PLog ('ECC is generating an in-memory profile on caller thread={0}: {1}. No profile file has been saved and no server was started.' -f [Threading.Thread]::CurrentThread.ManagedThreadId,$generationDecision) DEBUG
    }catch{}

    # --- Prefix ---
    if (-not $Prefix) {
        $Prefix = if ($template) { $template.Prefix } else { Get-AutoPrefix -GameName $GameName }
    }

    # --- Executable ---
    if (-not $Executable) {
        $hints      = if ($template -and $template.ExeHints) { $template.ExeHints } else { @() }
        $Executable = Find-ServerExecutable -FolderPath $FolderPath -Hints $hints -Operation $Operation
        if (-not $Executable) {
            if ($template -and $template.Executable) { $Executable = [string]$template.Executable }
            else { $Executable = 'server.exe' }
        }
    }
    $resolvedExecutable = $Executable
    # Clearing the argument field is an explicit selection. Only an omitted
    # argument parameter may inherit a launcher or template's switches.
    $preserveLaunchArgs = $PSBoundParameters.ContainsKey('LaunchArgs')
    $explicitLaunchArgs = $LaunchArgs

    $minecraftLaunchProfile = $null
    # An explicit executable belongs to the operator. Do not borrow a different
    # wrapper's options or attach Java arguments to Bedrock.
    if ($knownKey -eq 'Minecraft' -and $Executable -notmatch '(^|[\\/])bedrock_server\.exe$' -and !$operatorSelected -and !$preserveLaunchArgs) {
        $minecraftLaunchProfile = Resolve-MinecraftLaunchProfile -FolderPath $FolderPath -DetectedExecutable $Executable -CurrentLaunchArgs $LaunchArgs -Operation $Operation
        if ($minecraftLaunchProfile) {
            $Executable = [string]$minecraftLaunchProfile.Executable
            $resolvedExecutable = $Executable
            $LaunchArgs = [string]$minecraftLaunchProfile.LaunchArgs
            $explicitLaunchArgs = $LaunchArgs
            $preserveLaunchArgs = $true
            try{_PLog 'ECC selected Minecraft launch settings using the existing resolver. Executable and argument text remain in the profile model; no process was started.' DEBUG}catch{}
        }
    }

    # --- Stop / Save methods ---
    $stopMethod = if ($template) { $template.StopMethod  } else { 'processKill' }
    $saveMethod = if ($template) { $template.SaveMethod  } else { 'none' }
    # Accept canonical field names (StdinStopCommand / StdinSaveCommand) or legacy short names
    $stdinStop  = ''
    if ($template) {
        if ($template.ContainsKey('StdinStopCommand') -and $template.StdinStopCommand) { $stdinStop = $template.StdinStopCommand }
        elseif ($template.ContainsKey('StdinStop')    -and $template.StdinStop)        { $stdinStop = $template.StdinStop }
    }
    $stdinSave  = ''
    if ($template) {
        if ($template.ContainsKey('StdinSaveCommand') -and $template.StdinSaveCommand) { $stdinSave = $template.StdinSaveCommand }
        elseif ($template.ContainsKey('StdinSave')    -and $template.StdinSave)        { $stdinSave = $template.StdinSave }
    }

    # --- Base commands (present for every game) ---
    # MUST be plain @{} not [ordered]@{} -- PS 5.1 ConvertTo-Json serializes
    # OrderedDictionary as an array of @{Key=x;Value=y} pairs, not a JSON object.
    $commands = @{
        start   = @{ Type = 'Start'   }
        stop    = @{ Type = 'Stop'    }
        restart = @{ Type = 'Restart' }
        status  = @{ Type = 'Status'  }
    }

    # --- Merge game-specific extra commands ---
    if ($template -and $template.ExtraCommands -and $template.ExtraCommands.Count -gt 0) {
        foreach ($cmd in $template.ExtraCommands.Keys) {
            $commands[$cmd] = $template.ExtraCommands[$cmd]
        }
    } else {
        # Generic fallback: safe stdin save and players status
        $commands['save']    = @{ Type = 'Status'; Command = '' }
        $commands['players'] = @{ Type = 'Status'; Command = '' }
    }

    # --- Numeric / string fields ---
    $processName  = if ($template -and $template.ProcessName)    { $template.ProcessName    } else { '' }
    $minRamGB     = if ($template -and $template.MinRamGB)       { $template.MinRamGB       } else { $null }
    $maxRamGB     = if ($template -and $template.MaxRamGB)       { $template.MaxRamGB       } else { $null }
    $saveWaitSecs = if ($template -and $template.SaveWaitSeconds) { $template.SaveWaitSeconds } else { 15 }
    $rconPort     = if ($template -and $template.RconPort)       { $template.RconPort       } else { 0  }
    $telnetHost   = if ($template -and $template.TelnetHost)     { $template.TelnetHost     } else { '' }
    $telnetPort   = if ($template -and $template.TelnetPort)     { $template.TelnetPort     } else { 0  }
    $telnetPass   = if ($template -and $template.TelnetPassword) { $template.TelnetPassword } else { '' }
    $steamAppId   = if ($template -and $template.SteamAppId)     { $template.SteamAppId     } else { '' }
    $configRoot   = if ($template -and $template.ConfigRoot)     {
        [Environment]::ExpandEnvironmentVariables("$($template.ConfigRoot)")
    } else { '' }
    if ([string]::IsNullOrWhiteSpace($configRoot)) { $configRoot = $FolderPath }

    # For games that store configs in multiple locations (e.g. Satisfactory stores
    # primary configs in %LOCALAPPDATA% AND secondary configs in the install folder)
    # we build a ConfigRoots array holding all valid paths.  The GUI Config Editor
    # iterates this list and shows a dropdown when more than one root exists.
    #
    # Use a typed List then call .ToArray() at the end.
    # PS += on @() produces a decorated PSObject array that ConvertTo-Json
    # serializes as "@{Count=N; value=System.Object[]}" instead of a JSON array.
    $configRootsList = New-Object 'System.Collections.Generic.List[string]'
    if (-not [string]::IsNullOrWhiteSpace($configRoot)) {
        $configRootsList.Add([string]$configRoot)
    }
    # Satisfactory: also expose the WindowsServer subfolder inside the install folder
    if ($knownKey -eq 'Satisfactory') {
        $sfSecondary = [System.IO.Path]::Combine([string]$FolderPath, 'FactoryGame', 'Saved', 'Config', 'WindowsServer')
        if ($sfSecondary -and -not $configRootsList.Contains($sfSecondary)) {
            $configRootsList.Add([string]$sfSecondary)
        }
    }
    # Plain string array - ConvertTo-Json serializes this correctly as a JSON array
    $configRoots = $configRootsList.ToArray()

    # Build ServerLogPath from template sub-dir + filename, rooted in FolderPath.
    # For PZ the log lives outside the install folder entirely, so we handle it specially.
    $serverLogPath  = ''
    $serverLogRoot  = ''
    $logStrategy    = if ($template -and $template.LogStrategy) { $template.LogStrategy } else { 'SingleFile' }

    switch ($logStrategy) {

        'SPTSessionFolder' {
            $serverLogRoot = if (-not [string]::IsNullOrWhiteSpace($FolderPath)) {
                Join-Path $FolderPath $template.ServerLogSubDir
            } else { '' }
            $serverLogPath = ''
        }

        'PZSessionFolder' {
            # Root = %USERPROFILE%\Zomboid\Logs
            # Reader finds newest date-named subfolder, tails *_DebugLog-server.txt + *_user.txt
            $serverLogRoot = Join-Path $env:USERPROFILE 'Zomboid\Logs'
            $serverLogPath = ''
        }

        'ValheimUserFolder' {
            # Root = %AppData%\..\LocalLow\IronGate\Valheim
            # Valheim writes outside the install folder entirely
            $localLow = _GetWindowsLocalLowPath
            if (-not [string]::IsNullOrWhiteSpace($localLow)) {
                $serverLogRoot = Join-Path $localLow 'IronGate\Valheim'
            }
            $serverLogPath = Join-Path $serverLogRoot 'valheim_server.log'
        }

        'NewestFile' {
            # Log filename is dynamic (timestamped). Reader opens newest *.log in the folder.
            if ($template -and $template.ServerLogSubDir -and $template.ServerLogSubDir -ne '') {
                $serverLogRoot = Join-Path $FolderPath $template.ServerLogSubDir
            } else {
                $serverLogRoot = $FolderPath
            }
            # Store the known preferred filename - reader falls back to newest *.log if missing
            $preferredFile = if ($template -and $template.ServerLogFile -and
                                 $template.ServerLogFile -ne '*.log') { $template.ServerLogFile } else { '' }
            $serverLogPath = if ($preferredFile) { Join-Path $serverLogRoot $preferredFile } else { '' }
        }

        default {
            # SingleFile - fixed path relative to install folder
            if ($template -and $template.ServerLogFile -and $template.ServerLogFile -ne '') {
                if ($template.ServerLogSubDir -and $template.ServerLogSubDir -ne '') {
                    $serverLogPath = Join-Path $FolderPath (Join-Path $template.ServerLogSubDir $template.ServerLogFile)
                } else {
                    $serverLogPath = Join-Path $FolderPath $template.ServerLogFile
                }
                $serverLogRoot = Split-Path $serverLogPath -Parent
            }
        }
    }

    # Inject launch args from template when none supplied by caller.
    # Check template.LaunchArgs first (direct), then DefaultLaunchArgs (legacy).
    if (!$preserveLaunchArgs -and [string]::IsNullOrWhiteSpace($LaunchArgs) -and $template) {
        if ($template.ContainsKey('LaunchArgs') -and -not [string]::IsNullOrWhiteSpace($template.LaunchArgs)) {
            $LaunchArgs = $template.LaunchArgs
        } elseif ($template.ContainsKey('DefaultLaunchArgs') -and -not [string]::IsNullOrWhiteSpace($template.DefaultLaunchArgs)) {
            $LaunchArgs = $template.DefaultLaunchArgs
        }
    }

    # Build LaunchArgState from catalog (if available) so new profiles start with full toggles.
    $launchArgState = $null
    $launchModelOutcome='not_requested';$launchModelPhase='initial';$launchModelFailure='none'
    if (-not $ForceGeneric) {
        try {
            $launchArgState = Build-LaunchArgState -GameName $templateGameName -LaunchArgs $LaunchArgs
            if ($launchArgState) {
                $LaunchArgs = Build-LaunchArgsFromState -GameName $templateGameName -State $launchArgState
                $launchModelOutcome=if($launchArgState.Args.Count -eq 0){'raw_preserved'}else{'model_ready'}
            } else {
                $launchModelOutcome='rebuild_failed';$launchModelFailure='other'
            }
        } catch {
            $launchArgState = $null
            $launchModelOutcome='rebuild_failed'
            $launchModelFailure=_GetEccLaunchModelFailureType $_.Exception
        }
    }
    # Preserve the initial accepted outcome even if defaults subsequently recover
    # or replace it. No arguments, defaults, identities or error text are emitted.
    try{[Ecc.Diagnostics]::LaunchModelOutcome('initial',$launchModelOutcome,$launchModelFailure,($null -ne $launchArgState),($launchModelOutcome -eq 'raw_preserved'))}catch{}

    # Build a human-readable note for the GUI
    $logPathNote = switch ($logStrategy) {
        'PZSessionFolder'    { "PZ logs are under: $serverLogRoot`nReader auto-finds newest session subfolder and tails *_DebugLog-server.txt + *_user.txt." }
        'ValheimUserFolder'  { "Valheim logs are at: $serverLogPath`n(Outside install folder - written by the game engine)" }
        'NewestFile'         { "Logs folder: $serverLogRoot`nReader opens the newest *.log file found there." }
        default              { if ([string]::IsNullOrWhiteSpace($serverLogPath)) { "Log path could not be auto-detected. Set ServerLogPath manually." } else { '' } }
    }

    $profile = [ordered]@{
        GameName            = $GameName
        Prefix              = $Prefix.ToUpper()
        KnownGame           = if ($knownKey) { $knownKey } else { '' }
        Executable          = $Executable
        FolderPath          = $FolderPath
        LaunchArgs          = $LaunchArgs
        LaunchArgState      = $launchArgState
        StopMethod          = $stopMethod
        ProcessName         = $processName
        HideConsoleWindow   = if ($template -and $null -ne $template.HideConsoleWindow) { [bool]$template.HideConsoleWindow } else { $false }
        StdinStopCommand    = $stdinStop
        SaveMethod          = $saveMethod
        StdinSaveCommand    = $stdinSave
        SaveWaitSeconds     = $saveWaitSecs
        RconHost            = '127.0.0.1'
        RconPort            = $rconPort
        RconPassword        = ''
        TelnetHost          = $telnetHost
        TelnetPort          = $telnetPort
        TelnetPassword      = $telnetPass
        SteamAppId          = $steamAppId
        MinRamGB            = $minRamGB
        MaxRamGB            = $maxRamGB
        BlockStartIfRamPercentUsed = 0
        BlockStartIfFreeRamBelowGB = 0
        StartupTimeoutSeconds = if ($template -and $null -ne $template.StartupTimeoutSeconds) { [int]$template.StartupTimeoutSeconds } else { 300 }
        ShutdownIfNoPlayersAfterStartupMinutes = 0
        ShutdownIfEmptyAfterLastPlayerLeavesMinutes = 0
        EnableAutoRestart   = $true
        ProcessPriority     = 'Default'
        RestartDelaySeconds = 10
        MaxRestartsPerHour  = 5
        LogStrategy         = $logStrategy
        ServerLogRoot       = $serverLogRoot
        ServerLogPath       = $serverLogPath
        ServerLogNote       = $logPathNote
        ConfigRoot          = $configRoot
        ConfigRoots         = $configRoots
        Commands            = $commands
        MinecraftLaunchType = if ($minecraftLaunchProfile) { "$($minecraftLaunchProfile.LaunchType)" } else { '' }
        MinecraftLaunchSource = if ($minecraftLaunchProfile) { "$($minecraftLaunchProfile.SourceFile)" } else { '' }
        MinecraftLaunchDetail = if ($minecraftLaunchProfile) { "$($minecraftLaunchProfile.Detail)" } else { '' }
        AOTCache            = if ($template -and $template.AOTCache)   { $template.AOTCache }   else { '' }
        AssetFile           = if ($template -and $template.AssetFile)  { $template.AssetFile }  else { '' }
        BackupDir           = if ($template -and $template.BackupDir)  { $template.BackupDir }  else { '' }
        # --- REST API (Palworld) ---
        RestEnabled     = if ($template) { $template.RestEnabled } else { $false }
        RestHost        = if ($template) { $template.RestHost    } else { '' }
        RestPort        = if ($template) { $template.RestPort    } else { 0  }
        RestPassword    = ''   # always blank; filled from INI at runtime
        RestProtocol    = if ($template) { $template.RestProtocol } else { 'http' }
        RestPollOnlyWhenRunning = $true

        # --- SATISFACTORY HTTPS API ---
        # Token generated via: server.GenerateAPIToken  (in the in-game console tab)
        # Leave blank if launching with -ini:Engine:[SystemSettings]:FG.DedicatedServer.AllowInsecureLocalAccess=1
        SatisfactoryApiHost  = if ($template -and $template.SatisfactoryApiHost) { $template.SatisfactoryApiHost } else { '127.0.0.1' }
        SatisfactoryApiPort  = if ($template -and $template.SatisfactoryApiPort) { $template.SatisfactoryApiPort } else { 7777 }
        SatisfactoryApiToken = ''   # user fills this in the Profile Editor after generating it

        # --- LOGGING (extra fields) ---
        ServerLogSubDir = if ($template -and $template.ServerLogSubDir) { $template.ServerLogSubDir } else { '' }
        ServerLogFile   = if ($template -and $template.ServerLogFile)   { $template.ServerLogFile   } else { '' }

        # --- EXTRA COMMANDS (already merged into Commands, but store raw template too) ---
        # Deep-copy each entry as a plain @{} so we never hold a reference to the
        # in-memory template (which would mutate it on profile edits).
        ExtraCommands   = if ($template -and $template.ExtraCommands) {
                              $ec = @{}
                              foreach ($k in $template.ExtraCommands.Keys) {
                                  $ecDef = $template.ExtraCommands[$k]
                                  $ecCopy = @{}
                                  foreach ($ek in $ecDef.Keys) { $ecCopy[$ek] = $ecDef[$ek] }
                                  $ec[$k] = $ecCopy
                              }
                              $ec
                          } else { @{} }

        # --- EXECUTABLE HINTS ---
        # Force to plain [string[]] - PS arrays built with @() or += can carry
        # PSObject decoration that ConvertTo-Json emits as "@{Count=N; value=...}"
        ExeHints        = if ($template -and $template.ExeHints) {
                              [string[]]@($template.ExeHints)
                          } else { [string[]]@() }

    }

    # Apply shipped defaults when no user profiles exist yet
    $defaults = if ($ForceGeneric) { $null } else { _FindDefaultProfileForGame -GameName $templateGameName }
    if ($defaults) {
        _ApplyDefaultProfileValues -Profile $profile -Defaults $defaults

        # Keep install-specific executable detection and any explicit launch args
        # supplied by the caller. Defaults should shape generated profiles, but
        # they should not override values that came from the selected folder or
        # an explicit Add Game choice.
        if (-not [string]::IsNullOrWhiteSpace($resolvedExecutable)) {
            $profile.Executable = $resolvedExecutable
        }
        if ($preserveLaunchArgs) {
            $profile.LaunchArgs = $explicitLaunchArgs
        }

        # If defaults provide an explicit LaunchArgs string, keep that exact
        # string and only rebuild the editor state from it.
        if ($preserveLaunchArgs) {
            try {
                $profile.LaunchArgState = Build-LaunchArgState -GameName $templateGameName -LaunchArgs $profile.LaunchArgs
                $launchModelPhase='defaults';$launchModelOutcome=if($null -eq $profile.LaunchArgState){'rebuild_failed'}elseif($profile.LaunchArgState.Args.Count -eq 0){'raw_preserved'}else{'model_ready'};$launchModelFailure=if($launchModelOutcome -eq 'rebuild_failed'){'other'}else{'none'}
            } catch { $launchModelPhase='defaults';$launchModelOutcome='rebuild_failed';$launchModelFailure=_GetEccLaunchModelFailureType $_.Exception }
        } elseif (($defaults.Keys -contains 'LaunchArgs') -and -not [string]::IsNullOrWhiteSpace("$($profile.LaunchArgs)")) {
            try {
                $profile.LaunchArgState = Build-LaunchArgState -GameName $templateGameName -LaunchArgs $profile.LaunchArgs
                $launchModelPhase='defaults';$launchModelOutcome=if($null -eq $profile.LaunchArgState){'rebuild_failed'}elseif($profile.LaunchArgState.Args.Count -eq 0){'raw_preserved'}else{'model_ready'};$launchModelFailure=if($launchModelOutcome -eq 'rebuild_failed'){'other'}else{'none'}
            } catch { $launchModelPhase='defaults';$launchModelOutcome='rebuild_failed';$launchModelFailure=_GetEccLaunchModelFailureType $_.Exception }
        } elseif ($profile.LaunchArgState) {
            try {
                $profile.LaunchArgs = Build-LaunchArgsFromState -GameName $templateGameName -State $profile.LaunchArgState
                $launchModelPhase='defaults';$launchModelOutcome=if($profile.LaunchArgState.Args.Count -eq 0){'raw_preserved'}else{'model_ready'};$launchModelFailure='none'
            } catch { $launchModelPhase='defaults';$launchModelOutcome='rebuild_failed';$launchModelFailure=_GetEccLaunchModelFailureType $_.Exception }
        } elseif ($profile.LaunchArgs) {
            try {
                $profile.LaunchArgState = Build-LaunchArgState -GameName $templateGameName -LaunchArgs $profile.LaunchArgs
                $profile.LaunchArgs = Build-LaunchArgsFromState -GameName $templateGameName -State $profile.LaunchArgState
                $launchModelPhase='defaults';$launchModelOutcome=if($null -eq $profile.LaunchArgState){'rebuild_failed'}elseif($profile.LaunchArgState.Args.Count -eq 0){'raw_preserved'}else{'model_ready'};$launchModelFailure=if($launchModelOutcome -eq 'rebuild_failed'){'other'}else{'none'}
            } catch { $launchModelPhase='defaults';$launchModelOutcome='rebuild_failed';$launchModelFailure=_GetEccLaunchModelFailureType $_.Exception }
        }
    }

    # Bedrock is a native server. Do not carry Java flags or the Java process name
    # from the Java Edition defaults into its saved launch instructions.
    if ($knownKey -eq 'Minecraft' -and [IO.Path]::GetFileName($resolvedExecutable) -eq 'bedrock_server.exe') {
        $profile.ProcessName='bedrock_server'
        $profile.LaunchArgs=[string]$explicitLaunchArgs
        $profile.LaunchArgState=$null
        $profile.ExeHints=[string[]]@('bedrock_server.exe')
        $profile.SaveMethod='none'
        $profile.StdinSaveCommand=''
        $profile.RconPort=0
        $profile.ExtraCommands=@{}
        foreach($key in 'save','players'){[void]$profile.Commands.Remove($key)}
        $profile.DisableFileTail=$true
        $profile.ServerLogRoot=$profile.ServerLogPath=$profile.ServerLogFile=$profile.ServerLogSubDir=$profile.ServerLogNote=''
    }
    if($knownKey -eq 'Ark'){
        $leaf=[IO.Path]::GetFileName($resolvedExecutable)
        if($leaf -in 'ShooterGameServer.exe','ArkAscendedServer.exe'){
            $profile.ProcessName=[IO.Path]::GetFileNameWithoutExtension($leaf)
            $profile.ExeHints=[string[]]@($leaf)
        }
        $profile.EnableAutoRestart=$false
        $profile.ScheduledRestartEnabled=$false
    }
    _NormalizeProfileSchema -Profile $profile

    [void](Update-EccFikaAutoEnable $profile)
    # This is a final accepted in-memory outcome. It does not expose or retain
    # LaunchArgs, definitions, defaults, editor controls, save status or start state.
    try{[Ecc.Diagnostics]::LaunchModelOutcome($(if($launchModelPhase -eq 'defaults'){'defaults'}else{'final'}),$launchModelOutcome,$launchModelFailure,($null -ne $profile.LaunchArgState),($launchModelOutcome -eq 'raw_preserved'))}catch{}
    # Recursive before/after copies and value diffs served diagnostics only.
    # Keep them off the functional path even with Debug enabled: model values,
    # credentials and arguments are not a safe log payload, and formatter/sink
    # failure cannot invalidate this prepared object. Defaults/normalization and
    # the caller's existing persistence/operation owners remain unchanged.
    try{_PLog ('ECC prepared the in-memory profile on caller thread={0}; fields={1}, defaults selected={2}, editor model supplied={3}. Persistence and UI application remain pending; no server was started.' -f [Threading.Thread]::CurrentThread.ManagedThreadId,$profile.Count,[bool]$defaults,($null -ne $profile.LaunchArgState)) DEBUG}catch{}
    return $( $__eccDiagResult1 = $profile; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan1, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan1) }
    }

# =============================================================================
#  Safety validator - raises if a single command definition is unsafe
# =============================================================================
function Test-CommandSafety {
    param([string]$CmdName, [hashtable]$CmdDef)

    # Build a combined text string of all values to scan
    $allValues = @($CmdName)
    if ($CmdDef -is [System.Collections.IDictionary]) {
        foreach ($v in $CmdDef.Values) {
            if ($null -ne $v) { $allValues += "$v" }
        }
    }
    $allText = ($allValues -join ' ').ToLower()

    # Reject {player} placeholder
    if ($allText -match $script:ForbiddenPlaceholder) {
        throw "UNSAFE: Command '$CmdName' contains a {player} placeholder."
    }

    # Reject forbidden keywords (whole-word match to avoid false positives)
    foreach ($kw in $script:ForbiddenKeywords) {
        if ($allText -match "\b$([regex]::Escape($kw))\b") {
            throw "UNSAFE: Command '$CmdName' contains forbidden keyword '$kw'."
        }
    }

    return $true
}

# =============================================================================
#  Validate an entire profile's command set
# =============================================================================
function Test-ProfileSafety {
    param([hashtable]$Profile)

    if ($null -eq $Profile -or $null -eq $Profile.Commands) { return $true }

    $errors = [System.Collections.Generic.List[string]]::new()

    foreach ($cmdName in $Profile.Commands.Keys) {
        $def = $Profile.Commands[$cmdName]
        # ConvertTo-Hashtable may return an ordered dict; cast for Test-CommandSafety
        $defHt = if ($def -is [System.Collections.IDictionary]) { $def } else { @{} }
        try   { Test-CommandSafety -CmdName $cmdName -CmdDef $defHt | Out-Null }
        catch { $errors.Add($_.Exception.Message) }
    }

    if ($errors.Count -gt 0) {
        throw "Profile '$($Profile.GameName)' failed safety check:`n$($errors -join "`n")"
    }
    return $true
}


# =============================================================================
#  SERIALIZATION HELPER
#
#  PS 5.1 ConvertTo-Json has two silent corruption bugs that destroy nested
#  objects in profile JSON files:
#
#  1. [ordered]@{} / OrderedDictionary  -> serialized as an array of
#     @{Key=x; Value=y} pairs instead of a JSON object.
#
#  2. Arrays built with @() or += that carry PSObject decoration  ->
#     serialized as "@{Count=N; value=System.Object[]}" string.
#
#  This helper recursively converts the entire object graph to only the
#  plain types that ConvertTo-Json handles correctly:
#    - [hashtable]          for any dictionary / ordered-dict / PSCustomObject
#    - [object[]] / scalar  for arrays and primitives
#
#  Call it on the profile hashtable immediately before ConvertTo-Json.
# =============================================================================
function ConvertTo-SerializableObject {
    param([object]$Obj)

    if ($null -eq $Obj) { return $null }

    # Any dictionary type -> plain [hashtable]
    if ($Obj -is [System.Collections.IDictionary]) {
        $h = @{}
        foreach ($key in $Obj.Keys) {
            $h[[string]$key] = ConvertTo-SerializableObject -Obj $Obj[$key]
        }
        return $h
    }

    # PSCustomObject (e.g. result of ConvertFrom-Json) -> plain [hashtable]
    # PSObject also matches wrapped arrays/scalars from ConvertFrom-Json.
    # Only a real JSON object should become a property dictionary.
    if ($Obj -is [System.Management.Automation.PSCustomObject]) {
        $props = $Obj.PSObject.Properties
        if ($props -and $props.Count -gt 0) {
            $h = @{}
            foreach ($prop in $props) {
                $h[$prop.Name] = ConvertTo-SerializableObject -Obj $prop.Value
            }
            return $h
        }
    }

    # Any enumerable except string -> plain [object[]]
    if ($Obj -is [System.Collections.IEnumerable] -and $Obj -isnot [string]) {
        $list = New-Object 'System.Collections.Generic.List[object]'
        foreach ($item in $Obj) {
            $list.Add((ConvertTo-SerializableObject -Obj $item))
        }
        return ,($list.ToArray())
    }

    # Scalar (string, int, bool, double, etc.) - return as-is
    return $Obj
}

# =============================================================================
#  Save a profile hashtable to the Profiles folder as JSON
# =============================================================================
function _AssertProfileStructure {
    param([hashtable]$Profile)
    if($Profile.ProcessPriority -and $Profile.ProcessPriority -notin @('Default','Idle','BelowNormal','Normal','AboveNormal','High','RealTime')){
        throw 'Cannot save profile: invalid ProcessPriority.'
    }

    foreach ($field in @('Commands', 'ExtraCommands')) {
        $commands = $Profile[$field]
        if ($null -eq $commands) { continue }
        if ($commands -is [System.Collections.IDictionary]) {
            $definitions = @($commands.Values)
        } elseif ($commands -is [System.Management.Automation.PSCustomObject]) {
            $definitions = @($commands.PSObject.Properties | ForEach-Object { $_.Value })
        } else {
            throw "Cannot save profile: $field must be a command object, not text or an array."
        }
        foreach ($definition in $definitions) {
            if ($definition -isnot [System.Collections.IDictionary] -and
                $definition -isnot [System.Management.Automation.PSCustomObject]) {
                throw "Cannot save profile: $field contains a damaged command definition."
            }
        }
    }

    # A single path string is supported for older profiles, as well as arrays.
    if ($null -ne $Profile.ConfigRoots) {
        foreach ($root in @($Profile.ConfigRoots)) {
            if ($root -isnot [string] -or $root -match '^\s*@\{') {
                throw 'Cannot save profile: ConfigRoots must contain folder paths, not serialized object properties.'
            }
        }
    }
}

function Save-GameProfile {
    param(
        [hashtable]$Profile,
        [string]$ProfilesDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'Profiles')
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan2 = [Ecc.Diagnostics]::Begin('function:Save-GameProfile', 'ProfileManager.psm1:2099', $null)
        # This caller-owned representation can be a staging file. Preserve the
        # normalization and UTF8 write contract; final commit/readback and UI
        # application belong to the caller. Diagnostic value diffs must neither
        # publish profile values nor prevent the requested write.
        $representation=@{OwnerId=[guid]::NewGuid().ToString('N');Started=[datetime]::UtcNow;Clock=[Diagnostics.Stopwatch]::StartNew();Phase='validation';Phases=@{};Normalized=$false;WriteAttempted=$false;WriteReturned=$false;ResultReady=$false;PrimaryFailure=$null;ReportingFailure=$null;ObserverFailure=$null}
        $representationPhase=[Diagnostics.Stopwatch]::StartNew()
        try {
            try{[Ecc.Diagnostics]::ProfileRepresentationBoundary($representation,'started')}catch{$representation.ObserverFailure=$_}
            try{
                _AssertProfileStructure -Profile $Profile
                _NormalizeProfileSchema -Profile $Profile
                $representation.Normalized=$true
                Test-ProfileSafety -Profile $Profile | Out-Null
            }finally{$representation.Phases.validation=$representationPhase.Elapsed.TotalMilliseconds}
            $representation.Phase='directory';$representationPhase.Restart()
            try{
                $appRoot=Split-Path -Parent $PSScriptRoot
                if (-not [System.IO.Path]::IsPathRooted($ProfilesDir)) {$ProfilesDir = Join-Path $appRoot $ProfilesDir}
                $ProfilesDir=[IO.Path]::GetFullPath($ProfilesDir)
                [Ecc.Diagnostics]::AssertPortableWrite($appRoot,$ProfilesDir)
                # Validate the prospective profile before staging or publishing it.
                $ownedProfiles=Join-Path $appRoot 'Profiles'
                if($ProfilesDir -eq $ownedProfiles -or $ProfilesDir.StartsWith($ownedProfiles+'\',[StringComparison]::OrdinalIgnoreCase)){
                    . (Join-Path $appRoot 'Desktop\WorkerTiming.ps1') -StorageOnly
                    Assert-EccGameSeparation $appRoot $Profile
                }
                $safeName = ($Profile.GameName -replace '[\\/:*?"<>|]', '_') -replace '\s+', '_'
                $outPath = Join-Path $ProfilesDir "$safeName.json"
                [Ecc.Diagnostics]::AssertPortableWrite($appRoot,$outPath)
                [void][IO.Directory]::CreateDirectory($ProfilesDir)
            }finally{$representation.Phases.directory=$representationPhase.Elapsed.TotalMilliseconds}
            try{
                $representation.Phase='serialization';$representationPhase.Restart()
                try{
                    # JSON text stays private input to the existing write. This
                    # conversion preserves dictionary and decorated-array shape.
                    $serializable=ConvertTo-SerializableObject -Obj $Profile
                    $json=$serializable | ConvertTo-Json -Depth 10
                }finally{$representation.Phases.serialization=$representationPhase.Elapsed.TotalMilliseconds}
                $representation.Phase='write';$representationPhase.Restart();$representation.WriteAttempted=$true
                try{$json | Set-Content -LiteralPath $outPath -Encoding UTF8 -Force;$representation.WriteReturned=$true}finally{$representation.Phases.write=$representationPhase.Elapsed.TotalMilliseconds}
            }catch{
                $representation.PrimaryFailure=$_.Exception;$originalWriteRecord=$_
                # Reporting must not replace the original error. A failed write
                # may have partial effects; neither notice nor receipt promises
                # rollback, readback verification or automatic cleanup.
                try{Write-Host "[ProfileManager] ERROR saving profile: $originalWriteRecord" -ForegroundColor Red}catch{$representation.ReportingFailure=$_.Exception}
                throw $originalWriteRecord
            }
            $representation.Phase='result';$representationPhase.Restart()
            try{
                $__eccDiagResult2=$outPath
                try{[Ecc.Diagnostics]::ResultObject($__eccDiagSpan2,$__eccDiagResult2)}catch{if(-not $representation.ObserverFailure){$representation.ObserverFailure=$_}}
                $representation.ResultReady=$true
                return $__eccDiagResult2
            }finally{$representation.Phases.result=$representationPhase.Elapsed.TotalMilliseconds}
        }catch{
            if(-not $representation.PrimaryFailure){$representation.PrimaryFailure=$_.Exception}
            try{[Ecc.Diagnostics]::Error($__eccDiagSpan2,$_.Exception.GetType().FullName,$_.FullyQualifiedErrorId)}catch{if(-not $representation.ObserverFailure){$representation.ObserverFailure=$_}}
            try{$_.Exception.Data['Ecc.ProfileRepresentationReceipt']=$representation}catch{}
            throw
        }finally{
            $representation.Clock.Stop();$representation.Ended=[datetime]::UtcNow;$representation.ElapsedMs=$representation.Clock.Elapsed.TotalMilliseconds
            try{[Ecc.Diagnostics]::ProfileRepresentationBoundary($representation,'finished')}catch{if(-not $representation.ObserverFailure){$representation.ObserverFailure=$_}}
            try{[Ecc.Diagnostics]::End($__eccDiagSpan2)}catch{if(-not $representation.ObserverFailure){$representation.ObserverFailure=$_}}
        }
    }

# =============================================================================
#  Load all profiles from disk and return a prefix-keyed hashtable
# =============================================================================
function Get-AllProfiles {
    param([string]$ProfilesDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'Profiles'))
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan3 = [Ecc.Diagnostics]::Begin('function:Get-AllProfiles', 'ProfileManager.psm1:2155', $null)
        try {
        $profiles = @{}
    if (-not [IO.Path]::IsPathRooted($ProfilesDir)) { $ProfilesDir = Join-Path (Split-Path -Parent $PSScriptRoot) $ProfilesDir }
    if (-not (Test-Path -LiteralPath $ProfilesDir)) { return $( $__eccDiagResult3 = $profiles; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan3, $__eccDiagResult3); $__eccDiagResult3 ) }

    Get-ChildItem -LiteralPath $ProfilesDir -Filter '*.json' -ErrorAction SilentlyContinue |
    ForEach-Object {
        try {
            $raw = Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            $p   = ConvertTo-Hashtable -Object $raw
            _NormalizeProfileSchema -Profile $p
            [void](Update-EccFikaAutoEnable $p)
            Test-ProfileSafety -Profile $p | Out-Null
            $profiles[$p.Prefix.ToUpper()] = $p
            _PLog 'ECC read and validated a profile into the caller snapshot.' DEBUG
        } catch {
            Write-Host "[ProfileManager] WARN - Skipped $($_.Name): $_" -ForegroundColor Yellow
        }
    }
    return $( $__eccDiagResult3 = $profiles; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan3, $__eccDiagResult3); $__eccDiagResult3 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan3, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan3) }
    }

# =============================================================================
#  Helper: Recursively convert PSCustomObject (from ConvertFrom-Json) to
#  ordered hashtable so all profile access is dictionary-style throughout.
# =============================================================================
function ConvertTo-Hashtable {
    param([object]$Object)

    if ($null -eq $Object) { return $null }

    # Use a case-insensitive hashtable for ALL dictionary conversions.
    # This ensures $profile.Commands["restart"] works regardless of the
    # casing used in JSON keys, and that ConvertTo-Json serializes the
    # result correctly as a JSON object (not as an array of key-value pairs,
    # which is what PS5.1 does with [ordered]@{} / OrderedDictionary).
    if ($Object -is [System.Collections.IDictionary]) {
        $hash = New-Object 'System.Collections.Hashtable' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($key in $Object.Keys) {
            $hash[[string]$key] = ConvertTo-Hashtable -Object $Object[$key]
        }
        return $hash
    }
    elseif ($Object -is [System.Management.Automation.PSCustomObject]) {
        # PSCustomObject from ConvertFrom-Json: convert every property recursively.
        $hash = New-Object 'System.Collections.Hashtable' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($prop in $Object.PSObject.Properties) {
            $hash[$prop.Name] = ConvertTo-Hashtable -Object $prop.Value
        }
        return $hash
    }
    elseif ($Object -is [System.Collections.IEnumerable] -and
            -not ($Object -is [string])) {
        return ,(@($Object | ForEach-Object { ConvertTo-Hashtable -Object $_ }))
    }
    else {
        return $Object
    }
}

# =============================================================================
#  Launch Argument Catalog Helpers
# =============================================================================
Import-Module (Join-Path $PSScriptRoot CatalogCache.psm1) -ErrorAction Stop
$script:ProfileCatalogState=New-EccCatalogCacheState -Notice {param($level,$message) _PLog $message $level}
$script:LaunchArgCatalog = $null

function Set-EccPreparedLaunchCatalog {
    param([hashtable]$Catalog,$PreparedUtc)
    if(-not $Catalog -or $Catalog.Games -isnot [Collections.IDictionary]){throw 'Prepared launch catalog requires a Games dictionary.'}
    $script:LaunchArgCatalog=$Catalog
    $script:LaunchCatalogPreparedUtc=if($PreparedUtc -is [datetime]){$PreparedUtc.ToUniversalTime()}else{[datetime]::UtcNow}
    Set-EccCacheObservation $script:ProfileCatalogState launch read hit 1
}

function Get-LaunchArgCatalog {
    param([switch]$PreparedOnly,[switch]$Health)
    if($Health){
        $last=$script:ProfileCatalogState.Slots.launch_read
        $ready=$null -ne $script:LaunchArgCatalog
        $age=if($ready -and $script:LaunchCatalogPreparedUtc){([datetime]::UtcNow-$script:LaunchCatalogPreparedUtc).TotalMilliseconds}
        return @{Generation=[long]$last.Generation;UsableInMemory=$ready;AgeMs=$age;Outcome=if($ready){'prepared'}elseif($last){$last.Outcome}else{'unprepared'}}
    }
    if ($script:LaunchArgCatalog) { return $script:LaunchArgCatalog }
    if ($PreparedOnly) { return $null }
    $path=Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Config\LaunchArgCatalog.json'
    $cat=Read-EccCatalogCache $script:ProfileCatalogState launch -Shape object -RequiredField Games -Locate {param($file)$file} -Arguments @($path)
    if($null -eq $cat){return $null}
    $script:LaunchArgCatalog=ConvertTo-Hashtable -Object $cat
    $script:LaunchCatalogPreparedUtc=[datetime]::UtcNow
    return $script:LaunchArgCatalog
}

function _NormalizeGameKey([string]$name) {
    if ([string]::IsNullOrWhiteSpace($name)) { return '' }
    return ($name -replace '[^a-zA-Z0-9]', '').ToLowerInvariant()
}

function Resolve-LaunchArgGameKey {
    param([string]$GameName)
    $cat = Get-LaunchArgCatalog
    if (-not $cat -or -not $cat.Games) { return $null }
    $target = _NormalizeGameKey $GameName
    foreach ($k in $cat.Games.Keys) {
        if ((_NormalizeGameKey $k) -eq $target) { return $k }
    }
    return $null
}

function Get-LaunchArgDefinitions {
    param([string]$GameName)
    $cat = Get-LaunchArgCatalog
    if (-not $cat -or -not $cat.Games) { return $null }
    $key = Resolve-LaunchArgGameKey -GameName $GameName
    if ($key -and $cat.Games.ContainsKey($key)) {
        return $cat.Games[$key].Args
    }
    return $null
}

# Return merged launch arg definitions across ALL games
function Get-AllLaunchArgDefinitions {
    $cat = Get-LaunchArgCatalog
    if (-not $cat -or -not $cat.Games) { return $null }

    $merged = @{}
    foreach ($g in $cat.Games.Keys) {
        $args = $cat.Games[$g].Args
        if (-not $args) { continue }
        foreach ($def in @($args)) {
            if (-not $def -or -not $def.Key) { continue }
            $k = $def.Key.ToLowerInvariant()
            if (-not $merged.ContainsKey($k)) {
                $merged[$k] = $def
            }
        }
    }

    return @($merged.Values)
}

# =============================================================================
#  Default Profile Overlay (use existing profile as defaults for new ones)
# =============================================================================
function _FindDefaultProfileForGame {
    param([string]$GameName)
    if ([string]::IsNullOrWhiteSpace($GameName)) { return $null }
    $path=Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Config\DefaultProfileTemplates.json'
    $raw=Read-EccCatalogCache $script:ProfileCatalogState defaults -Shape object -Locate {param($file)$file} -Arguments @($path)
    if($null -eq $raw){return $null}
    $target=_NormalizeGameKey $GameName
    $ht=ConvertTo-Hashtable -Object $raw
    foreach($k in $ht.Keys){
        $profile=$ht[$k]
        if($profile.GameName -and (_NormalizeGameKey ([string]$profile.GameName)) -eq $target){return $profile}
    }
    return $null
}

function _ApplyDefaultProfileValues {
    param([System.Collections.IDictionary]$Profile, [System.Collections.IDictionary]$Defaults)
    if (-not $Profile -or -not $Defaults) { return }

    $exclude = @('GameName','FolderPath','Prefix')
    $copy = ConvertTo-SerializableObject -Obj $Defaults
    foreach ($k in $copy.Keys) {
        if ($exclude -contains $k) { continue }
        $value = $copy[$k]
        if ($null -eq $value) { continue }
        if ($value -is [string] -and [string]::IsNullOrWhiteSpace($value)) { continue }
        if ($value -is [System.Collections.IDictionary] -and $value.Count -eq 0) { continue }
        if ($value -is [System.Collections.IEnumerable] -and $value -isnot [string]) {
            if (@($value).Count -eq 0) { continue }
        }
        $Profile[$k] = $copy[$k]
    }

    _RefreshGeneratedProfileDerivedFields -Profile $Profile
}

function _RefreshGeneratedProfileDerivedFields {
    param([System.Collections.IDictionary]$Profile)

    if (-not $Profile) { return }

    $hasGameName = ($Profile.Keys -contains 'GameName')
    $hasFolderPath = ($Profile.Keys -contains 'FolderPath')
    $hasConfigRoot = ($Profile.Keys -contains 'ConfigRoot')
    $hasLogStrategy = ($Profile.Keys -contains 'LogStrategy')
    $hasServerLogSubDir = ($Profile.Keys -contains 'ServerLogSubDir')
    $hasServerLogFile = ($Profile.Keys -contains 'ServerLogFile')
    $hasServerLogRoot = ($Profile.Keys -contains 'ServerLogRoot')

    $gameName = if ($hasGameName) { "$($Profile.GameName)" } else { '' }
    # Display labels are editable. Derive installation-specific roots from
    # the bound game so a custom label cannot drop or add a sibling path.
    $gameKey = if($Profile.KnownGame){_NormalizeGameKey $Profile.KnownGame}else{_NormalizeGameKey $gameName}
    $folderPath = if ($hasFolderPath) { "$($Profile.FolderPath)" } else { '' }

    $configRoot = ''
    if ($hasConfigRoot -and -not [string]::IsNullOrWhiteSpace("$($Profile.ConfigRoot)")) {
        $configRoot = "$($Profile.ConfigRoot)"
    } elseif (-not [string]::IsNullOrWhiteSpace($folderPath)) {
        $configRoot = $folderPath
    }
    if (-not [string]::IsNullOrWhiteSpace($configRoot)) {
        $configRoot = [Environment]::ExpandEnvironmentVariables($configRoot)
        $Profile['ConfigRoot'] = $configRoot
    }

    $configRootsList = New-Object 'System.Collections.Generic.List[string]'
    if (-not [string]::IsNullOrWhiteSpace($configRoot)) {
        $configRootsList.Add($configRoot)
    }
    if ($gameKey -eq 'satisfactory' -and -not [string]::IsNullOrWhiteSpace($folderPath)) {
        $sfSecondary = [System.IO.Path]::Combine($folderPath, 'FactoryGame', 'Saved', 'Config', 'WindowsServer')
        if (-not [string]::IsNullOrWhiteSpace($sfSecondary) -and -not $configRootsList.Contains($sfSecondary)) {
            $configRootsList.Add($sfSecondary)
        }
    }
    $Profile['ConfigRoots'] = $configRootsList.ToArray()

    $logStrategy = if ($hasLogStrategy -and -not [string]::IsNullOrWhiteSpace("$($Profile.LogStrategy)")) {
        "$($Profile.LogStrategy)"
    } else {
        'SingleFile'
    }
    $serverLogSubDir = if ($hasServerLogSubDir) { "$($Profile.ServerLogSubDir)" } else { '' }
    $serverLogFile = if ($hasServerLogFile) { "$($Profile.ServerLogFile)" } else { '' }
    $serverLogRoot = ''
    $serverLogPath = ''

    switch ($logStrategy) {
        'SPTSessionFolder' {
            $serverLogRoot = if (-not [string]::IsNullOrWhiteSpace($folderPath)) {
                Join-Path $folderPath $serverLogSubDir
            } else { '' }
            $serverLogPath = ''
        }

        'PZSessionFolder' {
            $serverLogRoot = Join-Path $env:USERPROFILE 'Zomboid\Logs'
            $serverLogPath = ''
        }

        'ValheimUserFolder' {
            $localLow = _GetWindowsLocalLowPath
            if (-not [string]::IsNullOrWhiteSpace($localLow)) {
                $serverLogRoot = Join-Path $localLow 'IronGate\Valheim'
            }
            $serverLogPath = Join-Path $serverLogRoot 'valheim_server.log'
        }

        'NewestFile' {
            if (-not [string]::IsNullOrWhiteSpace($folderPath)) {
                if (-not [string]::IsNullOrWhiteSpace($serverLogSubDir)) {
                    $serverLogRoot = Join-Path $folderPath $serverLogSubDir
                } else {
                    $serverLogRoot = $folderPath
                }
            } elseif ($hasServerLogRoot) {
                $serverLogRoot = "$($Profile.ServerLogRoot)"
            }

            $preferredFile = ''
            if (-not [string]::IsNullOrWhiteSpace($serverLogFile) -and
                -not $serverLogFile.StartsWith('*') -and
                -not $serverLogFile.StartsWith('$')) {
                $preferredFile = $serverLogFile
            }

            if (-not [string]::IsNullOrWhiteSpace($serverLogRoot) -and -not [string]::IsNullOrWhiteSpace($preferredFile)) {
                $serverLogPath = Join-Path $serverLogRoot $preferredFile
            }
        }

        default {
            if (-not [string]::IsNullOrWhiteSpace($folderPath) -and -not [string]::IsNullOrWhiteSpace($serverLogFile)) {
                if (-not [string]::IsNullOrWhiteSpace($serverLogSubDir)) {
                    $serverLogPath = Join-Path $folderPath (Join-Path $serverLogSubDir $serverLogFile)
                } else {
                    $serverLogPath = Join-Path $folderPath $serverLogFile
                }
                $serverLogRoot = Split-Path $serverLogPath -Parent
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($serverLogRoot) -or $logStrategy -eq 'PZSessionFolder') {
        $Profile['ServerLogRoot'] = $serverLogRoot
    }
    $Profile['ServerLogPath'] = $serverLogPath
}

if(-not ('Ecc.LaunchTokens' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot 'LaunchTokens.cs')}
function _TokenizeLaunchArgs {
    param([string]$ArgsLine)
    return [Ecc.LaunchTokens]::Tokenize($ArgsLine)
}

function _UnquoteArgValue {
    param([string]$Value)
    if ($null -eq $Value) { return $Value }
    $v = "$Value"
    if ($v.Length -ge 2 -and $v.StartsWith('"') -and $v.EndsWith('"')) {
        return $v.Substring(1, $v.Length - 2) -replace '\\"', '"'
    }
    return $v
}

function Build-LaunchArgState {
    param(
        [string]$GameName,
        [string]$LaunchArgs
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan4 = [Ecc.Diagnostics]::Begin('function:Build-LaunchArgState', 'ProfileManager.psm1:2474', $null)
        try {
        $defs = Get-LaunchArgDefinitions -GameName $GameName
    if (-not $defs) {
        $fallback = if ($null -ne $LaunchArgs) { "$LaunchArgs" } else { '' }
        return $( $__eccDiagResult4 = @{ Args = @{}; CustomArgs = $fallback }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan4, $__eccDiagResult4); $__eccDiagResult4 )
    }

    $state = @{
        Args        = @{}
        CustomArgs  = ''
        UnknownArgs = @()
    }

    $defMap = @{}
    $groupMap = @{}
    foreach ($def in $defs) {
        if (-not $def.Key) { continue }
        $defMap[$def.Key.ToLowerInvariant()] = $def
        if ($def.Type -eq 'flaggroup' -and $def.Keys) {
            foreach ($k in $def.Keys) {
                $groupMap["$k".ToLowerInvariant()] = $def
            }
        }
    }

    $tokens = @(_TokenizeLaunchArgs -ArgsLine $LaunchArgs)
    $customParts = New-Object 'System.Collections.Generic.List[string]'

    for ($i = 0; $i -lt $tokens.Count; $i++) {
        $tok = $tokens[$i]
        if (-not $tok) { continue }

        $candidateKey = ($tok -split '=', 2)[0].ToLowerInvariant()
        if ($tok.StartsWith('-') -or $defMap.ContainsKey($candidateKey) -or $groupMap.ContainsKey($candidateKey)) {
            $key = $tok
            $val = $null
            $usedEquals = $false

            if ($tok -match '^([^=]+)=(.*)$') {
                $key = $matches[1]
                $val = $matches[2]
                $usedEquals = $true
            } else {
                $takesValue = -not $groupMap.ContainsKey($candidateKey)
                if ($defMap.ContainsKey($candidateKey) -and $defMap[$candidateKey].Type -in @('flag','flaggroup')) {
                    $takesValue = $false
                }
                if ($takesValue -and $i + 1 -lt $tokens.Count -and
                    (-not $tokens[$i + 1].StartsWith('-') -or $tokens[$i + 1] -match '^-\d+(?:\.\d+)?$')) {
                    $val = $tokens[$i + 1]
                    $i++
                }
            }

            $keyLower = $key.ToLowerInvariant()

            if ($groupMap.ContainsKey($keyLower)) {
                $def = $groupMap[$keyLower]
                $state.Args[$def.Key] = @{ Enabled = $true }
                continue
            }

            if ($defMap.ContainsKey($keyLower)) {
                $def = $defMap[$keyLower]
                $entry = @{ Enabled = $true }
                if ($def.Type -ne 'flag' -and $def.Type -ne 'flaggroup') {
                    $entry.Value = _UnquoteArgValue $val
                }
                $state.Args[$def.Key] = $entry
                continue
            }

            # Unknown argument - keep as toggle
            $entry = @{ Enabled = $true }
            if ($null -ne $val) { $entry.Value = _UnquoteArgValue $val }
            $state.Args[$key] = $entry
            # Track original format so we can rebuild
            $state.UnknownArgs += @{
                Key        = $key
                Value      = if ($entry.ContainsKey('Value')) { $entry.Value } else { $null }
                UsedEquals = $usedEquals
            }
            continue
        }

        # Non-flag token - preserve as-is
        $customParts.Add($tok) | Out-Null
    }

    foreach ($def in $defs) {
        if (-not $def.Key) { continue }
        if (-not $state.Args.ContainsKey($def.Key)) {
            $entry = @{ Enabled = $false }
            if ($def.Default) { $entry.Value = "$($def.Default)" }
            $state.Args[$def.Key] = $entry
        }
    }

    $state.CustomArgs = ($customParts -join ' ').Trim()
    return $( $__eccDiagResult4 = $state; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan4, $__eccDiagResult4); $__eccDiagResult4 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan4, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan4) }
    }

function Build-LaunchArgsFromState {
    param(
        [string]$GameName,
        [hashtable]$State
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan5 = [Ecc.Diagnostics]::Begin('function:Build-LaunchArgsFromState', 'ProfileManager.psm1:2589', $null)
        try {
        if (-not $State) { return $( $__eccDiagResult5 = ''; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan5, $__eccDiagResult5); $__eccDiagResult5 ) }
    $defs = Get-LaunchArgDefinitions -GameName $GameName
    if (-not $defs) {
        if ($State.CustomArgs) { return $( $__eccDiagResult5 = "$($State.CustomArgs)"; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan5, $__eccDiagResult5); $__eccDiagResult5 ) }
        return $( $__eccDiagResult5 = ''; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan5, $__eccDiagResult5); $__eccDiagResult5 )
    }

    $parts = New-Object 'System.Collections.Generic.List[string]'

    foreach ($def in $defs) {
        if (-not $def.Key) { continue }
        if (-not $State.Args -or -not $State.Args.ContainsKey($def.Key)) { continue }
        $entry = $State.Args[$def.Key]
        if (-not $entry -or -not $entry.Enabled) { continue }

        if ($def.Type -eq 'flag') {
            $parts.Add($def.Key) | Out-Null
            continue
        }
        if ($def.Type -eq 'flaggroup' -and $def.Keys) {
            foreach ($k in $def.Keys) {
                $parts.Add($k) | Out-Null
            }
            continue
        }

        $val = if ($entry.ContainsKey('Value')) { "$($entry.Value)" } else { '' }
        if ([string]::IsNullOrWhiteSpace($val)) { continue }
        $qMode = if ($def.Quote) { "$($def.Quote)" } else { 'auto' }
        $vOut = $val
        if ($qMode -eq 'always' -or ($qMode -eq 'auto' -and $vOut -match '\s')) {
            $vOut = '"' + ($vOut -replace '"','\"') + '"'
        }

        if ($def.Style -eq 'equals') {
            $parts.Add("$($def.Key)=$vOut") | Out-Null
        } else {
            $parts.Add($def.Key) | Out-Null
            $parts.Add($vOut) | Out-Null
        }
    }

    # Append unknown args that are toggled on
    $known = @{}
    foreach ($def in $defs) {
        if ($def.Key) { $known[$def.Key.ToLowerInvariant()] = $true }
    }

    # Build a map for UnknownArgs formatting
    $unknownMap = @{}
    if ($State.UnknownArgs) {
        foreach ($ua in @($State.UnknownArgs)) {
            if ($ua -and $ua.Key) { $unknownMap[$ua.Key] = $ua }
        }
    }

    if ($State.Args) {
        foreach ($k in $State.Args.Keys) {
            if (-not $k) { continue }
            if ($known.ContainsKey($k.ToLowerInvariant())) { continue }
            $entry = $State.Args[$k]
            if (-not $entry -or -not $entry.Enabled) { continue }

            $val = $null
            if ($entry.ContainsKey('Value')) { $val = $entry.Value }
            $vOut = $val
            if ($null -ne $vOut -and "$vOut" -match '\s') {
                $vOut = '"' + ("$vOut" -replace '"','\"') + '"'
            }

            $usedEquals = $false
            if ($unknownMap.ContainsKey($k) -and $unknownMap[$k].UsedEquals -eq $true) {
                $usedEquals = $true
            }

            if ($usedEquals -and $null -ne $vOut) {
                $parts.Add("$k=$vOut") | Out-Null
            } elseif ($null -eq $vOut -or "$vOut" -eq '') {
                $parts.Add($k) | Out-Null
            } else {
                $parts.Add($k) | Out-Null
                $parts.Add($vOut) | Out-Null
            }
        }
    }

    $custom = if ($State.CustomArgs) { "$($State.CustomArgs)".Trim() } else { '' }
    if ($custom) { $parts.Add($custom) | Out-Null }

    return $( $__eccDiagResult5 = ($parts -join ' ').Trim(); [Ecc.Diagnostics]::ResultObject($__eccDiagSpan5, $__eccDiagResult5); $__eccDiagResult5 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan5, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan5) }
    }

# =============================================================================
#  Return the list of all known game keys (used by GUI to show template info)
# =============================================================================
function Get-EccSevenDaysLauncherPlan {
    # The active-path resolver supplies exactly one verified config. Do not
    # search siblings or fall back to serverconfig.xml on a failed read.
    param([System.Collections.IDictionary]$Profile,[string]$Arguments,[string]$ConfigPath)
    try{
        if(!('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot 'ConfigFiles.cs') -ErrorAction Stop}
        if([IO.Path]::GetExtension($ConfigPath) -ine '.xml'){throw 'extension'}
        $data=[Ecc.ConfigFiles]::ReadExistingConfig($ConfigPath,$null)
        if($data.Text -match '<!DOCTYPE'){throw 'doctype'}
        $xml=[xml]::new()
        $xml.XmlResolver=$null
        $xml.LoadXml($data.Text)
        if($xml.DocumentElement.Name -cne 'ServerSettings' -or $xml.DocumentElement.NamespaceURI){throw 'root'}
    }catch{
        throw [IO.InvalidDataException]::new('Check the selected 7 Days to Die configuration. Use an existing readable ServerSettings XML file without document type declarations.')
    }
    $limits=@{ServerPort=65535;ServerMaxPlayerCount=9999}
    $values=@{}
    foreach($node in $xml.SelectNodes('/ServerSettings/property')){
        $key=$node.GetAttribute('name')
        if(!$limits.ContainsKey($key)){continue}
        $text=$node.GetAttribute('value')
        if($values.ContainsKey($key) -or $text -notmatch '^[0-9]{1,5}\z' -or [int]$text -lt 1 -or [int]$text -gt $limits[$key]){
            throw [IO.InvalidDataException]::new("Use one valid positive $key value in the selected 7 Days to Die XML.")
        }
        $values[$key]=[int]$text
    }
    $seen=@{}
    $tokens=[Ecc.LaunchTokens]::Tokenize($Arguments)
    for($i=0;$i -lt $tokens.Length;$i++){
        $switch=$tokens[$i].Replace('"','')
        if($switch -notmatch '^(--?(?:ServerPort|ServerMaxPlayerCount|port|server-port)|\+server\.port)(?:=(.*))?\z'){continue}
        $key=if($Matches[1].TrimStart('-') -eq 'ServerMaxPlayerCount'){'ServerMaxPlayerCount'}else{'ServerPort'}
        $value=if($switch.Contains('=')){$Matches[2]}elseif(++$i -lt $tokens.Length){$tokens[$i].Replace('"','')}
        if($seen.ContainsKey($key) -or $value -notmatch '^[0-9]{1,5}\z' -or !$values.ContainsKey($key) -or [int]$value -ne $values[$key]){
            throw [IO.InvalidDataException]::new("Check the $key launch switch. Keep one value matching the selected 7 Days to Die XML, or remove the switch.")
        }
        $seen[$key]=$true
    }
    $saved=@{ServerPort=@($Profile.ServerPort,$Profile.GamePort,$Profile.EccDesktop.port)
        ServerMaxPlayerCount=@($Profile.ServerMaxPlayerCount,$Profile.MaxPlayers,$Profile.EccDesktop.capacity)}
    foreach($key in $saved.Keys){
        foreach($value in $saved[$key]){
            if($null -eq $value -or $value -is [string] -and !$value.Length){continue}
            if([string]$value -notmatch '^[0-9]{1,5}\z' -or !$values.ContainsKey($key) -or [int]$value -ne $values[$key]){
                throw [IO.InvalidDataException]::new("Reconcile the saved $key and the selected 7 Days to Die XML before starting.")
            }
        }
    }
    return @{port=$values.ServerPort;capacity=$values.ServerMaxPlayerCount;hash=$data.Hash;contentHash=$data.ContentHash}
}
function Get-EccProfileMemoryPlan {
    param([hashtable]$Profile)
    $exe=[string]$Profile.Executable
    $pzBatch=(_GetKnownGameFromProfile $Profile) -eq 'ProjectZomboid' -and $exe -match '^(?:StartServer64(?:_nosteam)?|ProjectZomboidServer)\.bat\z'
    $supported=$exe -match '\.jar$' -or $exe -ieq 'java' -or $exe -ieq 'java.exe'
    $plan=@{Supported=($supported -or $pzBatch);Mode=$(if($pzBatch){'PzBatch'}elseif($supported){'DirectJava'}else{'Unsupported'});Enabled=($supported -or ($pzBatch -and $Profile.PzHeapOverrideEnabled -is [bool] -and $Profile.PzHeapOverrideEnabled));Error='';JvmArguments='';MinimumGB=$null;MaximumGB=$null}
    if($pzBatch -and $null -ne $Profile.PzHeapOverrideEnabled -and $Profile.PzHeapOverrideEnabled -isnot [bool]){
        $plan.Error='Review the Project Zomboid heap override switch before launching.';return $plan
    }
    if($pzBatch -and -not $plan.Enabled){return $plan}
    $supported=$plan.Supported
    if(-not $supported){return $plan}
    foreach($bound in @(@('MinRamGB','MinimumGB','-Xms'),@('MaxRamGB','MaximumGB','-Xmx'))){
        $text=([string]$Profile[$bound[0]]).Trim()
        if(-not $text){continue}
        $number=0
        if($Profile[$bound[0]] -is [array] -or $text -notmatch '^[0-9]+$' -or -not [int]::TryParse($text,[ref]$number) -or $number -lt 1 -or $number -gt 512){$plan.Error='Initial and maximum Java heap must be whole GiB from 1 to 512, or blank.';return $plan}
        $plan[$bound[1]]=$number
        $plan.JvmArguments+=($bound[2]+$number+'G ')
    }
    $plan.JvmArguments=$plan.JvmArguments.Trim()
    if($plan.MinimumGB -and $plan.MaximumGB -and $plan.MinimumGB -gt $plan.MaximumGB){$plan.Error='Initial Java heap cannot exceed maximum Java heap.';return $plan}
    # Quotes can split a single JVM option. Normalize only for conflict checks.
    $rawOptions=([string]$Profile.LaunchArgs).Replace('"','')
    $heapOption='(?:^|\s)(?:-Xm[sx]|-XX:(?:InitialHeapSize|MaxHeapSize|VMOptionsFile|Flags)=)'
    if($exe -match '\.jar$' -and $rawOptions -match $heapOption){$plan.Error='JAR launch arguments follow the JAR filename and cannot set JVM heap. Move heap settings into the ECC Java heap fields.';return $plan}
    if($plan.JvmArguments -or $pzBatch){
        # Keep existing raw-only setups intact. Combining fields with hidden/raw
        # JVM settings cannot establish precedence reliably, so require one source.
        if($rawOptions -match $heapOption -or $rawOptions -match '(?:^|\s)@'){$plan.Error='Use either the Java heap fields or JVM memory or option-file arguments in Launch Arguments. Clear the conflicting source first.';return $plan}
        foreach($name in @('_JAVA_OPTIONS','JAVA_TOOL_OPTIONS','JDK_JAVA_OPTIONS')){
            $options=([string][Environment]::GetEnvironmentVariable($name,'Process')).Replace('"','').Replace("'","")
            if($options -match $heapOption -or $options -match '(?:^|\s)@'){$plan.Error='Java environment options contain heap settings or an option file. Remove that conflict before using ECC heap fields.';return $plan}
        }
    }
    return $plan
}
function Test-EccPzGameServerLayout([string]$Text){
    # The GameServer BAT shipped with the client has no initial heap bound.
    # Allow its options and environment reset only with this vendor layout.
    $lines=@($Text -split '\r?\n' | Where-Object {$_.Trim()})
    if($lines.Count -ne 6 -or $lines[0].Trim() -ine '@setlocal enableextensions' -or
       $lines[1].Trim() -ine '@cd /d "%~dp0"' -or $lines[2].Trim() -ine 'SET _JAVA_OPTIONS=' -or
       $lines[3].Trim() -ine 'SET PZ_CLASSPATH=./;projectzomboid.jar' -or $lines[5].Trim() -ine 'PAUSE'){
        return $false
    }
    $command=$lines[4].Trim() -creplace '\s+',' '
    $vendor=$command -creplace ' (?:-Xms[0-9]+[kKmMgG]? )?-Xmx[0-9]+[kKmMgG]? ',' HEAP '
    if($vendor -ceq $command -or $vendor -cne '".\jre64\bin\java.exe" --enable-native-access=ALL-UNNAMED --add-exports=java.base/jdk.internal.misc=ALL-UNNAMED -XX:+UseZGC -XX:-CreateCoredumpOnCrash -XX:-OmitStackTraceInFastThrow HEAP -XX:+UseZGC -Djava.library.path=./natives/;./natives/win64/;./ -cp %PZ_CLASSPATH% zombie.network.GameServer'){
        return $false
    }
    return $true
}
function ConvertTo-EccPzHeapLauncher {
    param([hashtable]$Profile,[string]$Text)
    $plan=Get-EccProfileMemoryPlan $Profile
    if($plan.Mode -ne 'PzBatch' -or -not $plan.Enabled){throw 'PZ launcher heap override is not enabled.'}
    if($plan.Error){throw $plan.Error}
    $clientServer=$Profile.Executable -ieq 'ProjectZomboidServer.bat'
    if($clientServer -and !(Test-EccPzGameServerLayout $Text)){throw 'Unsupported PZ GameServer launcher layout.'}
    # Intentionally support the supplied single-line jre64 launcher contract.
    # Refuse wrappers/branching instead of guessing which JVM command is effective.
    $javaLine=$null;$javaCount=0;$classPathValue=$null
    foreach($line in ($Text -split '\r?\n')){
        if(-not $line.Trim()){continue}
        if($line -match '^\s*"\.\\jre64\\bin\\java\.exe"\s+.*\s+zombie\.network\.GameServer(?:\s|$)'){
            $javaCount++;$javaLine=$line
            $safe=$line.Replace('%PZ_CLASSPATH%','CLASSPATH').Replace('%1','ARG1').Replace('%2','ARG2')
            if($safe -match '[%&|<>^!]' -or $safe -match '\r|\n'){throw 'Unsupported PZ JVM command syntax.'}
        }elseif($clientServer -and $line.Trim() -ieq 'SET _JAVA_OPTIONS='){
            continue
        }elseif(-not $javaCount -and $line -match '^\s*@?SET PZ_CLASSPATH=([^%&|<>^!]+)$'){
            $classPathValue=$Matches[1].TrimEnd()
        }elseif($line -notmatch '^\s*@?(?:setlocal enableextensions|cd /d "%~dp0"|SET PZ_CLASSPATH=[^%&|<>^!]+|PAUSE|REM(?:\s.*)?|::.*)\s*$'){
            throw 'PZ launcher contains unsupported commands; no heap override was generated.'
        }
    }
    if($javaCount -ne 1){throw 'PZ launcher must contain exactly one supported JVM server command.'}
    $initial=[regex]::Matches($javaLine,'(?i)(?<!\S)-Xms([0-9]+)([KMG]?)(?=\s|$)')
    $maximum=[regex]::Matches($javaLine,'(?i)(?<!\S)-Xmx([0-9]+)([KMG]?)(?=\s|$)')
    $hasInitial=$initial.Count -eq 1
    if((!$hasInitial -and (!$clientServer -or $initial.Count)) -or $maximum.Count -ne 1 -or $javaLine -match '(?i)-XX:(?:InitialHeapSize|MaxHeapSize|VMOptionsFile|Flags)=|(?:^|\s)@') {throw 'PZ launcher has missing, duplicate or conflicting heap options.'}
    # After the main class, -Xms/-Xmx are game arguments and cannot set the heap.
    $mainClass=[regex]::Match($javaLine,'(?<!\S)zombie\.network\.GameServer(?=\s|$)')
    if(-not $mainClass.Success -or ($hasInitial -and $initial[0].Index -gt $mainClass.Index) -or $maximum[0].Index -gt $mainClass.Index){
        throw 'PZ launcher heap options must precede the GameServer main class.'
    }
    # A flag inside a quoted property or consumed by -cp is data. Accept only
    # standalone JVM options and a single argument per classpath switch.
    $prefix=$javaLine.Substring(0,$mainClass.Index) -replace '^\s*"[^"]+"\s+',''
    # Batch substitutes positional arguments even inside quoted properties.
    # Check the raw prefix before masking quoted strings for tokenization.
    if($prefix -match '%[12]'){throw 'Unsupported PZ positional argument before the main class.'}
    if($prefix -match '\\"|%[12]|[\x00-\x08\x0B-\x1F]'){throw 'Unsupported PZ JVM argument expansion or quoting.'}
    if($prefix.Contains('%PZ_CLASSPATH%') -and (-not $classPathValue -or $classPathValue -match '^[\-@]|"')){
        throw 'Ambiguous PZ classpath expansion.'
    }
    $masked=$prefix -replace '"[^"]*"','QUOTED'
    $expectedFlags=$initial.Count+1
    if($masked.Contains('"') -or [regex]::Matches($masked,'(?<!\S)-Xm[sx][0-9]+[KkMmGg]?(?=\s|$)').Count -ne $expectedFlags){
        throw 'PZ launcher requires standalone JVM heap options.'
    }
    $needsPath=$false
    foreach($token in ($masked.Trim() -split '\s+')){
        if($needsPath){
            if($token -ceq '%PZ_CLASSPATH%'){
                if($classPathValue -match '\s'){throw 'Ambiguous PZ classpath expansion.'}
            }elseif($token -match '^[-@]|%'){throw 'Invalid PZ classpath argument.'}
            $needsPath=$false
        }elseif($token -cin @('-cp','-classpath','--class-path')){
            $needsPath=$true
        }elseif($clientServer -and $token -cin '--enable-native-access=ALL-UNNAMED','--add-exports=java.base/jdk.internal.misc=ALL-UNNAMED'){
            continue
        }elseif($token -cnotmatch '^-(?:D|X)' -or $token.Contains('%')){
            throw 'Unsupported PZ JVM option or alternate main class.'
        }
    }
    if($needsPath){throw 'Missing PZ classpath argument.'}
    # Quoting a whole option or part of its name does not hide it from Java.
    # Only use the unquoted view to detect conflicts, never to rewrite offsets.
    $optionView=$javaLine.Replace('"','')
    if([regex]::Matches($optionView,'(?i)(?<!\S)-Xm[sx]').Count -ne $expectedFlags -or
       $optionView -match '(?i)(?<!\S)(?:@|-XX:(?:InitialHeapSize|MaxHeapSize|VMOptionsFile|Flags)=)'){
        throw 'PZ launcher has ambiguous heap options.'
    }
    $values=@()
    foreach($match in @($initial[0],$maximum[0])){
        if(!$match){$values+=$null;continue}
        $multiplier=switch($match.Groups[2].Value.ToUpperInvariant()){'K'{1024L} 'M'{1048576L} 'G'{1073741824L} default{1L}}
        $value=0L
        if(-not [long]::TryParse($match.Groups[1].Value,[ref]$value) -or $value -le 0 -or $value -gt ([long]::MaxValue/$multiplier)){throw 'Invalid PZ launcher heap size.'}
        $values+=($value*$multiplier)
    }
    $effectiveMin=if($plan.MinimumGB){[long]$plan.MinimumGB*1073741824L}else{$values[0]}
    $effectiveMax=if($plan.MaximumGB){[long]$plan.MaximumGB*1073741824L}else{$values[1]}
    if($effectiveMin -gt $effectiveMax){throw 'PZ initial heap exceeds maximum heap, including bounds inherited from the launcher.'}
    $replacement=$javaLine
    if($plan.MinimumGB){
        $flag='-Xms'+$plan.MinimumGB+'G'
        if($hasInitial){$replacement=$replacement.Remove($initial[0].Index,$initial[0].Length).Insert($initial[0].Index,$flag)}
        else{$replacement=$replacement.Insert($maximum[0].Index,$flag+' ')}
    }
    # Locate maximum again because changing the initial flag may shift its offset.
    $maxMatch=[regex]::Match($replacement,'(?i)(?<!\S)-Xmx[0-9]+[KMG]?(?=\s|$)')
    if($plan.MaximumGB){$replacement=$replacement.Remove($maxMatch.Index,$maxMatch.Length).Insert($maxMatch.Index,('-Xmx'+$plan.MaximumGB+'G'))}
    $location=[regex]::Match($Text,('(?m)^'+[regex]::Escape($javaLine)+'(?=\r?$)'))
    if(-not $location.Success){throw 'PZ launcher command location could not be established.'}
    @{Text=$Text.Remove($location.Index,$location.Length).Insert($location.Index,$replacement);InitialBytes=$effectiveMin;MaximumBytes=$effectiveMax;SourceInitialBytes=$values[0];SourceMaximumBytes=$values[1]}
}
function Get-KnownGameKeys {
    return @($script:KnownGames.Keys)
}

Export-ModuleMember -Function `
    Get-EccFikaInstallation, Update-EccFikaAutoEnable, Set-EccFikaManualChoice, `
    Get-EccSevenDaysLauncherPlan, ConvertTo-EccPzHeapLauncher, Get-EccProfileMemoryPlan, New-GameProfile, Save-GameProfile, Get-AllProfiles, Initialize-EccProfileSchema, Initialize-EccDesktopShutdown, Assert-EccDesktopServerFiles, `
    Assert-EccEditionIdentity, `
    Test-ProfileSafety, Test-CommandSafety, `
    Get-AutoPrefix, Find-ServerExecutable, `
    Resolve-KnownGame, Resolve-KnownGameFromFolder, ConvertTo-Hashtable, Get-KnownGameKeys, `
    ConvertTo-SerializableObject, `
    Get-LaunchArgCatalog, Set-EccPreparedLaunchCatalog, Get-LaunchArgDefinitions, Get-AllLaunchArgDefinitions, `
    Build-LaunchArgState, Build-LaunchArgsFromState

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ProfileManager' $script:eccImportClock $false}
