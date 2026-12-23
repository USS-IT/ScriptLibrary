#!/usr/bin/env bash
# =============================================================================
# Claude Code cloud environment setup: PowerShell design & test toolchain
#
# Installs:
#   - PowerShell 7 (pwsh)       via Microsoft apt repo, falling back to the
#                               official GitHub release tarball
#   - Pester 5                  test framework
#   - PSScriptAnalyzer          linting / static analysis
#   - Microsoft.PowerShell.PlatyPS  markdown help generation
#   - InvokeBuild, ModuleBuilder    build orchestration / module packaging
#   - ps-check                  helper: lint + test a repo in one command
#
# Idempotent: safe to re-run. Configurable via environment variables:
#   PWSH_VERSION   pin a version for the tarball fallback (e.g. 7.4.6)
#   PS_MODULES     space-separated module list (overrides the default set)
#   EXTRA_MODULES  space-separated modules appended to the default set
#   INSTALL_DOTNET set to 1 to also install the .NET SDK (for C# cmdlets)
# =============================================================================
set -euo pipefail

log()  { printf '\n\033[1;34m==>\033[0m %s\n' "$*"; }
warn() { printf '\033[1;33mwarning:\033[0m %s\n' "$*" >&2; }

SUDO=""
if [ "$(id -u)" -ne 0 ]; then
  command -v sudo >/dev/null 2>&1 || { echo "Need root or sudo." >&2; exit 1; }
  SUDO="sudo"
fi

export DEBIAN_FRONTEND=noninteractive

DEFAULT_MODULES="Pester PSScriptAnalyzer Microsoft.PowerShell.PlatyPS InvokeBuild ModuleBuilder"
PS_MODULES="${PS_MODULES:-$DEFAULT_MODULES} ${EXTRA_MODULES:-}"

# -----------------------------------------------------------------------------
# 1. Base packages
# -----------------------------------------------------------------------------
log "Installing base packages"
$SUDO apt-get update -qq
$SUDO apt-get install -y -qq --no-install-recommends \
  ca-certificates curl git gnupg jq unzip less apt-transport-https

# -----------------------------------------------------------------------------
# 2. PowerShell 7
# -----------------------------------------------------------------------------
install_pwsh_apt() {
  . /etc/os-release
  local deb="/tmp/packages-microsoft-prod.deb"
  curl -fsSL "https://packages.microsoft.com/config/${ID}/${VERSION_ID}/packages-microsoft-prod.deb" -o "$deb" || return 1
  $SUDO dpkg -i "$deb" || return 1
  rm -f "$deb"
  $SUDO apt-get update -qq || return 1
  $SUDO apt-get install -y -qq powershell || return 1
}

install_pwsh_tarball() {
  local arch version url
  case "$(uname -m)" in
    x86_64)  arch="x64"   ;;
    aarch64) arch="arm64" ;;
    *) echo "Unsupported architecture: $(uname -m)" >&2; return 1 ;;
  esac

  version="${PWSH_VERSION:-}"
  if [ -z "$version" ]; then
    # Resolve the latest release tag from the redirect (no API token needed)
    version="$(curl -fsSLI -o /dev/null -w '%{url_effective}' \
      https://github.com/PowerShell/PowerShell/releases/latest | sed -E 's|.*/v||')"
  fi
  [ -n "$version" ] || return 1

  url="https://github.com/PowerShell/PowerShell/releases/download/v${version}/powershell-${version}-linux-${arch}.tar.gz"
  log "Downloading PowerShell ${version} (${arch}) from GitHub"
  curl -fsSL "$url" -o /tmp/powershell.tar.gz || return 1
  $SUDO mkdir -p /opt/microsoft/powershell/7
  $SUDO tar -xzf /tmp/powershell.tar.gz -C /opt/microsoft/powershell/7
  $SUDO chmod +x /opt/microsoft/powershell/7/pwsh
  $SUDO ln -sf /opt/microsoft/powershell/7/pwsh /usr/local/bin/pwsh
  rm -f /tmp/powershell.tar.gz

  # Tarball installs don't pull in ICU; avoid a startup crash if it's absent
  if ! ldconfig -p 2>/dev/null | grep -q libicu; then
    warn "libicu not found; enabling invariant globalization"
    echo 'export DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1' | \
      $SUDO tee /etc/profile.d/dotnet-invariant.sh >/dev/null
    export DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1
  fi
}

if command -v pwsh >/dev/null 2>&1; then
  log "PowerShell already installed: $(pwsh -NoProfile -Command '$PSVersionTable.PSVersion.ToString()')"
else
  log "Installing PowerShell"
  if ! install_pwsh_apt; then
    warn "Microsoft apt repo install failed; falling back to GitHub tarball"
    install_pwsh_tarball
  fi
fi

command -v pwsh >/dev/null 2>&1 || { echo "PowerShell installation failed." >&2; exit 1; }

# -----------------------------------------------------------------------------
# 3. Environment: disable telemetry / update checks, make output CI-friendly
# -----------------------------------------------------------------------------
log "Configuring environment variables"
$SUDO tee /etc/profile.d/powershell-env.sh >/dev/null <<'EOF'
export POWERSHELL_TELEMETRY_OPTOUT=1
export POWERSHELL_UPDATECHECK=Off
export DOTNET_CLI_TELEMETRY_OPTOUT=1
export DOTNET_NOLOGO=1
export DOTNET_SKIP_FIRST_TIME_EXPERIENCE=1
export NO_COLOR=1
EOF
# Also make them available to non-login shells
for kv in POWERSHELL_TELEMETRY_OPTOUT=1 POWERSHELL_UPDATECHECK=Off \
          DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_NOLOGO=1; do
  grep -q "^${kv%%=*}=" /etc/environment 2>/dev/null || \
    echo "$kv" | $SUDO tee -a /etc/environment >/dev/null
done
export POWERSHELL_TELEMETRY_OPTOUT=1 POWERSHELL_UPDATECHECK=Off \
       DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_NOLOGO=1

# -----------------------------------------------------------------------------
# 4. PowerShell modules (installed AllUsers so they survive user switches)
# -----------------------------------------------------------------------------
log "Installing PowerShell modules: ${PS_MODULES}"
tmp=$(mktemp --suffix=.ps1)
cat > "$tmp" <<'PSEOF'
$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

$modules = $env:PS_MODULES -split '\s+' | Where-Object { $_ } | Select-Object -Unique
$hasPSResource = [bool](Get-Command Install-PSResource -ErrorAction SilentlyContinue)

if ($hasPSResource) {
    Set-PSResourceRepository -Name PSGallery -Trusted
} else {
    Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
}

foreach ($name in $modules) {
    if (Get-Module -ListAvailable -Name $name) {
        Write-Host "  = $name (already installed)"
        continue
    }
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            if ($hasPSResource) {
                Install-PSResource -Name $name -Repository PSGallery -Scope AllUsers -TrustRepository -Quiet
            } else {
                Install-Module -Name $name -Scope AllUsers -Force -AllowClobber
            }
            Write-Host "  + $name"
            break
        } catch {
            if ($attempt -eq 3) { throw "Failed to install $name`: $_" }
            Write-Warning "Attempt $attempt for $name failed; retrying..."
            Start-Sleep -Seconds (2 * $attempt)
        }
    }
}
PSEOF
$SUDO env PS_MODULES="$PS_MODULES" pwsh -NoProfile -NonInteractive -File "$tmp"
rm -f "$tmp"

# -----------------------------------------------------------------------------
# 5. Optional: .NET SDK (only if you build binary modules / C# cmdlets)
# -----------------------------------------------------------------------------
if [ "${INSTALL_DOTNET:-0}" = "1" ]; then
  log "Installing .NET SDK"
  $SUDO apt-get install -y -qq dotnet-sdk-8.0 || warn ".NET SDK install failed"
fi

# -----------------------------------------------------------------------------
# 6. ps-check: one-shot lint + test helper for Claude (and humans)
# -----------------------------------------------------------------------------
log "Installing ps-check helper"
$SUDO tee /usr/local/bin/ps-check >/dev/null <<'PSEOF'
#!/usr/bin/env pwsh
<#
.SYNOPSIS
    Run PSScriptAnalyzer and Pester against a repo. Exits non-zero on failure.
.EXAMPLE
    ps-check                 # lint + test the current directory
    ps-check -Path ./src     # a specific folder
    ps-check -SkipAnalyzer   # tests only
#>
[CmdletBinding()]
param(
    [string]$Path = '.',
    [switch]$SkipAnalyzer,
    [switch]$SkipTests
)
$ErrorActionPreference = 'Stop'
$failed = $false

if (-not $SkipAnalyzer) {
    Write-Host '--- PSScriptAnalyzer ---'
    $analyzerParams = @{ Path = $Path; Recurse = $true; Severity = 'Warning', 'Error' }
    $settings = Join-Path $Path 'PSScriptAnalyzerSettings.psd1'
    if (Test-Path $settings) { $analyzerParams.Settings = $settings }

    $findings = Invoke-ScriptAnalyzer @analyzerParams
    if ($findings) {
        $findings | Format-Table RuleName, Severity, ScriptName, Line, Message -AutoSize -Wrap |
            Out-String -Width 220 | Write-Host
        $failed = $true
    } else {
        Write-Host 'No findings.'
    }
}

if (-not $SkipTests) {
    Write-Host '--- Pester ---'
    $config = New-PesterConfiguration
    $config.Run.Path       = $Path
    $config.Run.PassThru   = $true
    $config.Output.Verbosity = 'Normal'
    $result = Invoke-Pester -Configuration $config
    if ($result.FailedCount -gt 0 -or $result.Result -eq 'Failed') { $failed = $true }
}

if ($failed) { exit 1 }
Write-Host 'ps-check: all good.'
PSEOF
$SUDO chmod +x /usr/local/bin/ps-check

# -----------------------------------------------------------------------------
# 7. Verify
# -----------------------------------------------------------------------------
log "Verifying installation"
pwsh -NoProfile -NonInteractive -Command '
$ErrorActionPreference = "Stop"
"pwsh              : $($PSVersionTable.PSVersion)"
foreach ($n in "Pester","PSScriptAnalyzer") {
    $m = Get-Module -ListAvailable -Name $n | Sort-Object Version -Descending | Select-Object -First 1
    if (-not $m) { throw "$n is missing" }
    "{0,-18}: {1}" -f $n, $m.Version
}
'

log "Done. Run 'ps-check' in a PowerShell repo to lint and test it."
