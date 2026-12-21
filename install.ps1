# Installs the pm-kit skill set on Windows. The skills follow the Agent Skills standard and use no
# harness-specific tools: ~\.agents\skills serves Codex, OpenCode, Gemini CLI, DeepSeek Harness and others, ~\.claude\skills serves Claude Code.
$ErrorActionPreference = "Stop"
$Repo = Split-Path -Parent $MyInvocation.MyCommand.Path
foreach ($Src in Get-ChildItem (Join-Path $Repo "skills") -Directory) {
  $Name = $Src.Name
  foreach ($t in @("$HOME\.agents\skills\$Name", "$HOME\.claude\skills\$Name")) {
    if (Test-Path $t) {
      if (Select-String -Path (Join-Path $t "SKILL.md") -Pattern "^name: $Name$" -Quiet) { Remove-Item $t -Recurse -Force }
      else { Rename-Item $t "$t.bak-$(Get-Date -Format yyyyMMddHHmmss)" }
    }
    New-Item -ItemType Directory -Force (Split-Path $t) | Out-Null
    Copy-Item $Src.FullName $t -Recurse
  }
  Write-Host "Skill $Name"
}
$Oc = "$HOME\.config\opencode"
New-Item -ItemType Directory -Force "$Oc\commands" | Out-Null
Copy-Item (Join-Path $Repo "commands\*.md") "$Oc\commands\" -Force
# the kit installs no primary OpenCode agent; remove the PM and Presentations modes of earlier versions, leave other files alone
foreach ($a in "PM", "Presentations") {
  $f = "$Oc\agents\$a.md"
  if ((Test-Path -LiteralPath $f) -and (Select-String -Quiet -LiteralPath $f -Pattern '^tags: \[primary, (project-management|presentations)')) { Remove-Item $f }
}
New-Item -ItemType Directory -Force "$HOME\.claude\commands" | Out-Null
Get-ChildItem (Join-Path $Repo "commands\*.md") | Where-Object { $_.Name -ne "pptx-deck.md" } | Copy-Item -Destination "$HOME\.claude\commands\" -Force
$Py = Get-Command python -ErrorAction SilentlyContinue
if ($Py) { & python -m pip install -q --disable-pip-version-check --user 'python-pptx==1.0.2' 'openpyxl>=3.1,<4' } else { Write-Host "Python 3 is required: https://www.python.org/downloads/ (check Add to PATH)" }
Write-Host 'Done. Ask the AI: "build a project plan..." or type /pm'
