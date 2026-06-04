<#
setup_repo.ps1
Helper script to initialize a git repo locally and push to GitHub using `gh` if available.
Run from project root in PowerShell: `.uild_repo.ps1` or `.
un setup_repo.ps1`
#>

param(
    [string]$RepoName = "",
    [string]$Visibility = "public"
)

function Check-Command {
    param([string]$cmd)
    $p = Get-Command $cmd -ErrorAction SilentlyContinue
    return $p -ne $null
}

if (-not (Check-Command git)) {
    Write-Error "`nGit is not installed or not in PATH. Install Git and re-run this script: https://git-scm.com/downloads`n"
    exit 1
}

if (-not (Test-Path ".git")) {
    git init
    git add .
    git commit -m "Initial commit"
    git branch -M main
} else {
    Write-Host "Repository already initialized locally (found .git)."
}

if (Check-Command gh) {
    if (-not $RepoName) {
        $RepoName = Read-Host "Enter GitHub repo name (owner/repo or just repo)"
    }
    if (-not $RepoName) {
        Write-Error "No repo name provided. Aborting gh create step. You can add remote manually later."
        exit 0
    }

    # If user provided 'owner/repo' use it, otherwise create under current user/org
    try {
        gh repo create $RepoName --$Visibility --source=. --remote=origin --push
        Write-Host "Created and pushed to GitHub repo: $RepoName"
    } catch {
        Write-Warning "gh command failed. You can add remote manually and push."
        Write-Host "Run: git remote add origin git@github.com:<your-user>/$RepoName.git"
        Write-Host "Then: git push -u origin main"
    }
} else {
    Write-Host "GitHub CLI 'gh' not found. To publish, create a GitHub repo and run these commands (replace placeholders):"
    Write-Host "git remote add origin git@github.com:<your-username>/<repo>.git"
    Write-Host "git push -u origin main"
}
