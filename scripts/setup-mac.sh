#!/usr/bin/env bash
# One-time setup for Dave's local AI workspace on macOS (Apple Silicon).
# Safe to run more than once. Run from the repo folder:   ./scripts/setup-mac.sh
# It does NOT install LM Studio or download the model (the walkthrough covers those by hand),
# and it never asks for or stores a password.
set -euo pipefail

REPO="$(cd "$(dirname "$0")/.." && pwd)"
cd "$REPO"
say() { printf "\n\033[1;34m==> %s\033[0m\n" "$1"; }
ok()  { printf "   \033[32m✓\033[0m %s\n" "$1"; }

say "1/7  Checking Homebrew"
if ! command -v brew >/dev/null 2>&1; then
  echo "Homebrew is not installed. Install it first (walkthrough Part 2, step 2), then re-run this script."
  exit 1
fi
ok "Homebrew $(brew --version | head -1 | awk '{print $2}')"

say "2/7  Installing uv (runs the Python tools) and OpenCode"
brew list uv >/dev/null 2>&1 || brew install uv
ok "uv $(uv --version | awk '{print $2}')"
if ! command -v opencode >/dev/null 2>&1; then
  brew install anomalyco/tap/opencode-v2
fi
ok "OpenCode $(opencode --version 2>/dev/null | tail -1)"

say "3/7  Creating the Python environment for the report scripts (.venv)"
[ -d .venv ] || uv venv --quiet .venv
uv pip install --quiet --python .venv/bin/python openpyxl pytz
ok ".venv ready (openpyxl, pytz)"

say "4/7  Preparing the Rental Advantage connector"
uv run --quiet ra-mcp/ra_mcp.py --selftest
uv run --quiet mail-mcp/mail_mcp.py --selftest
mkdir -p "$HOME/.config/ra-mcp"
if [ ! -f "$HOME/.config/ra-mcp/ra.env" ]; then
  cp ra-mcp/ra.env.example "$HOME/.config/ra-mcp/ra.env"
  ok "Created ~/.config/ra-mcp/ra.env — fill it in with the details from Ben (walkthrough Part 5)"
else
  ok "~/.config/ra-mcp/ra.env already exists (left unchanged)"
fi
chmod 600 "$HOME/.config/ra-mcp/ra.env"

mkdir -p "$HOME/.config/mail-mcp"
if [ ! -f "$HOME/.config/mail-mcp/mail.env" ]; then
  cp mail-mcp/mail.env.example "$HOME/.config/mail-mcp/mail.env"
  ok "Created ~/.config/mail-mcp/mail.env (walkthrough Part 11)"
else
  ok "~/.config/mail-mcp/mail.env already exists (left unchanged)"
fi
chmod 600 "$HOME/.config/mail-mcp/mail.env"

say "5/7  Creating report folders on the Desktop"
mkdir -p "$HOME/Desktop/Claude/Current Reports" "$HOME/Desktop/Claude/Archive" \
         "$HOME/Desktop/Claude/Aging Reports" "$HOME/Desktop/Claude/data" "$HOME/Desktop/Claude/uploads" \
         "$HOME/Desktop/Claude/Mail Review"
ok "~/Desktop/Claude/{Current Reports, Archive, Aging Reports, data, uploads, Mail Review}"

say "6/7  Pi / Oh-My-Pi config (optional — only used if you try Pi)"
mkdir -p "$HOME/.pi/agent"
for f in models.json mcp.json; do
  if [ ! -f "$HOME/.pi/agent/$f" ]; then
    sed "s#__REPO__#$REPO#g" "pi/$f" > "$HOME/.pi/agent/$f"
    ok "Wrote ~/.pi/agent/$f"
  else
    ok "~/.pi/agent/$f already exists (left unchanged — compare with pi/$f)"
  fi
done

say "7/7  Checking LM Studio"
if command -v lms >/dev/null 2>&1; then
  ok "lms CLI found: $(lms version 2>/dev/null | head -1)"
else
  echo "   LM Studio's 'lms' command isn't on your PATH yet. Open LM Studio once, then run:"
  echo "   npx lmstudio install-cli     (walkthrough Part 3)"
fi

printf "\n\033[1;32mSetup finished.\033[0m Next: walkthrough Part 5 (database login), then Part 6 (first run).\n"
