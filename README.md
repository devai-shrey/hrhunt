# hrhunt

Local AI outreach app. Finds named HR / hiring people at direct employers for each job area
(job title × location), writes a tailored pitch per contact, and sends them from your Gmail.
Runs on `claude -p` (web search + the Claude Gmail connector), so it only works while your laptop is on.

## Run
```sh
./wake.sh up     # installs deps on first run, starts http://localhost:7777
./wake.sh down   # stop
```
Add `wake() { /path/to/wake.sh "$@"; }` to `~/.zshrc` to type `wake up` / `wake down`.

## Needs
- Claude Code (`claude`) logged in, with the Gmail connector connected on claude.ai
- Python 3.9+
- Optional phone access: Tailscale on Mac + phone, then open the printed link and enter the PIN

## Data
Everything stays local in `data/` (git-ignored): `hrhunter.db` (people, job areas, contacts, runs, activity),
`outreach.xlsx`, resumes and the access PIN.

## Tests
`tests/e2e_basic.sh` runs API checks against a running server (does not hunt or send).
