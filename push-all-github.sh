#!/usr/bin/env bash
# push-all-github.sh — push every local repo under $SRC to a target GitHub user/org,
# creating missing repos. Pushes all local branches, every origin/* branch, tags and LFS.
# Re-running updates existing target repos (fast-forward only unless FORCE=1).
#
# Prereqs (once, authenticated AS the target user or a member of the target org):
#   gh auth login && gh auth refresh -s workflow && gh auth setup-git
# Usage:   TARGET=NewAccount bash push-all-github.sh
#          TARGET=NewAccount DRY_RUN=1 bash push-all-github.sh          # show plan only
#          TARGET=NewAccount VISIBILITY=public bash push-all-github.sh
#          TARGET=NewAccount VISIBILITY=source bash push-all-github.sh  # copy visibility+description from origin
#          TARGET=NewAccount ONLY="repo-a repo-b" bash push-all-github.sh
#          FORCE=1 / DISABLE_ACTIONS=1 / SRC=/path/to/repos
set -euo pipefail
shopt -s nullglob

TARGET="${TARGET:?set TARGET=<GitHub user or org to push to>}"
SRC="${SRC:-$HOME/github-repos}"
VISIBILITY="${VISIBILITY:-private}"      # private | public | internal | source
REMOTE="${REMOTE:-target}"               # remote name added to each local repo
FORCE="${FORCE:-0}"                      # 1 = overwrite diverged branches/tags on target
DRY_RUN="${DRY_RUN:-0}"
DISABLE_ACTIONS="${DISABLE_ACTIONS:-0}"  # 1 = disable Actions on newly created repos before first push
ONLY="${ONLY:-}"                         # space-separated repo names to restrict to

export GIT_TERMINAL_PROMPT=0
command -v gh  >/dev/null || { echo "gh CLI not found"; exit 1; }
command -v git >/dev/null || { echo "git not found"; exit 1; }
[ -d "$SRC" ] || { echo "source dir $SRC not found"; exit 1; }
HAS_LFS=0; git lfs version &>/dev/null && HAS_LFS=1

lc() { printf '%s' "$1" | tr '[:upper:]' '[:lower:]'; }

# --- auth sanity checks -------------------------------------------------------
gh auth status >/dev/null 2>&1 || { echo "gh not authenticated — run: gh auth login"; exit 1; }
me=$(gh api user -q .login)
if [ "$(lc "$me")" != "$(lc "$TARGET")" ] && ! gh api "orgs/$TARGET" >/dev/null 2>&1; then
  echo "Logged in as '$me', but '$TARGET' is a different user account."
  echo "Run 'gh auth login' / 'gh auth switch' to $TARGET, then 'gh auth setup-git'."
  exit 1
fi
gh auth status 2>&1 | grep -q "'workflow'" ||
  echo "[i] token may lack the 'workflow' scope — pushes touching .github/workflows will be rejected (gh auth refresh -s workflow)"
echo "Pushing $SRC → github.com/$TARGET as $me"; echo

created=0; updated=0; empty=0; failed=0
failures=()
fail() { echo "    [!] $2"; failures+=("$1"); failed=$((failed+1)); }

origin_slug() {
  git -C "$1" remote get-url origin 2>/dev/null |
    sed -E 's#^(https://github\.com/|git@github\.com:|ssh://git@github\.com/)##; s#\.git$##'
}

for dir in "$SRC"/*/; do
  dir="${dir%/}"; name="$(basename "$dir")"
  case "$name" in *@branches) continue ;; esac          # worktree dirs from the clone script
  [ -e "$dir/.git" ] || continue
  if [ -n "$ONLY" ]; then case " $ONLY " in *" $name "*) ;; *) continue ;; esac; fi

  slug="$TARGET/$name"
  url="https://github.com/$slug.git"

  if ! git -C "$dir" rev-parse -q --verify HEAD >/dev/null; then
    echo "[-] $name (no commits, skipped)"; empty=$((empty+1)); continue
  fi

  # --- build refspecs: local branches win, then origin/* branches with no local copy
  refspecs=()
  while read -r b; do
    refspecs+=("refs/heads/$b:refs/heads/$b")
  done < <(git -C "$dir" for-each-ref --format='%(refname:strip=2)' refs/heads)
  while read -r b; do
    [ "$b" = "HEAD" ] && continue
    git -C "$dir" show-ref --verify -q "refs/heads/$b" && continue
    refspecs+=("refs/remotes/origin/$b:refs/heads/$b")
  done < <(git -C "$dir" for-each-ref --format='%(refname:strip=3)' refs/remotes/origin)

  # --- exists on target?
  if gh repo view "$slug" --json name >/dev/null 2>&1; then
    new=0; echo "[~] $name → $slug"
  else
    new=1
    vis="$VISIBILITY"; desc=""
    if [ "$VISIBILITY" = "source" ]; then
      vis=""; src=$(origin_slug "$dir" || true)
      if [ -n "$src" ]; then
        IFS=$'\t' read -r vis desc < <(gh repo view "$src" --json visibility,description \
          -q '"\(.visibility|ascii_downcase)\t\(.description // "")"' 2>/dev/null) || true
      fi
      vis="${vis:-private}"
    fi
    echo "[+] $name → $slug (new, $vis)"
  fi

  if [ "$DRY_RUN" = 1 ]; then
    printf '    would push %d branch(es) + tags%s\n' "${#refspecs[@]}" "$([ "$FORCE" = 1 ] && echo ' (FORCE)')"
    continue
  fi

  # --- create repo (and optionally disable Actions before anything lands)
  if [ "$new" = 1 ]; then
    create_args=(repo create "$slug" "--$vis")
    [ -n "$desc" ] && create_args+=(--description "$desc")
    gh "${create_args[@]}" >/dev/null || { fail "$name" "repo create failed"; continue; }
    if [ "$DISABLE_ACTIONS" = 1 ]; then
      gh api -X PUT "repos/$slug/actions/permissions" -F enabled=false >/dev/null ||
        echo "    [!] couldn't disable Actions"
    fi
  fi

  # --- point the 'target' remote at the new home
  if git -C "$dir" remote get-url "$REMOTE" >/dev/null 2>&1; then
    git -C "$dir" remote set-url "$REMOTE" "$url"
  else
    git -C "$dir" remote add "$REMOTE" "$url"
  fi

  # --- LFS: grab every object from origin (best effort), then upload to target
  if [ "$HAS_LFS" = 1 ] && [ -f "$dir/.gitattributes" ] && grep -q 'filter=lfs' "$dir/.gitattributes"; then
    git -C "$dir" lfs fetch --all origin </dev/null >/dev/null 2>&1 ||
      echo "    [i] couldn't fetch all LFS objects from origin — pushing what exists locally"
    git -C "$dir" lfs push --all "$REMOTE" </dev/null || echo "    [!] LFS push failed"
  fi

  # --- push branches + tags
  push_args=(push --quiet --tags)
  [ "$FORCE" = 1 ] && push_args+=(--force)
  if git -C "$dir" -c lfs.allowincompletepush=true "${push_args[@]}" "$REMOTE" "${refspecs[@]}" </dev/null; then
    if [ "$new" = 1 ]; then
      # first pushed branch becomes default otherwise — match the local HEAD branch
      cur=$(git -C "$dir" symbolic-ref --short -q HEAD || true)
      [ -n "$cur" ] && gh repo edit "$slug" --default-branch "$cur" >/dev/null 2>&1 || true
      created=$((created+1))
    else
      updated=$((updated+1))
    fi
  else
    fail "$name" "push rejected (diverged history, push protection, or missing scope) — see above"
  fi
done

echo
echo "Done → github.com/$TARGET"
echo "  created: $created  updated: $updated  empty: $empty  failed: $failed"
[ "$failed" -gt 0 ] && printf '  failed: %s\n' "${failures[@]}"
exit 0
