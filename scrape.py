name: scrape

# Manual start only (no daily schedule). A run starts the next one by itself
# only when time ran out with work left and Mega still has room.
on:
  workflow_dispatch:
    inputs:
      scraper:
        description: "api (RedGifs API, recommended) | browser (Playwright)"
        default: "api"
      base_url:
        description: "Base URL"
        default: "https://www.redgifs.com/explore"
      list_path:
        description: "Creators list path (appended to base URL)"
        default: "/creators"
      mode:
        description: "add (new usernames + all pending) | discover | seed | html"
        default: "add"
      seed:
        description: "New usernames, comma-separated (blank = just continue)"
        default: ""
      target_creators:
        description: "Creators in the .xlsx file (discover/html mode)"
        default: "5"
      max_videos:
        description: "Videos per creator (0 = ALL videos)"
        default: "0"
      download_videos:
        description: "Download video files (1 = yes, 0 = no)"
        default: "1"
      download_thumbs:
        description: "Download thumbnail images (1 = yes, 0 = no)"
        default: "1"
      creator_folders:
        description: "1 = sub-folder per creator, 0 = one flat folder"
        default: "1"
      clean_folders:
        description: "Mega folders to delete from every account before the run (comma-separated)"
        default: "redgifm"
      reset_status:
        description: "Revisit creators already marked done (1 = yes)"
        default: "0"

permissions:
  contents: read
  actions: write      # needed to start the follow-up run

concurrency:
  group: scrape
  cancel-in-progress: false
  queue: max          # a manual run is never dropped by the automatic follow-up

jobs:
  scrape:
    runs-on: ubuntu-latest
    timeout-minutes: 360
    steps:
      - name: Remember job start time
        run: echo "JOB_START=$(date +%s)" >> "$GITHUB_ENV"

      - uses: actions/checkout@v4

      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"
          cache: pip
          cache-dependency-path: requirements.txt

      - name: Install dependencies
        run: pip install -r requirements.txt

      - name: Install Chromium (browser scraper only)
        if: ${{ inputs.scraper == 'browser' }}
        run: playwright install --with-deps chromium

      # RCLONE_CONF secret holds ONE remote per Mega account: [mega1], [mega2], [mega3] ...
      - name: Install rclone and write config from secret
        env:
          RCLONE_CONF: ${{ secrets.RCLONE_CONF }}
        run: |
          if [ -z "$RCLONE_CONF" ]; then
            echo "RCLONE_CONF secret is empty"
            exit 1
          fi
          curl -fsSL https://rclone.org/install.sh | sudo bash
          mkdir -p ~/.config/rclone
          printf '%s\n' "$RCLONE_CONF" > ~/.config/rclone/rclone.conf
          chmod 600 ~/.config/rclone/rclone.conf
          REMOTES=$(rclone listremotes | tr -d ':' | paste -sd, -)
          echo "MEGA_REMOTES=$REMOTES" >> "$GITHUB_ENV"
          echo "MEGA_FOLDER=redgif" >> "$GITHUB_ENV"
          echo "MEGA_LIMIT_GB=19.8" >> "$GITHUB_ENV"
          echo "Mega accounts: $REMOTES"

      # carry the data over from the previous run; if this fails the run stops (no data is overwritten)
      - name: Restore redgif_data.xlsx from the previous run
        id: restore
        env:
          GH_TOKEN: ${{ github.token }}
        run: |
          set -euo pipefail
          ID=$(gh api "repos/$GITHUB_REPOSITORY/actions/artifacts?name=redgif-data&per_page=100" \
                 --jq '[.artifacts[] | select(.expired | not)] | sort_by(.created_at) | last | .id // empty')
          if [ -n "$ID" ]; then
            gh api "repos/$GITHUB_REPOSITORY/actions/artifacts/$ID/zip" > "$RUNNER_TEMP/data.zip"
            unzip -o "$RUNNER_TEMP/data.zip" redgif_data.xlsx
          elif [ -f redgif_data.xlsx ]; then
            echo "Using redgif_data.xlsx from the repository"
          else
            echo "No earlier data - starting a new file"
          fi

      # the script first cleans every Mega account, then scrapes, downloads and uploads
      - name: Run scraper
        id: scrape
        timeout-minutes: 348
        env:
          CLEAN_FOLDERS: ${{ inputs.clean_folders }}
          SCRAPER: ${{ inputs.scraper }}
          BASE_URL: ${{ inputs.base_url }}
          LIST_PATH: ${{ inputs.list_path }}
          MODE: ${{ inputs.mode }}
          SEED: ${{ inputs.seed }}
          TARGET_CREATORS: ${{ inputs.target_creators }}
          MAX_VIDEOS: ${{ inputs.max_videos }}
          RESET_STATUS: ${{ inputs.reset_status }}
          DOWNLOAD_VIDEOS: ${{ inputs.download_videos }}
          DOWNLOAD_THUMBS: ${{ inputs.download_thumbs }}
          CREATOR_FOLDERS: ${{ inputs.creator_folders }}
        run: |
          # stop new work at minute 345 of the JOB (setup time included)
          export RUN_MINUTES=$(( 345 - ($(date +%s) - JOB_START) / 60 ))
          python scrape.py

      - name: Final upload to Mega
        if: always() && steps.restore.outcome == 'success'
        timeout-minutes: 8
        env:
          CREATOR_FOLDERS: ${{ inputs.creator_folders }}
        run: |
          if [ -n "$MEGA_REMOTES" ] && command -v rclone >/dev/null; then
            python scrape.py --push-only || true
          fi

      - name: Upload redgif_data.xlsx (download it from the run page)
        id: data
        if: always() && steps.restore.outcome == 'success'
        uses: actions/upload-artifact@v4
        with:
          name: redgif-data
          path: redgif_data.xlsx
          if-no-files-found: warn
          retention-days: 90
          overwrite: true

      - name: Start follow-up run if work is left
        if: ${{ !cancelled() && steps.data.outcome != 'failure' }}      # cancelling a run by hand also stops the chain
        env:
          GH_TOKEN: ${{ github.token }}
          INPUTS: ${{ toJSON(inputs) }}
          CONTINUE: ${{ steps.scrape.outputs.continue }}
        run: |
          ELAPSED=$(( ($(date +%s) - JOB_START) / 60 ))
          # "true" from the script, or the scraper was cut off by the time limit
          if [ "$CONTINUE" = "true" ] || { [ -z "$CONTINUE" ] && [ "$ELAPSED" -ge 345 ]; }; then
            echo "$INPUTS" | jq '.reset_status = "0"' |
              gh workflow run "$GITHUB_WORKFLOW" --ref "$GITHUB_REF_NAME" --json
          else
            echo "No follow-up run needed"
          fi

      - name: Upload debug files
        if: always()
        uses: actions/upload-artifact@v4
        with:
          name: debug-files
          path: |
            debug_*.png
            debug_*.html
          if-no-files-found: ignore
