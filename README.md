# CalBlock

**A free, self-hosted Clockwise replacement built on Google Apps Script.**

CalBlock syncs your personal Google Calendar events to your work calendar as private "Busy" blocks, and automatically creates travel time blocks before and after events with physical locations using the Google Maps API.

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Platform: Google Apps Script](https://img.shields.io/badge/Platform-Google%20Apps%20Script-4285F4)](https://developers.google.com/apps-script)
[![GitHub stars](https://img.shields.io/github/stars/onderay/calblock?style=social)](https://github.com/onderay/calblock/stargazers)

---

## Features

- **Personal-to-work calendar sync** -- Mirrors busy events from your personal calendar to your work calendar as opaque "Busy" blocks. No event details are leaked -- colleagues only see that you're busy.
- **Free/busy awareness** -- Events marked as "free" on your personal calendar are skipped. Only events that actually block your time get synced.
- **Travel time blocking** -- Detects events with real physical addresses and creates travel buffer blocks before and after, using Google Maps for accurate drive time estimates with pessimistic traffic.
- **Smart address validation** -- Two-layer system: heuristic filtering instantly rejects URLs, video call links, and generic labels (Zoom, TBD, Office), then the Google Maps Geocoding API confirms the location resolves to a real place.
- **Travel chaining** -- Back-to-back events with locations calculate travel between venues instead of always going home first.
- **Automatic cleanup** -- When personal events are deleted or moved, the corresponding work calendar blocks and travel blocks are automatically removed.
- **Change detection** -- Uses hash-based comparison to only update blocks when something actually changes, minimizing API calls.
- **Error alerting** -- Sends you an email if anything goes wrong during a sync cycle.

---

## How It Works

CalBlock is a single Google Apps Script file that runs under your **work Google account**. It uses a 10-minute automatic trigger to:

1. Read your personal calendar (shared read-only to your work account) via the Calendar API v3
2. Create/update/delete "Busy" blocks on your work calendar for each personal event
3. Scan all work calendar events for physical locations
4. Calculate drive times using the Google Maps Routes API
5. Create travel buffer blocks before and after those events

The script stores metadata (source event IDs, hashes, addresses) as hidden tags on calendar events -- no external database needed.

### Why Apps Script?

- Zero hosting cost -- runs entirely within Google's infrastructure
- Native access to your work calendar -- no OAuth setup needed
- Built-in time-based triggers -- no cron server required
- Single file deployment -- copy, paste, configure, done

---

## Prerequisites

Before starting, you'll need:

- A **personal Google account** (the source calendar)
- A **work Google account** with Google Workspace (the target calendar)
- Apps Script enabled on your work account (most Workspace orgs have this on by default)
- A **Google Maps API key** with Routes API and Geocoding API enabled (free tier is more than enough for personal use)

**Time estimate:** 30--45 minutes for the full setup.

---

## Setup Guide

### Step 1: Verify Apps Script Access

1. Open a browser logged into your **work Google account**
2. Go to [script.google.com](https://script.google.com)
3. If you see a dashboard with a "+ New project" button, you're good -- proceed to Step 2
4. If you get an error or "Apps Script is not available", ask your Workspace admin to enable it

### Step 2: Share Your Personal Calendar with Your Work Account

This gives the script read-only access to your personal events.

1. Open [Google Calendar](https://calendar.google.com) logged into your **personal account**
2. In the left sidebar, hover over your primary personal calendar and click the three dots
3. Click **"Settings and sharing"**
4. Scroll down to **"Share with specific people or groups"**
5. Click **"+ Add people and groups"**
6. Enter your **work email address**
7. Set permission to **"See all event details"**
8. Click **Send**

**Verification:** Log into Google Calendar on your work account. Under "Other calendars" in the left sidebar, you should see your personal calendar listed.

> **Privacy note:** Only you can see your own "Other calendars" sidebar -- colleagues cannot see which calendars you've subscribed to. The script only creates "Busy" blocks with no personal event details.

### Step 3: Get a Google Maps API Key

The Maps API is used for two things: validating that event locations are real physical addresses (Geocoding API) and calculating drive times (Routes API).

1. Go to [Google Cloud Console](https://console.cloud.google.com/) (either Google account works)
2. Create a new project or use an existing one:
   - Click the project dropdown at the top, then **"New Project"**
   - Name it something like `CalBlock`
   - Click **Create**
3. Make sure the new project is selected
4. Go to **APIs & Services > Library**
5. Search for **"Routes API"** > click it > click **Enable**
6. Search for **"Geocoding API"** > click it > click **Enable**
7. Go to **APIs & Services > Credentials**
8. Click **"+ Create Credentials" > "API key"**
9. Copy the API key -- you'll need it in Step 6
10. **Recommended:** Click on the API key to restrict it:
    - Under "API restrictions", select **"Restrict key"**
    - Select **"Routes API"** and **"Geocoding API"**
    - Leave "Application restrictions" on **None** (Apps Script calls Maps from Google's servers)
    - Click **Save**

> **Billing:** The Maps APIs require a billing account, but each API has a free monthly usage allowance. For personal use (5--20 API calls/day), you'll stay well within it.
>
> **Note:** CalBlock uses the Routes API, not the legacy Directions API — Google no longer lets new projects enable Directions API.

### Step 4: Create the Apps Script Project

1. Go to [script.google.com](https://script.google.com) logged into your **work account**
2. Click **"+ New project"**
3. Click on "Untitled project" at the top and rename it to **"CalBlock"**
4. You'll see a default file called `Code.gs` with an empty `myFunction()` -- select all the code and delete it

### Step 5: Enable the Advanced Calendar Service

The script uses the Calendar API v3 (via the "Advanced Calendar Service") to read the free/busy status of your personal calendar events. Without this, events marked as "free" would still get synced as busy blocks.

1. In the Apps Script editor, click the **+** next to **"Services"** in the left sidebar
2. Scroll down and find **"Google Calendar API"** (may appear as "Calendar API")
3. Click on it, make sure the **Identifier** is set to `Calendar`
4. Click **"Add"**
5. You should now see **"Calendar"** listed under Services in the left sidebar

### Step 6: Paste the Script and Configure

1. Open the `CalBlock.gs` file from this repository
2. **Copy the entire contents**
3. Paste it into the `Code.gs` file in the Apps Script editor (replacing everything)
4. **Update the CONFIG values** at the top of the script:

```javascript
const CONFIG = {
  // REQUIRED: Set these values
  personalCalendarId: 'your-personal-email@gmail.com',  // Your personal Gmail address
  homeAddress: '123 Your Street, Your City, State, Country, Postcode',
  mapsApiKey: 'YOUR_GOOGLE_MAPS_API_KEY',
  errorNotifyEmail: 'your-email@gmail.com',  // Where to send error alerts

  // OPTIONAL: Adjust these if needed (defaults work well)
  workCalendarId: 'primary',
  travelTimeBufferMin: 10,
  defaultTravelMinutes: 30,
  syncWindowDays: 14,
  syncAllDayEvents: false,
  syncTentativeEvents: true,
  mapsCacheDurationHours: 24,
};
```

5. Press **Ctrl+S** (or Cmd+S) to save

### Step 7: Test Personal Calendar Sync

1. In the Apps Script editor, click the **function dropdown** at the top
2. Select **`runSyncNow`**
3. Click the **Run** button
4. **First run -- you'll be asked to authorize:**
   - Click **"Review permissions"**
   - Select your work account
   - You'll see "Google hasn't verified this app" -- click **"Advanced"** then **"Go to CalBlock (unsafe)"**
   - Review the permissions (calendar access and email sending) and click **"Allow"**
5. Wait for execution to complete (check the **Execution log** at the bottom)
6. **Verify:** Open your work Google Calendar -- you should see "Busy" blocks at the times of your personal events

**Troubleshooting:**

| Symptom | Cause | Fix |
|---|---|---|
| "Personal calendar not found" | Sharing hasn't propagated | Wait a few minutes and retry |
| "Cannot access personal calendar" | Wrong email in sharing | Check Step 2 -- make sure you shared with the correct work email |
| Events marked "free" still show as Busy | Advanced Calendar API can fail with cross-account shared calendars | Non-fatal -- all other syncing works. See note below. |

> **Note on free/busy filtering:** The basic `CalendarApp` doesn't expose the free/busy (transparency) field. The script uses the Advanced Calendar Service for this. If the Advanced API call fails (common with cross-account calendars), you'll see a log line about it -- everything else still works, but events marked "free" will be synced. If you rarely use the "free" setting, this won't affect you.

### Step 8: Test Travel Time Blocking

1. **Create a test event** on your work calendar:
   - Title: "Test Meeting"
   - Location: A real physical address (e.g. `123 Collins Street, Melbourne VIC 3000`)
   - Time: Tomorrow, 2:00 PM -- 3:00 PM
2. Select **`runSyncNow`** and click **Run**
3. Check the execution log for lines like:
   ```
   CalBlock: Maps API -- [your home] -> [test location] = 25 min
   CalBlock: Created travel-to block for: Test Meeting (35 min)
   ```
4. **Verify:** Open your work calendar -- you should see:
   - A `[Travel] -> Test Meeting` block before the event
   - A `[Travel] <- Test Meeting` block after the event
5. Delete the test event when done (travel blocks auto-clean on next sync)

**What gets travel blocks vs what gets skipped:**

| Location | Result | Why |
|---|---|---|
| `123 Collins St, Melbourne VIC 3000` | Travel block created | Street address |
| `Melbourne Convention Centre` | Travel block created | Named establishment |
| `Zoom` | Skipped | Virtual meeting keyword |
| `https://meet.google.com/abc-xyz` | Skipped | URL |
| `Office` | Skipped | Too generic -- fails geocoding |
| `TBD` | Skipped | Heuristic reject |
| `Teams` | Skipped | Virtual meeting keyword |

### Step 9: Set Up the Automatic Trigger

Once both features are working:

1. In the function dropdown, select **`setupTriggers`**
2. Click **Run**
3. Confirm in the log: `CalBlock: Trigger set -- syncAll will run every 10 minutes`

**Verify the trigger:**
1. Click the **clock icon** in the left sidebar > **"Triggers"**
2. You should see: `syncAll`, `Time-driven`, `Every 10 minutes`

### Step 10: Verify the Next Day

The morning after setup:

1. Go to [script.google.com](https://script.google.com) and open your CalBlock project
2. Select **`viewLastSyncStats`** and click **Run**
3. Check the execution log for the timestamp and stats of the last sync
4. Check your error notification email -- if there were problems, you'll have received an alert

---

## Restore local env files

The env-sync helper is installed with namespace `env-sync: calblock` and vault **Private**.

No gitignored local env files were found. `FILES=()` is intentionally empty; no vault access is needed until files are configured.

```sh
scripts/env-sync.sh check        # compare; report variable names only
scripts/env-sync.sh pull         # restore missing files; preserve differing local files
scripts/env-sync.sh pull --force # overwrite local files, only with explicit approval
```

Install and sign in to the 1Password CLI (`op`) before restoring files. Nothing runs automatically because CLI access can ask for Touch ID. `check` exits 1 if files are missing or differ; plain `pull` leaves differing local files unchanged and exits 1.

After an intentional local change, with approval, update the matching Document:

```sh
op document edit "env-sync: calblock/<path>" <path> --vault Private
```

Only local checkouts are covered. Deployed secrets still need the app's existing deployment workflow. Avoid `pull --force` when you intend to keep local changes.

## Configuration Reference

| Setting | Default | Description |
|---|---|---|
| `personalCalendarId` | *(required)* | Your personal Gmail address (the calendar shared to your work account) |
| `workCalendarId` | `'primary'` | Your work calendar ID. `'primary'` uses your main work calendar. |
| `homeAddress` | *(required for travel)* | Your home address, used as the default origin for travel time calculations |
| `mapsApiKey` | *(required for travel)* | Google Maps API key with Routes and Geocoding APIs enabled |
| `travelTimeBufferMin` | `10` | Extra minutes added on top of the Maps estimate |
| `defaultTravelMinutes` | `30` | Fallback travel time if the Maps API fails or can't calculate a route |
| `syncWindowDays` | `14` | How many days ahead to sync |
| `syncAllDayEvents` | `false` | Whether to sync all-day personal events (birthdays, holidays, etc.) |
| `syncTentativeEvents` | `true` | Whether to sync events you've marked as "maybe" |
| `errorNotifyEmail` | *(required)* | Email address for error alerts |
| `mapsCacheDurationHours` | `24` | How long to cache Maps API results (max 6 hours due to Apps Script limits) |

---

## Managing CalBlock

### Pause the sync
Select `removeTriggers` from the function dropdown and run it. The sync stops but all existing blocks remain on your calendar.

### Resume the sync
Select `setupTriggers` and run it.

### Remove all CalBlock events
If something goes wrong and you want to start fresh:

1. Select `purgeAllCalBlockEvents` and run it -- this deletes ALL CalBlock-managed events (sync blocks and travel blocks) from the next 14 days
2. Run `removeTriggers` to stop the sync
3. Fix whatever went wrong
4. Run `setupTriggers` to restart

### Change configuration
Edit the `CONFIG` object at the top of the script, save, and changes take effect on the next sync cycle (within 10 minutes).

---

## How Address Validation Works

CalBlock uses a two-layer approach to determine if an event location is a real physical place worth creating travel blocks for:

**Layer 1 -- Heuristic reject:** Instantly filters out obvious non-addresses:
- URLs (`https://...`, `meet.google.com/...`)
- Video call keywords (`Zoom`, `Google Meet`, `Microsoft Teams`, `Webex`, `Slack`, etc.)
- Non-place labels (`TBD`, `Remote`, `WFH`, `Online`, `Virtual`, etc.)
- Phone numbers
- Very short strings (3 characters or less)

**Layer 2 -- Google Maps Geocoding API:** For anything that passes the heuristic filter, CalBlock calls the Geocoding API and checks if the result type indicates a real physical place:
- Street addresses, premises, establishments, points of interest, airports, transit stations, parks, etc.
- Also accepts results with `ROOFTOP` or `RANGE_INTERPOLATED` precision

Results are cached to avoid redundant API calls.

---

## Limitations

- **Polling, not push** -- CalBlock checks for changes every 10 minutes. Events created or changed in between syncs won't be reflected until the next cycle.
- **Apps Script execution limit** -- Each sync run has a 6-minute execution limit. The 14-day default window is well within this, but very busy calendars with hundreds of events might need a shorter window.
- **Daily trigger quota** -- Apps Script allows 90 minutes of total trigger execution time per day. At ~30 seconds per run and 144 runs/day, this is tight but workable. If you hit the limit, increase the trigger interval to 15 minutes.
- **Driving only** -- Travel time is calculated for driving mode. Public transit, cycling, and walking are not currently supported.
- **One-way sync** -- Personal calendar to work calendar only. Work events are not synced back.
- **Single calendar pair** -- Syncs one personal calendar to one work calendar. Multiple pairs would require running separate script instances.

---

## Troubleshooting

### Travel blocks not appearing
Check the execution log for `CalBlock: Geocode` lines. The script validates each location against the Geocoding API. If you see `NOT PHYSICAL`, the address may be too vague -- try a more specific street address or venue name.

### Travel time seems wrong
- Verify your `homeAddress` is specific enough for Google Maps
- Check that your Maps API key has the **Routes API** enabled (not just Geocoding)
- Ensure billing is set up on the Google Cloud project (the Maps APIs require it, even on the free tier)

### "Using default" for travel time
The Maps Routes API returned an error. Common causes:
- API key is incorrect or restricted to wrong APIs
- Billing not enabled on the Cloud project
- Origin or destination address is too vague for routing

### Sync stopped working
1. Check [script.google.com](https://script.google.com) > your project > **Triggers** (clock icon) -- make sure the trigger exists
2. Run `viewLastSyncStats` to see when the last successful sync was
3. Check your error notification email
4. Try running `runSyncNow` manually to see the error

### Too many "Busy" blocks
- Events marked as "free" on your personal calendar should be skipped. If they're not, the Advanced Calendar Service may not be working -- check Step 5.
- All-day events are excluded by default. If they're showing up, check `syncAllDayEvents` in your config.
- Declined events are automatically skipped.

---

## Contributing

Contributions are welcome. For bug reports, feature requests, manual testing expectations, and the pull request workflow, see [CONTRIBUTING.md](CONTRIBUTING.md).

---

## Code of Conduct

Participation in this project is governed by [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md).

---

## License

[MIT](LICENSE)
