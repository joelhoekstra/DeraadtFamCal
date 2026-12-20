# Family Calendar — proof of concept

A plain HTML/CSS/JavaScript family calendar designed to run on the Hearth display, a phone, or a laptop. The production candidate uses Google Apps Script, Google Calendar, Sheets, Drive, and GitHub Pages only. No third-party account, framework, or paid service is required at this scale. This is a test build, not a finished household organizer.

## Try the interface first (no setup)

After Pages is enabled, open https://joelhoekstra.github.io/family-calendar-poc/demo.html (or choose **Try the demo** on the connection screen). You can also open `apps-script/Index.html` locally. You'll see example events, and can add and complete chores add family members and profile photos, assign chores, and create sticky notes. The demo weather is clearly labelled as sample data. Demo changes are saved in that browser's local storage, not to Google. A browser that blocks storage for local files may not remember them.

The same Index.html is used for the live app. On Apps Script it uses the native `google.script.run` bridge instead of the demo data.

## 1. Set up Google (once)

Use a Google account you control, ideally a test account for this proof of concept. **Do not test with sensitive family events or identifiable photos yet.**

1. Create a separate Google Calendar named Family Calendar Test and add a sample event for today. In its settings, copy Calendar ID under Integrate calendar.
2. Open https://script.google.com/home and create a **New project**, named Family Calendar POC.
3. Copy the contents of `apps-script/Code.gs` into Code.gs.
4. Click **+** by Files → **HTML**, name it **Index**, and paste the contents of `apps-script/Index.html`.
5. In Project Settings, enable **Show "appsscript.json" manifest file in editor**. Return to the editor and replace its manifest with `apps-script/appsscript.json`.
6. In Code.gs, paste the test calendar ID into `CONFIG.CALENDAR_ID`. Leaving it blank uses the account's primary calendar. Set `WRAPPER_ORIGIN` to the exact GitHub Pages origin (default https://joelhoekstra.github.io; no repository path or trailing slash). Save.
7. In the editor only, temporarily add `function adminSetup() { setupFamilyCalendar_(); }`, select **adminSetup**, and click Run. Remove the temporary function before deployment. Approve the Google permissions. It creates a private spreadsheet and photo folder, and prints their links plus a random access key in the Execution log. Copy the key somewhere private. Do not put it into GitHub, a URL, or this chat. If you lose it, temporarily wrap `rotateAccessKey_()` in an editor-run function and remove that wrapper before deployment.

The manifest requests Calendar read/write and standard Sheets/Drive permissions plus external requests for public Canadian weather; the code limits Calendar operations to the one configured calendar and its own created files. Use a dedicated household calendar rather than exposing a personal primary calendar via the shared household key. Run setup only once.

## 2. Deploy the web app

In Apps Script, choose **Deploy → New deployment → Web app**.

- Execute as: **Me**
- Who has access: **Anyone** (including users not signed into Google)
- Click Deploy and authorize if required.
- Copy the provided web app URL ending in **/exec** (not /dev).

Why Anyone? It permits an embedded app to load without requiring every household device to authenticate with a Google account. Each operation that reads or changes household data checks the separate access key on the server. The shared key grants both read and write access. Don't use real private family data until the live access and browser tests pass. If your account doesn't allow anonymous deployment, stop; don't reduce security settings or make your Drive/calendar public.

## 3. Put the PWA on GitHub Pages

1. The repository already contains all files. In [Settings → Pages](https://github.com/joelhoekstra/family-calendar-poc/settings/pages), choose **Deploy from a branch → main → /docs** and save.
2. Visit https://joelhoekstra.github.io/family-calendar-poc/ once Pages has deployed. If the Google deployment is not ready, select **Try the demo**.
3. Once Apps Script is deployed, paste the /exec URL into the connection screen. The browser remembers it. Alternatively edit `docs/config.js` once with the /exec URL so all devices connect automatically. The URL is not a secret, but never put the access key in the repo.
4. Enter the generated private access key on the display. The app checks that its containing site is the configured origin; opening the /exec URL directly is deliberately not the normal way in.

For a subsequent Apps Script code update, replace Code.gs and Index.html (and the manifest only if it has changed), preserving any custom `CONFIG.CALENDAR_ID` and `WRAPPER_ORIGIN`. **Do not run setup or rotate the key.** Use the Google account that owns the underlying spreadsheet and web app deployment; then Deploy → Manage deployments → Edit → New version, which keeps the same /exec URL. Authorize any newly requested scope from the project owner account; V6 specifically requires the updated Calendar read/write scope. On the first authorized load, the app adds Members/Notes sheets and the Member ID column in Chores; existing data stays in place. Make a spreadsheet backup before updating.

Weather uses Environment and Climate Change Canada's public GeoMet city weather collection (no API key), with a 30-minute server cache. Chatham-Kent is the initial configured location; change `WEATHER_CITY`, `WEATHER_LAT` and `WEATHER_LON` in Code.gs for a different city. Weather loads independently of the dashboard; the latest successfully fetched conditions are available as a labelled fallback if the source fails. This weather endpoint is experimental; its availability and response format are not guaranteed.

## 4. Test before replacing Aurora Deck

Perform each test on your MacBook, then on the Hearth in Firefox.

- [ ] Open Pages; app displays without Google's normal outer banner.
- [ ] Wrong key does not reveal calendar details, photo or chores.
- [ ] Correct key shows the test event on the correct date.
- [ ] Add a chore and complete it. Inspect the new spreadsheet: change is saved.
- [ ] Edit the profile and upload a non-sensitive JPEG/PNG. View the private Drive folder: resized JPEG is stored. Refresh; photo is still there.
- [ ] Add a person with a photo, assign a chore, tap their profile to filter chores, and create/edit/remove a sticky note. Check the new sheets and reload.
- [ ] Verify local Celsius weather, or a clearly labelled unavailable state if the service fails.
- [ ] Open the same URL in a second browser, enter the key, and verify that the changes are synchronized.
- [ ] Add site to home screen in Firefox; verify full-screen/standalone launch and touch.
- [ ] Turn off Wi-Fi briefly. An already-loaded app should retain the last view and display an offline notice. When back online, confirm sync. On a cold offline launch the static wrapper can load but Google data is unavailable.
- [ ] Reboot the Hearth. Verify the shortcut opens, data loads, and access key persists. If Firefox blocks or clears cross-site storage, the app may ask again; that is a dealbreaker to resolve before installing for the family.

Leave the existing Family Calendar APK pointing at Aurora Deck until these checks pass. We can then update only the APK's target URL, retaining its floating Home button. There is no firmware, root, or ADB requirement to test the web prototype.

## Detailed weather forecast

Tap the current weather card to open up to 14 forecast days (today plus the next 13). Tap a day for daily high/low, feels-like range, highest hourly precipitation chance, predicted rain/snow totals, wind/gusts, sunrise/sunset, UV and hourly conditions, temperature, precipitation probability, wind and humidity. Previous/Next changes the selected day; All days returns to the overview. Forecast data is from [Open-Meteo](https://open-meteo.com/), using its non-commercial API with attribution. Current conditions are still from Environment Canada. Long-range forecasts are inherently less certain; this is not a severe-weather warning system.

The same configured city-centre coordinates and timezone are used. No household information or key is sent to the forecast provider. The forecast is fetched only when requested and cached for 30 minutes, with an older forecast available for up to six hours if the cache retains it. Failures are isolated: calendar, chores, notes and slideshow continue working. There are no new OAuth scopes, database tables or setup steps for this feature. Sample forecasts in the standalone demo are clearly labeled and should never be treated as live data.

## Family photo slideshow

Open **Photos** from the family's normal dashboard URL on any authenticated phone, computer or Hearth. Choose **Add photos**, select multiple images, and wait for the completion message. Uploads are resized to JPEGs of at most 600 KB; thumbnails are generated separately. Unsupported formats (including HEIC on some browsers) are reported individually. The gallery supports 100 active photos. Remove hides a picture from the gallery but retains the private Drive copy. The Slideshow sheet and Family Calendar — Slideshow Drive folder are created lazily, using the same existing permissions. Do not publish that folder or change the access key.

On the Hearth, open Photos and enable **Start automatically when idle**. The default idle delay is five minutes and interval 30 seconds. Preferences are local to the current browser/device; phone uploads do not change Hearth settings. Start slideshow manually to test; tap anywhere to exit. The calendar continues syncing while photos play, and the gallery checks for changes every two minutes. Photos are fetched privately and cached only in memory (not public URLs or service-worker cache); an internet connection is necessary to obtain uncached photos. Demo uploads are saved only in the local browser and limited by its storage quota. The web slideshow does not change Android's screen sleep or brightness setting; configure those on the device if needed.

The slideshow itself did not change the OAuth scopes. For the current V6 update, replace Code.gs, Index.html and appsscript.json in the existing project, keeping the deployment URL and key. Save, Deploy → Manage deployments → Edit → New version. If Google permissions are requested, approve them from the editor/deployment. No setup or key rotation is required.

## Meal planning and shopping

The main dashboard shows planned meals for the selected calendar day. Tap **Plan meals** to browse weeks or jump to a date. Select breakfast, lunch, dinner or snack to add/edit one planned meal for that slot. A recipe link, notes and a line-by-line ingredient list are optional. Check **Add ingredients to shopping list** while saving a meal to copy its ingredients to the list in the same action. The checkbox starts unchecked each time so planning a meal does not automatically add groceries. You can also use **Add ingredients to shopping list** on an existing meal in the planner. Both actions copy the entered lines to a household-wide checklist; they do not fetch or scrape recipes. If the meal saves but shopping sync fails, the editor reports the partial result and can retry safely. The list can also be edited directly from the main dashboard or planner. Tick purchased items, remove individual items or clear purchased items. Matching item names are deduplicated (case-insensitive); adding a purchased item marks it needed again. The Meals and Groceries tabs are created on the first authorized request using the existing spreadsheet and permissions. Meal dates already saved as spreadsheet dates are normalized to the spreadsheet timezone when read, edited or removed. The editor confirms the saved values are present after refreshing; ingredients are also visible directly in the planner. Existing rows are preserved; if previous retries created duplicates, the latest active meal is displayed and earlier duplicate rows are archived when editing that slot.

Normal connected status is hidden; offline/sync warnings remain visible. Settings at the bottom contains manual refresh, household editing and disconnect. The existing weather, calendar, chores, profile photos and slideshow remain available.

## V6 — calendar events and display layout

**Existing installations:** replace Code.gs, Index.html **and appsscript.json** (enable manifest visibility in Project Settings). Preserve existing CONFIG values. The new manifest changes the Google Calendar scope from read-only to read/write; use the owner account to authorize, then update the existing deployment with a new version. If an editor authorization prompt is needed, run doGet from the editor, authorize, and redeploy. No setup, key change or new calendar is required. A dedicated shared household calendar is strongly recommended for real family use. The household key grants the ability to edit that configured calendar.

Tap **+ Event** to create a regular event directly in Google Calendar, with date, start/end times or all-day dates, optional location and notes. All-day end dates in the editor are inclusive. Tap an agenda event to edit it or confirm deletion. Recurring events, events owned by others, special event types and events with guests remain read-only in the dashboard. Use Google Calendar for those edits or invitations. The app checks whether the event changed since opening it, and keeps an internal Calendar Requests sheet to prevent duplicate creation on retries. If a write is unconfirmed, check Google Calendar before creating another event. Event changes are online only.

Switch between **3 days**, **Week** (Monday–Sunday) and **Month**, navigate previous/next or tap Today. Dates show event previews; tap a date for its agenda and meals. Calendar data loads separately from the other sections and refreshes with the dashboard.

Tap the − or + button to collapse or expand a section. Settings → Edit household → Display layout (also accessible directly from Settings) allows hiding or restoring calendar, meals, chores, sticky notes, family profiles and weather. Weather supports show/hide. The view preference and section states are saved **on the current device/browser only**, so a phone and the Hearth can use different layouts. Settings and the clock always remain accessible, even when all sections are hidden. Photos and slideshow can also be opened directly from Settings.

Test create, edit, delete, a multi-day all-day event, change view, page to another month, and hide/restore a section. Confirm in Google Calendar on a second device. Local mock tests exercise authorization, date windows, timezones, all-day end dates, duplicate request protection, conflict detection, and guarded event edits, but live Calendar permissions and rendering must still be verified.

## What is deliberately not implemented

Multiple family profiles and individual photos, a shared editable calendar with 3-day, week and month views, assigned/unassigned chores (add/complete, no rewards), sticky notes, local weather and a private photo slideshow are implemented. Profile pictures are uploaded to private Drive; direct Google Photos album syncing remains future work. A daily meal plan, future-date planner, optional recipe links and a shared grocery checklist are implemented. A full recipe catalogue, recipe search, and automatic ingredient scraping are not included. There is not yet background sync, robust offline editing, per-person permissions, or automatic backup; the spreadsheet and photo folder can be exported normally. Old uploads are retained so accidental profile replacement doesn't destroy the previous photo.

The PWA service worker caches only the GitHub-hosted static shell, never private calendar responses. Apps Script's ALLOWALL framing requires clickjacking protections; the embedded page challenges its top-level origin before allowing key entry, but that is not a substitute for server-side authorization. The random household key is a simple prototype access mechanism, not enterprise authentication. A shared browser can retain that key in storage; Disconnect clears it, and rotateAccessKey_ revokes old keys. The repository contains only source code and tests, and Pages publishes only docs/. Never expose keys, calendar IDs, or private photos in its public files.

## Files and verification

- apps-script/Code.gs — data/permissions and Google services
- apps-script/Index.html — touch-friendly interface / standalone demo
- apps-script/appsscript.json — manifest
- docs/ — GitHub-hosted PWA wrapper and browser-only demo; only this folder is published
- tests/core.cjs — local Node tests (no deps)
- tests/smoke.cjs — browser smoke-test script (requires Node Playwright and installed Chromium, set CHROMIUM_PATH if needed)

Run `node tests/calendar.cjs` for Calendar API mock and date/permission regression checks. Core tests cover calendar views, event mutation and layout preference parsing, JS syntax, demo data persistence, duplicate chore ID handling, member assignment, sticky notes, example weather parsing, wrong-key rejection and sheet formula protection. Run `node tests/forecast.cjs` for forecast parsing, request, cache and fallback checks. The actual Open-Meteo response and live Apps Script rendering still require testing. Slideshow tests exercise a mock Sheets/Drive backend and the browser-only data APIs. The meal and grocery backend tests cover authorization, date windows, lazy sheet creation, edits, deletion, deduplication, checklist operations and preservation of existing data; run `node tests/meals.cjs`. Live Apps Script slideshow upload, iOS and Hearth rendering of this update still require verification. To run tests locally: `node tests/core.cjs`; optional `node tests/smoke.cjs` after installing Playwright and Chromium.

References:
- https://developers.google.com/apps-script/guides/web
- https://developers.google.com/apps-script/guides/html/communication
- https://developers.google.com/apps-script/reference/html/x-frame-options-mode


## Chores: completion history and rotation (V7)

Tap **+ Chore** to add a one-time or repeating task. Tap an existing task's name to edit or remove it. A completed task moves out of the active list into **Completed chores**; expand it to see the person and completion time, undo a recent completion or delete history. For assigned chores completion records the assignee; unassigned chores ask who did the work. Clear completed affects the selected profile or everyone, not pending chores. Deleted tasks are archived in the private spreadsheet, so accidental removal need not destroy the original data.

For a chore like dishes, choose Repeat every 1 day, enable rotation, check only the people who should take turns, and select who starts. With three selected kids, each gets a turn every third day. Repeat every 3 days instead means a new turn every 3 days (each kid every 9 days). The next occurrence appears under Upcoming chores until its due date. An overdue occurrence stays with the current person until completed; completion advances to the next person and the next scheduled date after today, without piling up missed occurrences. Removing a pending recurring task stops the series but leaves earlier completions intact. Undo is available only while the next occurrence is pending.

V7 adds columns F–M to Chores on the first authorized load. Existing chore rows, keys, calendars and photos are preserved. There are no new OAuth scopes or scheduled triggers. Update Code.gs and Index.html, preserving the configuration, then deploy a new version of the existing deployment from the owner account. Before updating, back up the spreadsheet.

## V8 — connected calendars, Day view and household colour themes

The calendar always opens in **Everyone / all calendars**. Tapping a family profile filters chores only and returns any temporary calendar filter to Everyone. Use the separate Calendar selector to view just a calendar, or a person's connected calendars plus the shared family calendar. The temporary filter is not saved and returns to Everyone after 60 seconds without interaction. The original configured Google calendar is the only writable calendar from the display. Additional Google calendars and read-only iCal subscriptions are colour-coded; they can be associated with a profile and set to Busy only (titles, locations and descriptions are redacted on the server).

In **Settings → Manage calendars**, add a Google calendar from the calendars shared with or subscribed to by the Apps Script owner's Google account, or paste an HTTPS/webcal publication link. Direct links currently support iCloud published calendars, Outlook published calendars (outlook.office365.com, outlook.office.com, outlook.live.com or outlook.com) and Google Calendar iCal links. For other providers, subscribe using Google Calendar's Other calendars → From URL and then choose the subscribed calendar in Manage calendars. The existing family calendar is always included. Up to six extra calendars can be connected. Removing a source only disconnects it from the dashboard; it does not modify the original calendar.

Public iCal links can be read by anyone with the link. Only publish a calendar you intend to share. Links are protected in the owner's Apps Script properties and never returned to the browser or committed to GitHub. Busy-only display is not account access control: the household access key still grants access to household settings. Work calendar publishing can be restricted by the employer. Use only calendar data you are authorized to share.

Direct feeds are fetched independently from the Google events and cached for five minutes when the result fits the Apps Script cache. If a refresh fails, cached previous events are clearly marked when available. The parser handles standard daily, weekly, monthly and yearly rules including common BYDAY, BYMONTHDAY, BYMONTH, BYSETPOS, COUNT, UNTIL, EXDATE, RDATE, moved or cancelled individual occurrences, all-day dates and supported IANA/Windows time zones. Unusual recurrence rules, custom time zone definitions, large results or failed feeds show a warning rather than silently promising a complete schedule. Links that redirect are rejected for safety. If the feed depends on unsupported rules or redirects, use Google Calendar's native subscription instead. Never rely solely on the wall display for critical appointments.

Day, 3-day, week and month views are available. Three days is the new-device default; existing saved view preferences are retained. The selected day and today receive a larger detailed agenda in the three-day view. The page follows the new day overnight if it was showing today. Other days have compact previews and can be expanded by tapping their date or View day. Settings → Colour theme (also accessible from Edit household) provides Sage, Coastal blue, Warm sand and Soft rose. The theme is shared across household devices, while calendar view and layout are still saved per device.

V8 stores the additional sources and selected theme in script properties, without altering existing spreadsheet rows, access keys, calendar IDs, or OAuth scopes. Replace Code.gs and Index.html, keeping the existing CONFIG overrides and deployment URL, then deploy a new version as the original owner. No new APK is required. The standalone demo uses sample events; it never fetches real subscriptions.

## V9 — weather locations
Settings → **Weather locations** (also in Edit household). Search for a town, city or postal code, choose the matching result, and save up to three locations. Use **Make home** to choose the default; the home location can only be removed after selecting another home. Locations are shared across devices; the weather card's selector appears when there is more than one location. Switching affects only the current device and both its current conditions and detailed forecast; reopening the app starts at home. The forecast uses the selected town's local time zone.

The original configured weather location continues to use the nearest available Environment Canada current observation. New locations use Open-Meteo estimated current conditions at public community coordinates; the 14-day forecast uses Open-Meteo for all locations. Search uses the Open-Meteo geocoding API (GeoNames location data). Some small communities may not be listed: use a nearby town, not a street address. Weather requests do not include the household key, calendar data or photos. Separate location caches and request generations prevent showing another location's conditions while loading or on failure.

Upgrade by replacing Code.gs and Index.html, keeping the existing CONFIG overrides and deployment URL, then deploy a new version from the owner account. No setup, key rotation, new OAuth permissions, or APK change is needed. The existing configured city remains the default until changed; all prior household data remains untouched. Run `node tests/weather-locations.cjs` to test authentication, capacity, home selection, removal, independent caches, failure handling and local timezones. Demo search uses only sample towns (Pain Court, London, Toronto); live geocoding and Hearth rendering require testing.

## V9.1 — Canadian weather search
The location search accepts towns with province names or abbreviations, for example `Stratford Ontario`, `Stratford, ON`, and `Mitchell Ontario`. It filters Canadian results by province, and uses the Natural Resources Canada Geolocator API as a fallback if GeoNames has no matching town. Full Canadian postal codes are truncated to their first three characters (FSA) before being sent to a location provider; the result is the approximate postal area, not an address. Geolocator results without a time zone resolve their zone via Open-Meteo when saved. Positive lookups are cached for one hour. Existing V9 weather IDs, stored locations and access keys are preserved; no new permissions are needed. The current conditions and forecast logic remain unchanged.

Update Code.gs and Index.html with existing CONFIG overrides retained, then deploy a new version as the original owner. Test Canadian town searches and postal prefixes live before handoff. The mocked regression tests exercise the provider schemas, Canadian province filtering, fallback results, FSA truncation and preservation of existing data: `node tests/weather-search.cjs`. Live external requests are not part of automated tests.
