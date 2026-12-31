# MediaVault – CW2 video script (target 4:40, hard limit 5:00)

Brief rules: show the running app doing CRUD through the REST API, all Azure
resources used, Logic Apps, Functions, database, CI/CD, the URIs used for CRUD,
and name every advanced feature and show it working. Camera on. **No CW1 slides.**
Over 5:30 costs 10% of the video mark, over 6:00 costs 20%.

Rubric weights: Implementation 35% · Use of Azure resources 35% · Advanced features 20% · Video 10%.

Narration is about 680 words, roughly 4:30 at a relaxed pace. Practise once with a timer.

---

## Before you record (15 minutes)

1. **Tabs, in this order** (all already signed in):
   1. Site: https://stmediavaultsa01.z1.web.core.windows.net (DevTools open on the **Network** tab, filter `azure`)
   2. Portal: resource group `rg-mediavault` (Overview, resource list)
   3. Portal: `la-media-create` → Run history
   4. Portal: `cosmos-mediavault-01` → Data Explorer → `mediadb` / `media` / Items
   5. Portal: `func-mediavault-01` → Functions list
   6. GitHub: `shahedlxix/mediavault` → Actions → the latest green run
   7. Portal: `appi-mediavault` → Logs, with query 3 or 4 from `docs/kql-queries.md` pasted in
   8. Portal: `ag-mediavault` / Alerts → Alert rules
2. **Have ready on your desktop:** one real photo of your own (an outdoor or street scene gets good AI tags) and a short phone video, 10 seconds or less.
3. Upload 3–4 photos in advance so the feed looks full. Use the name you'll use on camera.
4. Run the tests once: `scripts\test_api.py`, `test_upload_flow.py` and `test_processing.py` should all pass.
5. Close email and notifications, zoom the browser to 110–125%, and hide bookmarks.
6. Panopto Capture: screen plus camera, microphone check.

---

## Run of show

| Time | Show on screen | Say |
|---|---|---|
| **0:00–0:15** | Camera big, then the site home page | "Hi, I'm ___. This is MediaVault, a cloud-native photo and video sharing app I built and deployed on Azure. Everything you'll see is live, in Germany West Central." |
| **0:15–0:35** | Tab 2: resource group list, scroll slowly | "Everything is in one resource group: a storage account for the website and files, Cosmos DB for metadata, five Logic Apps that form the REST API, a Function App, Event Grid, Azure AI Vision, and Application Insights with Log Analytics for monitoring. It's all serverless, and this month it has cost nothing: all free tiers." |
| **0:35–1:10** | Site: Upload page. Choose your photo, give it a title, album and tags, then upload (progress bar) | "Let's **create** something. When I upload, the browser first asks a Function for a 15-minute, write-only link to just this one file. That's the Valet Key pattern, so there are no storage keys in the browser. The file goes straight to private Blob Storage, then this POST to the create Logic App saves the details in Cosmos DB." Point at the POST in the Network tab and **read out the URI shape**: `…logic.azure.com/workflows/…/triggers/manual/paths/invoke`. |
| **1:10–1:35** | Stay on the item page; the "Analysing with Azure AI Vision…" box changes to tags | "Notice this panel. Uploading the file raised a BlobCreated event. Event Grid triggered a Function that made a thumbnail and asked Azure AI Vision for tags. That's event-driven, and it happens in the background, in about one second." |
| **1:35–2:05** | Feed (thumbnails), search for one AI tag, open the item, **Edit** the title and save, then **Delete** another item and confirm it's gone | "**Read**: the feed lists items with a GET, uses the small thumbnails, and search matches the AI tags too. **Update**: I edit the title, which is a PUT to /media/{id}. **Delete**: a DELETE removes the Cosmos item and, inside the same Logic App, both the file and its thumbnail from storage, so no orphaned blobs." |
| **2:05–2:40** | Tab 3: the run you just made; open it and show the steps going green | "Here is the API. Five Logic Apps: POST create, GET list, GET by id, PUT update and DELETE. Each validates its input and returns proper status codes: 201, 404 and so on. They reach Cosmos DB with a managed identity, not a key." |
| **2:40–3:00** | Tab 4: open the item you uploaded; point at `userId`, `thumbnailPath`, `aiTags` | "In Cosmos DB, NoSQL, items are partitioned by userId, so one user's gallery is a single-partition query, which scales. You can see the thumbnail path and the AI tags the Function wrote." |
| **3:00–3:15** | Tab 5: `upload_url`, `read_urls`, `process_media` | "The Function App, on Flex Consumption, has three functions: two issue short-lived SAS links signed with a user-delegation key, and one does the processing." |
| **3:15–3:45** | Tab 6: the green run with the four jobs; open the smoke-test job | "**Advanced feature one: CI/CD.** Every push to main runs GitHub Actions: checks, including a secret scan, then it deploys the Functions and the website and smoke-tests the live API, about forty checks. It signs in to Azure with OpenID Connect, so there's no password stored in GitHub." |
| **3:45–4:15** | Tab 7: run the KQL query; then tab 8: alert rules | "**Two: monitoring.** Application Insights collects page views, API calls and custom events like `upload_completed` from the browser, plus Function traces. Here's a KQL query over that data. I also set seven metric alerts, for failed Logic App runs, Function errors and Cosmos throttling, which email me through an action group. **Three: Azure AI Vision auto-tagging**, which you saw earlier." |
| **4:15–4:40** | Camera big again | "**Four: Entra External ID sign-in** was planned, but the university blocks students from creating tenants and app registrations, so names are kept in the browser for now and ownership is checked only in the UI. That's the main limitation, along with the API addresses being visible in the browser; API Management would fix both. Captions also aren't offered in our region, so it uses tags only. It scales automatically: serverless compute, Cosmos autoscale and Event Grid retries. Thanks for watching." |

Stop recording at about **4:40–4:50**.

---

## Things to point at (easy marks)

- **URIs for CRUD:** in DevTools, click a request and show the Request URL and method. Do it for POST and DELETE at least.
- **Status codes:** 201 on create, 204 on delete, both visible in the Network tab.
- **Security choices:** private containers, so opening a blob URL without a SAS returns 409; managed identities everywhere; no keys in the repo; signed links expire.
- **Pricing:** free tiers, a 0.1 GB/day log cap, 30-day retention, and £0 for this resource group so far.

## If something goes wrong on camera

- An upload looks stuck: the AI box polls for up to a minute. Carry on talking and come back to it.
- A GitHub run is still queued (there was a GitHub incident): show the last green run, or the workflow file and the jobs list instead.
- Logs are empty: App Insights can lag 2–5 minutes. Run the KQL query just before recording, using `ago(1d)`.
