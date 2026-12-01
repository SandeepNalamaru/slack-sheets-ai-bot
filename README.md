# Slack inventory bot (Slack + AI + Google Sheets)

Tag a bot in Slack in plain English, and your Google Sheet updates itself:

```
@inventory ordered 3 Apples WMT-12302027
```
> ✅ Updated the inventory sheet:
> • Apples (WMT-12302027): 5 → 8 (+3)

- **Free to run.** It's a Google Apps Script that lives inside the sheet. It uses Google's free Gemini API, or Claude if you prefer.
- **Nothing to install or host.** Setup happens in your browser.
- **Safe by design.** The AI only *reads* the message. Plain code checks every value, does the arithmetic and writes the sheet. If anything looks wrong, nothing is changed and the bot says why.

---

## What it can do

| Say | What happens |
|---|---|
| `@inventory ordered 3 Apples WMT-12302027` | Adds 3 to that CAT #, or creates the row if it's new |
| `@inventory used 2 WMT-12302027` | Subtracts 2 (never below 0) |
| `@inventory WMT-12302027 should be 10` | Sets the quantity to exactly 10 |
| `@inventory remove WMT-12302027` | Deletes the row |
| Several items in one message | All are applied, or none are, if any item has a problem |

Every change is also written to a **Log** tab: who made it, what changed, the quantity before and after, and a link to the Slack message.

The sheet has two tabs:
- **Inventory:** Item Name · CAT # · Quantity · Last Ordered · Last Updated By
- **Log:** Timestamp · Who · Action · CAT # · Item Name · Change · Qty Before · Qty After · Slack Message

---

## How it works

```
Slack @mention ──► doPost()  saves the message to a queue, answers Slack instantly
                     │
   every minute ──► processQueue()
                     ├─ AI (Gemini or Claude) reads the message ──► JSON in a fixed format:
                     │     {action: add|subtract|set|delete, item, cat, qty, order_date}
                     ├─ Code checks it:
                     │     • the CAT # really appears in the message (not invented or shortened)
                     │     • the quantity is a positive number, the date is real and not in the future
                     │     • subtract/set/remove only apply to items already in the sheet
                     ├─ Code does the arithmetic and updates the Inventory tab + Log tab
                     └─ Replies in the Slack thread: ✅ done / ❓ what to fix / ❌ error
```

**What the AI sees:** only the instructions in `SYSTEM_PROMPT`, the message date and the message text. It never sees the sheet, and it has no memory between messages. The code finds rows and adds the numbers. That split, with AI for language and code for data, is why it's reliable.

**Why a queue:** Slack expects an answer within 3 seconds, and resends the message if it doesn't get one. The AI takes longer than that. So the script answers immediately, does the work a minute later, and remembers each message's ID so that Slack's resends never create duplicate updates.

---

## Setup (about 30 minutes)

You need:
- a **paid or free Slack workspace** where you're allowed to create an app (if your workspace requires it, an admin will need to approve the app);
- a **Google account that can run Apps Script**. A personal Gmail works. Some school or company accounts block Apps Script; see Troubleshooting.
- a **free Gemini API key**, or an Anthropic API key with credits if you want Claude.

> **Tip:** do the whole setup in **one browser window that's signed in to only one Google account**. Being signed in to several accounts is the #1 cause of Apps Script's "An unknown error has occurred".

### 1. Create the sheet and add the code
1. Create a new Google Sheet, for example "Lab Inventory".
2. Open **Extensions → Apps Script**. Delete the sample code, paste in all of [`Code.gs`](Code.gs), and press **Ctrl+S**.

### 2. Add your AI key
1. Get a free key at **aistudio.google.com → Get API key**.
2. In Apps Script, open **Project Settings** (gear icon) → **Script Properties** → **Add script property**:
   `GEMINI_API_KEY` = your key → **Save script properties**.
3. Back in the editor, choose **`ping`** in the function menu → **Run**. Approve the permissions: Review permissions → your account → Advanced → Go to … (unsafe) → Allow. "Unsafe" just means Google hasn't reviewed your own script.
4. The log should end with `3. Gemini replied: 200 (key works, model found)`.

### 3. Create the tabs and test the AI
1. Run **`setup`**. This creates the **Inventory** and **Log** tabs and a 1-minute timer.
2. Run **`testAI`**. It shows what the AI read from a sample message and what the bot *would* do. It doesn't change the sheet.
3. While you're in Project Settings, check the **Time zone**. It decides what "today" means.

### 4. Deploy it as a web app
1. Click **Deploy → New deployment** → gear icon → **Web app**.
2. Set Execute as: **Me**. Set Who has access: **Anyone**. Slack has to be able to reach it, and the script rejects requests without your Slack verification token.
3. Click **Deploy**, then copy the **Web app URL**, which ends in `/exec`. Keep it private.

### 5. Create the Slack app
1. Open [`slack-manifest.json`](slack-manifest.json) and replace `PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE` with your `/exec` URL.
2. Go to **api.slack.com/apps → Create New App → From a manifest**, pick your workspace, paste the JSON → **Create**.
3. Open **Event Subscriptions** and check that the Request URL shows **Verified ✓**.
4. Open **OAuth & Permissions → Install to Workspace**.

### 6. Connect Slack to the script
In Apps Script → Project Settings → Script Properties, add:

| Property | Where to find it |
|---|---|
| `SLACK_BOT_TOKEN` | Slack app → **OAuth & Permissions** → Bot User OAuth Token (`xoxb-…`) |
| `SLACK_VERIFICATION_TOKEN` | Slack app → **Basic Information** → App Credentials → Verification Token |

### 7. Try it
1. In your Slack channel, type `/invite @inventory`.
2. Post `@inventory ordered 5 Apples WMT-12302027`. A ✅ reply should appear within about a minute, and the row should appear in the sheet.

---

## Customizing

Everything you're likely to change is at the top of `Code.gs`. **After editing the code, deploy a new version:** Deploy → Manage deployments → ✏️ Edit → Version: **New version** → Deploy. Otherwise Slack keeps running the old code. The URL stays the same.

| I want to… | Change |
|---|---|
| Rename the tabs | `CONFIG.INVENTORY_TAB`, `CONFIG.LOG_TAB` |
| Change how the AI interprets messages (new wording, new rules, another language) | `SYSTEM_PROMPT` |
| Change the help examples the bot shows | `EXAMPLES` |
| Use a different Gemini model, or pin a version for stable behaviour | `CONFIG.GEMINI_MODEL`, or the Script Property `GEMINI_MODEL` |
| Use Claude instead of Gemini | Script Properties: `AI_PROVIDER` = `claude`, `ANTHROPIC_API_KEY` = your key. Optional: `CLAUDE_MODEL` (default `claude-opus-5-5`; `claude-haiku-5-5` is cheaper) |
| Rename the bot | `display_information.name` and `bot_user.display_name` in the manifest (or in the Slack app settings) |
| Reorder or rename the Inventory columns | `INVENTORY_HEADERS` and `COL` together (`COL` is each column's position, starting at 1). Update the sheet's header row to match. |
| Use this for something other than lab supplies | Edit `SYSTEM_PROMPT` and `EXAMPLES`. The add/subtract/set/delete logic works for any "count of things identified by a code". |

### Adding a new field (example: Vendor)
1. Add `'Vendor'` to `INVENTORY_HEADERS`, add `VENDOR: 6` to `COL`, and add a **Vendor** header in the sheet.
2. Add `vendor` to **both** answer formats: in `CHANGE_SCHEMA` add `vendor: { type: ['string', 'null'] }`, and in `GEMINI_SCHEMA` add `vendor: { type: 'STRING', nullable: true }`. Add it to each `required` list, and to Gemini's `propertyOrdering`.
3. Add a rule to `SYSTEM_PROMPT`, for example: `- vendor: the supplier name if mentioned, else null.`
4. In `planChanges`, carry it into the change object: `vendor: it.vendor`. In `applyChanges_`, write it: `sheet.getRange(row, COL.VENDOR).setValue(...)` for existing rows, and `values[COL.VENDOR - 1] = ...` for new rows.
5. Run `node tests/logic.test.js`, then `testAI`, then deploy a new version.

### Adding a new action (example: "move to another lab")
Add it to the `enum` in both schemas, describe it in `SYSTEM_PROMPT`, then handle it in `planChanges` (checks and arithmetic) and in `applyChanges_` (writing it). Follow how `subtract` is handled.

---

## Testing

`tests/logic.test.js` runs the whole flow offline, with fake Google, Slack and AI services: queue, duplicates, retries, checks, arithmetic, partial failures. You need [Node.js](https://nodejs.org):

```
node tests/logic.test.js
```

Run it after every code change, before pasting the code into Apps Script.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| **"An unknown error has occurred, please try again later"** in Apps Script, even for a tiny function | You're signed in to several Google accounts, or your organization blocks Apps Script. Close all private windows, open a new one signed in to **only** the sheet owner's account, and reload. If it still fails on a school or work account, use a personal Gmail. |
| `ping` says the key is missing | The Script Property name is misspelled, or it wasn't saved. Check for extra spaces. |
| `Gemini API error 404` | Google renamed the model. Pick a current model in AI Studio and set the Script Property `GEMINI_MODEL`. |
| `Gemini is overloaded` / 503 | Google's free tier is busy. The bot tries the backup model, then retries each minute for a few minutes, so no action is needed. |
| Claude: "not scoped to a workspace" | Create the API key *inside* a workspace in the Anthropic Console, or set `ANTHROPIC_WORKSPACE_ID`. |
| Claude: "credit balance is too low" | The Anthropic API is prepaid and billed separately from claude.ai plans. Add credits, or use Gemini. |
| Slack: Request URL not verified | Make sure the URL ends in `/exec` and that the deployment's access is **Anyone**. |
| The bot never replies | Make sure the bot is invited to the channel (`/invite @inventory`). In Apps Script, open **Executions** (☰▶ icon): no `doPost` runs means Slack isn't reaching the script; failed `processQueue` runs show the error. |
| A code change has no effect | Deploy a **new version** (see Customizing). |
| `Exceeded maximum execution time` or quota errors | The free Apps Script limit is about 90 minutes of timer runtime per day. The 1-minute timer uses roughly 15–25 of those. Very busy channels may need a paid Google Workspace account. |

---

## Known limits

- **CAT # is the key.** A message without a CAT # is rejected, even if the item name is already in the sheet. CAT #s that differ only by punctuation, like `ABC-123` and `ABC1-23`, are treated as the same item.
- **No units.** "2 cases" and "2 bottles" both count as 2. Agree on one unit per CAT #, or add a Unit column (see Adding a new field).
- **Anyone in the channel can change or remove anything.** Use the Log tab to see who did what, and to undo a change by hand.
- **No thread follow-ups or message edits.** To correct something, post a new message that tags the bot. Editing or deleting a Slack message doesn't change the sheet.
- **A reply can take up to about a minute** because of the 1-minute timer.
- **A rare double-apply.** If Apps Script crashes in the instant between writing the sheet and recording that the message was handled, that message could be applied twice. Check the Log tab if numbers look off.
- **Security:** the script checks Slack's verification token. Slack now recommends checking a signing secret instead, but Apps Script can't read the request headers that this needs. Keep the web app URL private. For sensitive use, host the bot somewhere that can verify Slack's signature.
- **Privacy:** on Gemini's free tier, Google may use the messages to improve its products. Don't put sensitive information in the channel, or use a paid tier or Claude.
- **Ownership:** the script runs as the account that deployed it. Use a shared lab or team account, not a personal one, so the bot doesn't stop working if that person leaves.

## Files

| File | What it is |
|---|---|
| `Code.gs` | The whole bot. Paste it into Apps Script. |
| `slack-manifest.json` | Slack app settings: name, permissions, events |
| `tests/logic.test.js` | Offline tests (`node tests/logic.test.js`) |
