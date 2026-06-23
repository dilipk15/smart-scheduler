# Smart Scheduler — Simple Edition

A **free, open-source appointment booking page** that lives in a Google Sheet.

You list your available times per weekday. Visitors pick a date + time, fill name + email, submit. Booking lands in your sheet + both sides get a confirmation email. **$0/month, no SaaS, no monthly fees.**

Replaces Calendly, Acuity, Cal.com, TidyCal, SimplyBook.me ($9–$20/user/month).

---

## What you get

- 📅 **Public booking page** — share one URL, anyone can book a time
- 🗓️ **Built-in monthly calendar** — auto-greys out days you don't work + days too far ahead
- ⏰ **Times pulled live from your sheet** — list per weekday, comma-separated (e.g., `Monday | 09:00, 10:00, 14:00`)
- 🚫 **Anti-double-book** — LockService-protected; two visitors can't book the same slot
- 📧 **Auto confirmation email** to visitor (customizable subject + body in Settings)
- 📨 **Auto notification email** to owner with attendee details
- 📊 **Bookings log** — every booking lands in the Bookings tab, color-coded by status
- 🎨 **Brand color** customizable
- 🌍 **Visitor sees times in your local timezone** (whatever you set the script timezone to)

---

## Install in 3 minutes

**Only 3 files to set up.** That's the whole project.

### Step 1 — Create the Sheet + project
1. Create a new blank **Google Sheet**
2. **Extensions → Apps Script**

### Step 2 — Paste the code (3 files)
3. **`Code.gs`** — Paste content of [`Code.gs`](Code.gs) into the default editor file, save (Ctrl+S)
4. **`appsscript.json`** — ⚙ Project Settings → tick "Show appsscript.json manifest" → open it → paste content of [`appsscript.json`](appsscript.json), save
5. **`Index`** (HTML) — Files → **➕ → HTML** → name it exactly `Index` (no extension) → paste content of [`Index.html`](Index.html), save

You should now have these 3 files in the editor's left sidebar:
- `Code.gs`
- `appsscript.json`
- `Index` (HTML)

### Step 3 — Install + deploy
6. Back to the Sheet → refresh (F5)
7. Menu **📅 Smart Scheduler → ▶ Run Setup** → authorize (Google asks for Spreadsheet + Gmail access)
8. **Deploy → New deployment** → ⚙ → Web app → Execute as: **Me** · Access: **Anyone** → **Deploy**
9. Copy the deployed URL (ends in `/exec`)
10. Settings tab → paste the URL into the **`web_app_url`** cell (for your reference)

### Step 4 — Test
11. Open the URL in a new browser tab → you should see the calendar
12. Pick a weekday → see times → pick one → fill form → click Confirm
13. Check your email — you should receive the confirmation (as the test visitor) AND the owner notification
14. Open the Bookings tab — your booking appears there

That's it.

---

## How the sheet works

Three tabs:

### 1. Availability
Edit your working times per weekday. One row per weekday, times comma-separated (HH:MM, 24-hour):

| weekday | times |
|---|---|
| Monday | 09:00, 10:00, 11:00, 14:00, 15:00, 16:00 |
| Tuesday | 09:00, 10:00, 11:00, 14:00, 15:00, 16:00 |
| Wednesday | 10:00, 11:00, 14:00 |
| Thursday | 09:00, 14:00 |
| Friday | 09:00, 11:00, 14:00, 16:00 |

To block a whole day, **delete that weekday's row**. To take a day off this week only, just don't list times — but the cleanest way is to add the booking yourself manually (or block with another tool).

### 2. Bookings (auto-populated)

| booking_id | created_at | date | time | name | email | phone | notes | status |
|---|---|---|---|---|---|---|---|---|
| B17500... | 2026-06-23 14:22 | 2026-06-25 | 14:00 | Sarah | sarah@... | 555-... | First meeting | confirmed |

- **Green** rows = confirmed
- **Red** rows = cancelled

The system reads this tab to know which times are already taken, so a booked slot disappears from the booking page automatically.

### 3. Settings

Every option with a plain-English "what it does" column:

| setting | value | what it does |
|---|---|---|
| business_name | Acme Consulting | Header on the booking page + emails |
| appointment_label | Discovery Call | What your bookings are called |
| owner_name | Alex Morgan | Sign-off on emails |
| owner_email | (auto-detected) | Where owner notifications go |
| brand_color | `#0F766E` | Booking page accent color (hex) |
| days_ahead | 30 | How far visitors can book ahead |
| notify_owner | TRUE | Email YOU when someone books |
| confirmation_subject | `Your {{appointment_label}} is confirmed — {{date}} at {{time}}` | Visitor email subject |
| confirmation_body | (full email body with placeholders) | Visitor email body |
| web_app_url | (paste yours) | For your reference |

Placeholders: `{{name}}`, `{{date}}`, `{{time}}`, `{{owner_name}}`, `{{business_name}}`, `{{appointment_label}}`

---

## How the booking flow works

```
1. Visitor opens your URL
   ↓
2. Sees a monthly calendar — only weekdays with availability are clickable
   ↓
3. Picks a date → server reads Availability tab + Bookings tab
   → returns times for that weekday that aren't already booked
   ↓
4. Visitor picks a time → form appears (name, email, phone, notes)
   ↓
5. Visitor submits → server validates → LOCK acquired
   → re-checks slot is still free → creates booking → sends 2 emails
   ↓
6. Visitor sees ✅ "Appointment booked!" card inline
```

---

## Anti-double-book (the clever bit)

Two visitors clicking the same slot at the exact same moment:

```javascript
const lock = LockService.getDocumentLock();
lock.waitLock(10000);  // wait up to 10s
try {
  // Re-check availability inside the lock
  if (!stillAvailable) return { error: 'Just got taken — pick another.' };
  // Save booking + send emails
} finally { lock.releaseLock(); }
```

Whoever gets the lock first wins. The other sees "Sorry, that time was just taken" and picks another slot.

---

## What's intentionally out (honest 80/20)

| Paid platforms have | Smart Scheduler (this version) |
|---|---|
| Multiple event types / services | ❌ One type only — every slot is the same |
| Google Meet auto-link | ❌ Add manually in your confirmation email body (use a static Meet/Zoom URL) |
| Payment collection | ❌ Add a payment link to the confirmation email body |
| Round-robin team booking | ❌ Single calendar/owner |
| SMS reminders | ❌ Email only |
| Native mobile app | ❌ Mobile-responsive web page |
| Cancellation links | ❌ Email the owner to cancel (or update status in Bookings tab manually) |
| Recurring availability rules engine | ❌ Just weekday × comma-separated times |

If you need that 20%, pay for Calendly. If you don't, this covers the 80% for $0.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| Menu doesn't appear | Refresh the Sheet (F5). If missing, run `setup` from the Apps Script editor. |
| Booking page shows error | Check that the `Index` HTML file exists with exactly that name (case-sensitive, no extension shown) |
| Calendar dates all greyed out | Your Availability tab is empty → run setup() again, or add at least one weekday row |
| Calendar shows but no times when I click a date | Your Availability sheet has no row for that weekday. Add one. |
| Confirmation email not received | Daily Gmail limit is 100 (free Gmail) / 1500 (Workspace). |
| Times stored in sheet but not appearing | Check the format — must be `HH:MM, HH:MM, ...` comma-separated, 24-hour |
| Booking succeeds but page goes blank | Hard refresh (Ctrl+Shift+R) to clear iframe cache |
| Want to add a service type | Out of scope for this simple version — every slot is the same length |
| Reset from scratch | Menu → **⚠️ Reset everything** → confirm → run setup again |

---

## When you change anything in Code.gs or Index.html

**You must push a new deployment version** — Apps Script does NOT hot-reload web apps:

1. Apps Script editor → **Deploy → Manage deployments**
2. Click **✏️ pencil** on your deployment
3. **Version dropdown → "New version"**
4. Click **Deploy**
5. Hard refresh your booking URL (Ctrl+Shift+R)

This catches everyone the first 5 times. Just memorize: edit → save → new version → deploy.

---

## License

MIT — fork it, use it, sell it.

## Need it customized for your business?

Custom branding, payment processor integration, multiple event types, team scheduling, CRM integration? Get in touch — link on the landing page.

*Built by [Dilip Kashyap](https://dilipkashyap15.medium.com/). The fourth in the free SMB automation suite: Smart Scheduler wins the meeting → Quote Generator wins the deal → Invoice Chaser gets you paid → Member Hub keeps them coming back.*
