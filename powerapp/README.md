# Chat & Polls Power App

The Chat & Polls submenu of Forester Ready, rebuilt from the Unit Returns design. It has five screens:

| Screen | What it does |
| --- | --- |
| `scrChat` | Channel chat. The open return for the channel appears as a card with live option bars that you can vote on. Messages and returns posted to the channel show in the feed. |
| `scrReturns` | Returns hub: **To do / Open / Locked / Mine** tabs, **New return**, and four templates (Availability, Meal count, Kit sizes, Contact check). |
| `scrOutstanding` | **Who's left**: people who haven't answered, filtered by section. It has **Call**, **Answer for** (recorded on behalf), and **Send reminder** (posts in the chat). |
| `scrRollup` | Roll-up: totals, a by-section table, a list of "not attending / no answer" names, **Lock now** for the owner, **Copy as table**, and **Open in Excel**. |
| `scrAdmin` | Admin (admins only): links to the lists, retention, and a two-tap **Purge expired** for chat messages older than 90 days. |

**Responsive layout:** below 900 px wide the app has bottom tabs. At 900 px and wider, a dark green side rail replaces them. At 1200 px and wider, the chat screen puts the return card beside the feed.

## Files

- `paste/<screen>.yaml`: the screen's controls, ready for **Paste code** in Power Apps Studio. Each screen is one root container, plus a popup where the screen has one.
- `src/*.pa.yaml`: the same screens as full Power Apps source files (schema v3), for `pac canvas pack`, plus `App.pa.yaml` with **Formulas** and **OnStart**.
- `build.py`: generates both folders. To change a list name, column, colour or size, edit it here and run `python3 powerapp/build.py`. Don't hand-edit the YAML, because the next build overwrites it.

## Set up in Power Apps Studio

1. **Settings › Display:** turn off **Scale to fit** and **Lock aspect ratio**. Without this the layout can't respond to screen width.
2. **Data:** add the six SharePoint lists below as data sources.
3. **App** in the tree view:
   - Paste the `Formulas` block from `src/App.pa.yaml` into **App.Formulas**, without the leading `=`.
   - Paste the `OnStart` block into **App.OnStart**, without the leading `=`.
   - Set `gblSiteUrl` in OnStart to your site.
   - Set **StartScreen** to `scrChat`.
4. For each screen, add a blank screen with the exact name (`scrChat`, `scrReturns`, `scrOutstanding`, `scrRollup`, `scrAdmin`).
   - Set its **Fill** to `clrPage`.
   - Set its **OnVisible** from the screen's `src/*.pa.yaml` file. Only scrChat, scrRollup and scrAdmin have one.
   - Right-click the screen in the tree view, choose **Paste code**, and paste the whole matching `paste/<screen>.yaml` file.
5. Run **App › Run OnStart**, then preview.

## SharePoint lists this expects

The lists already exist. Below are the names and columns these screens use. Where yours differ, change the names in `build.py`, rebuild, and paste again. Choice columns are read with `.Value`; if a column is plain text, remove the `.Value` in `build.py`.

| List | Columns used |
| --- | --- |
| **Members** | `Title` (rank and name), `Email`, `Section` (choice), `Role` (choice: Member, Section comd, Admin), `Phone` |
| **Channels** | `Title`, `Subtitle`, `Pinned` (multiple lines) |
| **ChatMessages** | `Title` (message text), `ChannelID` (number), `ReturnID` (number, blank for a plain message), plus the built-in `Created` and `Created By` |
| **Returns** | `Title`, `Kind` (choice: Return, Poll, Report), `Owner`, `Audience`, `ClosesAt` (date and time), `Status` (choice: Open, Locked), `LockedAt` (date and time), `ChannelID` (number), `Questions` (number) |
| **ReturnOptions** | `Title`, `ReturnID` (number), `SortOrder` (number) |
| **Responses** | `Title` (member name), `ReturnID`, `MemberID`, `OptionID`, `RecordedByID` (all numbers; `RecordedByID` is blank when people answer for themselves) |

## How it behaves

- **Who you are:** `gblMe` is the Members row whose `Email` matches the signed-in user. If nobody matches, voting and Admin won't work, so check the Email column first.
- **Data loading:** OnStart loads everything into collections, and every write patches SharePoint and the collection together, so screens update immediately.
  - Responses are loaded one return at a time (`ReturnID = n`), which keeps each query delegable.
  - The other lists are loaded whole, so they must stay under the app's data row limit (default 500; set it to 2000 in **Settings**). That is plenty for a company.
- **Closed returns:** a return counts as closed when `Status` is Locked **or** `ClosesAt` has passed. **Lock now** on the roll-up, shown only to the owner, stamps `Status` and `LockedAt`.
- **To do:** returns you haven't answered, plus, for section comds, returns closing within 3 days where your section still owes answers. The Returns tab badge counts these.
- **Send reminder:** posts a chat message naming the people still to answer. Sending email or Teams messages would need an extra connector.
- **Open in Excel:** opens the Responses list filtered to the return. Use **Export › Export to Excel** there. Canvas apps can't download a file by themselves.
- **Purge expired:** deletes chat messages older than 90 days. SharePoint may warn that `RemoveIf` on a date isn't delegable. That's fine below the row limit; for more, run the purge from a Power Automate flow instead.

## Known limits

- **Chat message height:** chat rows are a fixed height (about 3 lines), and longer messages scroll inside their bubble. Making rows grow with their text needs a flexible-height gallery, which can't be set reliably in pasted code. Swap the gallery in Studio if you need it.
- **Checks done:** the YAML validates against Microsoft's pa.yaml v3 schema, and every control name is unique. It has **not** been opened in Studio yet.
  - The control versions are taken from a working app export: `GroupContainer@1.3.0`, `Label@2.5.1`, `Classic/Button@2.2.0`, `Classic/Icon@2.5.0`, `Gallery@2.15.0`, `Rectangle@2.3.0`.
  - `Classic/TextInput@2.3.2` is the exception: if Studio rejects it, set `V_TEXTINPUT` in `build.py` to the version your tenant shows and rebuild.
