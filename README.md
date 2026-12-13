# Pop: PowerPoint alignment toolkit

Pop is a PowerPoint add-in. It adds a **Pop** tab to the ribbon. **Open Pop** opens a side pane with five tools:

| # | Tool | What it does |
|---|------|--------------|
| 1 | **Copy & Apply** | Copy an element's position, size and text style. Apply any part, or all of it, to other elements, or to the matching element on every slide. |
| 2 | **Equal Spacing** | Even gaps in a row, a column or a grid. Edge-to-edge or centre-to-centre. The first and last objects stay fixed. |
| 3 | **Swap Positions** | Two shapes trade places. Sizes stay the same, and any alignment they share is kept. |
| 4 | **Straighten Lines** | Lines within 10° of flat or upright become perfectly straight, pivoting on their midpoint. |
| 5 | **Reset Padding & Auto-Fit** | Sets inner margins to your value (default 0 pt), turns word wrap on and stops auto-shrink. |

It works in PowerPoint for **Mac**, **Windows** and **the web** (Microsoft 365).

---

## Files

```
pop/
├── manifest.xml     ← the file each user loads into PowerPoint
├── taskpane.html    ← the pane
├── taskpane.css
├── taskpane.js      ← all the logic
├── commands.html
└── assets/          ← icons
```

---

## Setup (once, about 10 minutes)

Office add-ins are web pages, so Pop's files must be hosted at an **https** address. GitHub Pages does this for free.

### Step 1: Host the files on GitHub Pages
1. Create a free account at github.com, if you don't have one.
2. Click **New repository**. Name it `pop`, set it to **Public**, and click **Create**.
3. Click **uploading an existing file**. Drag in *everything inside* the `pop` folder, including the `assets` folder, and click **Commit changes**.
4. Go to **Settings → Pages**. Under *Branch*, choose `main` and `/ (root)`, then click **Save**.
5. After a minute, your address appears there: `https://YOUR-USERNAME.github.io/pop`.
   Check it by opening `https://YOUR-USERNAME.github.io/pop/taskpane.html` in a browser. You should see the Pop pane.

### Step 2: Point the manifest at your address
`manifest.xml` currently points to `https://localhost:3000`. Replace **every** occurrence with your address, with no slash at the end.

- **Mac Terminal**, run from inside the folder that holds `manifest.xml`:
  ```bash
  sed -i '' 's#https://localhost:3000#https://YOUR-USERNAME.github.io/pop#g' manifest.xml
  ```
- **Or** open `manifest.xml` in any text editor and use Find & Replace All.

Upload the edited `manifest.xml` to the repository too, so others can download the correct copy.

### Step 3: Load Pop into PowerPoint

**Mac**
1. Quit PowerPoint.
2. In Finder, press **Cmd+Shift+G** and paste:
   `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef`
   If the `wef` folder doesn't exist, create it.
3. Copy `manifest.xml` into that folder.
4. Open PowerPoint and any presentation. Go to **Home → Add-ins** (or **Insert → Add-ins → My Add-ins**), find **Pop** under *Developer Add-ins*, and click it.
5. The **Pop** tab appears in the ribbon. Click **Open Pop**.

**Windows**
- **Newer Microsoft 365:** go to **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in** and choose `manifest.xml`.
- **If that option is missing:** put `manifest.xml` in a shared network folder. Then go to **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**, add the folder's network path, tick **Show in Menu**, and restart PowerPoint. Pop is then under **Insert → My Add-ins → Shared Folder**.

**PowerPoint on the web**
- Go to **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in** and choose `manifest.xml`.

### Sharing with others
Send them **only `manifest.xml`** (the edited one), plus Step 3. Everyone uses the same hosted code. When you update the files on GitHub, everyone gets the update the next time they open Pop.

---

## Using Pop

### 1. Copy & Apply
- Select the correctly placed element and click **Copy**. The clipboard box shows what was saved.
- Select the element that's off and click **Apply Position**, **Apply Size**, **Apply Both**, **Apply Text Style** or **Apply All**.
- **Several objects selected:** Apply Position moves them **as one block** and keeps their spacing. Apply Size and Apply Text Style act on each object. Apply Both and Apply All resize each object, then move the block.
- **Apply to All Slides:** pick what to apply from the dropdown. Pop finds the same *placeholder type* (Title, Subtitle, Body…) on every other slide. For loose text boxes it matches by *shape name*.
  **Tip:** to use this with loose text boxes, give them the same name on every slide. Use **Home → Arrange → Selection Pane** and double-click a name to rename it.
- The clipboard is temporary. A new Copy replaces it, and closing PowerPoint clears it.

### 2. Equal Spacing
- Pick **Edge-to-edge** or **Centre-to-centre**. Hover over either one for the difference.
- Select 3 or more objects and click **Horizontal** (a row) or **Vertical** (a column).
- **Grid Spacing:** select objects arranged in rows and columns. Gaps between columns and between rows become even, and the top-left and bottom-right objects stay put. Grids with a missing cell work too.
- If the objects can't fit without overlapping, Pop tells you and moves nothing.

### 3. Swap Positions
Select exactly two shapes and click **Swap**. If they share a top, middle or bottom (or a left edge, centre or right edge when stacked), that alignment is kept. Otherwise their centres trade places. Sizes and layering stay the same.

### 4. Straighten Lines
Choose **Selected**, **This Slide** or **All Slides**. Lines tilted 10° or less are snapped flat or upright through their midpoint. Steeper lines are counted as skipped. Lines inside groups are included on current Microsoft 365.

### 5. Reset Padding & Auto-Fit
Set the padding value. It defaults to 0 pt and is remembered. Then choose **Selected**, **This Slide** or **All Slides**.
Text in each box moves outward by the old margin, and the boxes themselves stay where they are. Text that PowerPoint had quietly shrunk goes back to full size. If it now spills over, that's intended: it shows there's too much text.

**Order matters with Tool 1:** Apply Text Style also copies margins, so whichever of the two you run last decides the margins.

### Undo
Use **Cmd+Z / Ctrl+Z** as usual. If an action ever won't undo fully, close the file without saving. Test Pop on a copy of an important deck first.

---

## Good to know (limits)
- **Line spacing, bullets and underline** aren't part of Apply Text Style. Use Format Painter for those.
- **Elbow and curved connectors** look like lines to add-ins. Pop only touches those already within 10° of straight, so most are left alone.
- **Rotated shapes** are positioned by their unrotated box, the same way PowerPoint's own Size & Position fields work.
- **Older PowerPoint versions** show a yellow notice in the pane. Apply to All Slides then matches by name only, and shapes inside groups are skipped. Update Microsoft 365 (**Help → Check for Updates**) to get everything.
- All measurements are in points: 72 pt = 1 inch = 2.54 cm.

---

## Optional: run locally while editing the code (Mac)
Needs Node.js (nodejs.org).
```bash
cd pop
npx office-addin-dev-certs install          # one-time: trusted localhost certificate
npx http-server -S -p 3000 \
  -C ~/.office-addin-dev-certs/localhost.crt \
  -K ~/.office-addin-dev-certs/localhost.key
```
Keep the manifest pointing at `https://localhost:3000` and load it as in Step 3. In this mode Pop only works while that command is running.
