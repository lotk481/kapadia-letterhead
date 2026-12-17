# Kapadia Law letterhead for Word

Word add-in for the Law Offices of Tejas S. Kapadia, PC. A **Kapadia Law** group on the Home tab has **Insert Letterhead** and **Remove Letterhead**.

Insert Letterhead puts the firm’s current letterhead on page 1. On Word for Windows and Word for Mac it turns on Different First Page and writes the first-page header. Pages 2 and later then get the template’s continuation header: the firm name, “Page N”, and a navy line. On Word on the web, when that switch cannot be turned on and the letter cannot be rewritten, it inserts the same letterhead at the top of the letter and does not add the continuation header, because it would show on page 1. The letter text is left as it was. Clicking Insert again replaces the letterhead instead of adding a second copy. Remove Letterhead clears the first-page letterhead, the continuation header, and a letterhead block at the top of the letter. A running header that is not the firm’s is left alone.

The add-in is a set of static pages. Word loads them over HTTPS. There is no sign-in and no password. The pages hold the public letterhead only: the logo, the firm name, the Waldwick address, the phone and fax numbers, and the two public email addresses. A document is never uploaded.

## Which letterhead

Two files were compared.

| | Blank letterhead | Letter template used by the add-in |
| --- | --- | --- |
| File | Kapadia Letterhead Blank | Revocable Trust Analysis Letter Template, SP v6.0 |
| Dates | Created September 3, 2019. Last saved October 31, 2026. | Document properties last modified December 1, 2026 by Tejas Kapadia. Package files stamped December 7, 2026. |
| Logo | None | Navy scales, `#1F2A44` |
| Name | One centered line, Times New Roman, black | “LAW OFFICES OF” in Calibri 8.5 pt, “TEJAS S. KAPADIA PC” in Times New Roman Bold 19 pt, navy |
| Contact | Centered. “(tel)” and “(fax)”. Emails as plain text with a hyphen between them | Right column. Bold **T** and **F**. Emails are mailto links, colored `#404040`, with no underline |
| Rule | Light gray line in the footer, above a page number | Navy 0.75 pt line above the attorney names. The first-page footer is empty |
| Attorney lines | Times New Roman, with extra caret characters beside the asterisks | Calibri 9 pt. The carets are gone. The Wingdings separator is the same character as before (`F074`), before the tab on Tejas’s line and after the tab on Michelle’s line |
| Later pages | The same header on every page | Continuation header from `word/header1.xml`: “LAW OFFICES OF TEJAS S. KAPADIA PC” on the left, “Page N” on the right, navy line. The right tab is the printable width minus 0.25 inch |
| Page setup | 1 inch margins. Header and footer 0.5 inch from the edge. Different First Page is off | Different First Page is on. Header is 0.36 inch from the top edge (518 twips). Side margins are about 0.88 inch |

The add-in uses the template’s first-page header, `word/header2.xml`, and the logo `word/media/kapadia_lh_logo1.png`. The letter body of that template was not copied.

![December template header above the add-in reproduction](docs/header-comparison.png)

![Older blank letterhead](docs/blank-letterhead.png)

![Sample letter, page 1](docs/letterhead-page1.png)

![Sample letter, page 2](docs/letterhead-page2.png)

The home page and the task pane, served locally:

![Add-in home page](docs/add-in-site.png)

![Task pane](docs/taskpane.png)

The pictures were rendered with LibreOffice from the original template and from a two-page letter whose first-page header is the template’s header file, byte for byte, including the logo. Page 2 of that letter shows the continuation header, not the street address. On a document with 1 inch side margins, the address still reads in full; the letterhead is slightly wider than the text block and sits about a tenth of an inch into the side margin. The page number ends a quarter inch before the right margin.

## Where it is hosted

Word on the web loads `commands.html`, `taskpane.html`, and the icons inside a frame. The parent page is an Office host such as `https://word.office.com` or `https://*.officeapps.live.com`. The add-in pages have to be served with no `X-Frame-Options` header, and with no `frame-ancestors` value that leaves Office out. A page cannot relax that with a meta tag. The files also have to load with no sign-in.

Grok Build cannot be that host. Its publish path serves every page with headers that forbid framing. This add-in is not published there.

The host is **GitHub Pages**: [https://lotk481.github.io/kapadia-letterhead/](https://lotk481.github.io/kapadia-letterhead/). The repository is [lotk481/kapadia-letterhead](https://github.com/lotk481/kapadia-letterhead). A push to `main` runs `.github/workflows/pages.yml`, which builds with `ADDIN_ORIGIN=https://lotk481.github.io/kapadia-letterhead` and publishes the `dist` folder. GitHub Pages sends no `X-Frame-Options` header. Manifest version **1.1.1.0** points every add-in URL at that origin. The same file is `manifest.xml` at the repository root and `public/manifest.xml`.

`public/staticwebapp.config.json` remains for an Azure Static Web Apps move if GitHub later sends a framing block. It sets only `frame-ancestors` and does not set `X-Frame-Options`.

## Deploy it for the firm

Tejas, as global admin, deploys the manifest once for the tenant. The Pages site is already live after the Actions deploy finishes.

Manifest address: `https://lotk481.github.io/kapadia-letterhead/manifest.xml`

The file to upload is also `manifest.xml` at the root of [lotk481/kapadia-letterhead](https://github.com/lotk481/kapadia-letterhead/blob/main/manifest.xml).

1. Sign in to the [Microsoft 365 admin center](https://admin.microsoft.com) as a global admin.
2. Open **Settings**, then **Integrated apps**. If Settings is hidden, choose **Show all** first.
3. Choose **Upload custom apps**.
4. Set the app type to **Office Add-in**.
5. Choose **Provide link to manifest file** and paste the manifest address above. Or choose **Upload manifest file** and use the downloaded `manifest.xml`.
6. Choose **Validate**, then **Next**.
7. Assign it to the whole organization, or only to the people who send letters.
8. Review the permission. The add-in can read and write the open document so it can change the header or place the letterhead at the top of the letter. It does not send the document anywhere.
9. Finish the deployment.
10. Restart Word. On the **Home** tab, in **Kapadia Law**, choose **Insert Letterhead**. Microsoft’s admin docs say the group can take up to 24 hours to appear, and sometimes longer.

If **Upload custom apps** is not on that page, use **Settings → Integrated apps → Add-ins → Deploy Add-in**, choose to upload a custom add-in, and use the same manifest. That older page accepts this add-in-only XML manifest.

To update the letterhead later, replace `src/letterhead/source/header2.xml` and `logo.png`, run the build, and publish the site again. If the manifest URL did not change, Word picks up the new pages after the add-in version in the manifest is increased and, if the manifest was uploaded as a file, after that file is uploaded again.

## What the button does

- Turns on **Different First Page** for the first section, on Word for Windows and Word for Mac (`WordApiDesktop` 1.3, `section.pageSetup.differentFirstPageHeaderFooter`).
- Sets the header distance to 0.36 inch when that same API accepts it, matching the template. Left, right, top, and bottom margins are left alone, so existing line breaks stay put.
- When Different First Page is on, replaces the first-page header with the letterhead. The package is Flat OPC passed to `insertOoxml`. If that call fails, the same package is inserted with `insertFileFromBase64`. A letterhead block previously placed at the top of the letter is removed, so the letterhead is not shown twice.
- When Different First Page is on, the primary header gets the continuation header if it is empty, already that header, or still the page-1 letterhead. The right tab is page width minus both side margins minus 360 twips (9000 at 1 inch margins, 9346 at the template’s 1267). A header with other text is not changed. The paragraph clears the Header style’s center tab at 4680 so “Page N” does not land in the middle.
- When Different First Page cannot be turned on, Word on the web reads the open document and, for a letter with no comments, footnotes, endnotes, tracked changes, or content controls, adds the template’s first-page header (`w:titlePg`, header distance 518 twips) and the continuation header, then puts that copy back with `Document.insertFileFromBase64(..., "Replace")`. Styles and paragraph spacing are imported with the file. The same step sets the header distance to 0.36 inch when Different First Page is already on at some other distance. Microsoft’s API does not preserve document settings, and it has no option for comments, notes, or revisions. Letters that have those, or content controls, or Track Changes turned on, are not replaced. They get the letterhead at the **start** of the letter instead (`InsertLocation.start`, content control `KapadiaLaw.Letterhead`). A second click replaces that block. The continuation header is not added on that path, because Different First Page is off and it would show on page 1.
- Remove Letterhead clears a primary header that is the continuation header. A custom primary header stays.

Word on the web still has no page-setup API. `differentFirstPageHeaderFooter` is `WordApiDesktop` 1.3. The manifest is still version 1.1.1.0. The pages load `kapadia.js?v=1.1.8`.

## Limits

- **Word for Windows and Word for Mac.** These clients put the letterhead in the first-page header. Calibri, Times New Roman, and Wingdings ship with Microsoft 365. This environment has no desktop Word, so the ribbon was not clicked there. There is no Microsoft 365 sign-in on this machine, so the add-in was not sideloaded into Word on the web either.
- **Word on the web.** A letter with no comments, notes, tracked changes, or content controls gets a real first-page header at 0.36 inch, through `Document.insertFileFromBase64` (WordApi 1.5), and the continuation header on pages 2 and later. Document settings are not kept, because that API does not preserve them. Any other letter keeps the letterhead at the top of the body and does not get the continuation header. This was not clicked in Word on the web; there is no tenant sign-in on this machine.
- **Word on iPad.** The manifest allows it because the add-in only requires WordApi 1.1. Page setup there follows the web behavior.
- **Headers.** When the header path runs, Insert replaces the whole first-page header. The primary header is replaced only when it is empty or already a Kapadia header. Remove clears both. A custom primary header is left alone.
- **Framing.** Word for Windows and Word for Mac load the command page as the top page. Word on the web frames it. Grok Build forbids that framing. GitHub Pages allows it because it sends no framing header.
- **Wingdings.** The separator is the template’s Wingdings character `F074`, in the same place as the template. A PC without that font will substitute another symbol.

## Development

```bash
npm install
ADDIN_ORIGIN=https://your-host npm run build
npm test
npx office-addin-manifest validate public/manifest.xml
```

`npm test` rebuilds, then runs the package checks and the insert/remove checks. The package checks compare the generated header with the December template: the same text, colors, rule, table widths, logo bytes, and mailto links, and none of the letter-template body. The Word checks use a fake host. On the desktop path it throws if the letter body is touched. On the web path it records an insert at the start, checks the letter paragraphs are unchanged, and checks a second insert leaves one letterhead block. They also cover Different First Page, the header-distance fallback, the docx fallback when Flat OPC is rejected, and Remove.

The manifest validates with `office-addin-manifest`. It targets Word on Windows, Mac, and the web.

Source of the letterhead: `src/letterhead/source/`. The built pages are in `public/`. `public/commands.html` is the function file behind the ribbon buttons. `public/taskpane.html` is the small pane with the same two actions.

### Word on the web header check (12/16/2026, 1.1.3 → 1.1.4)

The 1.1.3 web check saved w:header="720", a centered table, the original 9346 tab flush with the 1 inch margin (so "Bar" wrapped), spacing that fell back to Normal, and the Michelle line merged into the Header style (center tab at 4680). Word on the web accepted differentFirstPageHeaderFooter, so document replace never ran. 1.1.4 reads the header distance back and uses document replace to write w:header="518" unless it reads back as 0.36 in. The logo table stays in the header flow and is indented to 0.88 inch; a page anchor is not used. Header spacing is carried in a "Kapadia Letterhead" style, and the header ends with a one-point sentinel so the Michelle line keeps its right tab. Letters with comments, notes, tracked changes, or content controls are still never replaced.

### Continuation header (1.1.5)

Pages 2 and later use `src/letterhead/source/header1.xml`: Calibri 8 pt, the firm name in `#1F2A44` with character spacing 20, “Page ” plus a PAGE field in `#404040`, and a single navy bottom border (`w:sz="6"`, `w:space="3"`, spacing after 440). The right tab is computed from the section (`pageWidth - left - right - 360`) and also clears the Header style’s center stop at 4680. The manifest stays 1.1.1.0. `commands.html` and `taskpane.html` load `kapadia.js?v=1.1.7`. Word on the web omits the PAGE field result from header text, so Remove treats “Page” with no digit as this continuation header. `header.clear()` leaves that paragraph’s bottom border, so Remove replaces the header with an empty paragraph whose bottom border is `none`.

Word on the web starts a blank document with an empty three-column header table. That table has no text, fields, or pictures, so 1.1.6 treats it as an empty header and replaces it. A table that contains text, a field, or a drawing is left alone.

