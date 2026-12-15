# Kapadia Law letterhead for Word

Word add-in for the Law Offices of Tejas S. Kapadia, PC. A **Kapadia Law** group on the Home tab has **Insert Letterhead** and **Remove Letterhead**.

Insert Letterhead puts the firm’s current letterhead in the first-page header and turns on Different First Page, so later pages stay clear. The letter text is left as it was. Clicking Insert again replaces the letterhead instead of adding a second copy. Remove Letterhead clears a header only when that header contains this letterhead.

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
| Later pages | The same header on every page | The template also has a small running header (firm name, page number, navy line). The add-in does not copy that running header, so later pages stay clear |
| Page setup | 1 inch margins. Header and footer 0.5 inch from the edge. Different First Page is off | Different First Page is on. Header is 0.36 inch from the top edge (518 twips). Side margins are about 0.88 inch |

The add-in uses the template’s first-page header, `word/header2.xml`, and the logo `word/media/kapadia_lh_logo1.png`. The letter body of that template was not copied.

![December template header above the add-in reproduction](docs/header-comparison.png)

![Older blank letterhead](docs/blank-letterhead.png)

![Sample letter, page 1](docs/letterhead-page1.png)

![Sample letter, page 2](docs/letterhead-page2.png)

The home page and the task pane, served locally:

![Add-in home page](docs/add-in-site.png)

![Task pane](docs/taskpane.png)

The pictures were rendered with LibreOffice from the original template and from a two-page letter whose first-page header is the template’s header file, byte for byte, including the logo. Page 2 of that letter has no letterhead. On a document with 1 inch side margins, the address still reads in full; the letterhead is slightly wider than the text block and sits about a tenth of an inch into the side margin.

## Deploy it for the firm

Tejas, as global admin, deploys it once for the tenant. Word must be able to open the pages without a Grok sign-in, so when the hosting card asks who can open the site, choose **public**.

Manifest address: `https://ORIGIN/manifest.xml`

The same file is `public/manifest.xml` in this repo, and the site home page has a download link. Rebuild with the published origin before you upload, if the manifest in the repo still says `localhost`:

```bash
ADDIN_ORIGIN=https://ORIGIN npm run build
```

1. Sign in to the [Microsoft 365 admin center](https://admin.microsoft.com) as a global admin.
2. Open **Settings**, then **Integrated apps**. If Settings is hidden, choose **Show all** first.
3. Choose **Upload custom apps**.
4. Set the app type to **Office Add-in**.
5. Choose **Provide link to manifest file** and paste the manifest address above. Or choose **Upload manifest file** and use the downloaded `manifest.xml`.
6. Choose **Validate**, then **Next**.
7. Assign it to the whole organization, or only to the people who send letters.
8. Review the permission. The add-in can read and write the open document so it can change the header. It does not send the document anywhere.
9. Finish the deployment.
10. Restart Word. On the **Home** tab, in **Kapadia Law**, choose **Insert Letterhead**. Microsoft’s admin docs say the group can take up to 24 hours to appear, and sometimes longer.

If **Upload custom apps** is not on that page, use **Settings → Integrated apps → Add-ins → Deploy Add-in**, choose to upload a custom add-in, and use the same manifest. That older page accepts this add-in-only XML manifest.

To update the letterhead later, replace `src/letterhead/source/header2.xml` and `logo.png`, run the build, and publish the site again. If the manifest URL did not change, Word picks up the new pages after the add-in version in the manifest is increased and, if the manifest was uploaded as a file, after that file is uploaded again.

## What the button does

- Turns on **Different First Page** for the first section, on Word for Windows and Word for Mac (`WordApiDesktop` 1.3, `section.pageSetup.differentFirstPageHeaderFooter`).
- Sets the header distance to 0.36 inch when that same API accepts it, matching the template. Left, right, top, and bottom margins are left alone, so existing line breaks stay put.
- Replaces the first-page header with the letterhead. The package is Flat OPC passed to `insertOoxml`. If that call fails, the same package is inserted with `insertFileFromBase64`.
- If the ordinary header (the one used on later pages) already contains this same letterhead, that copy is removed once Different First Page is on.
- Does not write the letter body, and does not clear a different running header. The template’s page-2 header has the firm name and a page number, and it does not include the street address, so Remove and Insert leave it in place.

Word on the web does not yet offer section page setup to add-ins. Microsoft’s requirement-set docs, updated December 1, 2026, list `differentFirstPageHeaderFooter` under `WordApiDesktop` 1.3, and a November 2026 discussion on the Microsoft 365 developer community confirms the web app still has no supported call for it. On the web the add-in still writes the first-page header. It then reads the document package locally, in Word, only to see whether Different First Page is already on. If it is, later pages stay clear. If it is not, Word shows a short note: turn on Different First Page in the header tools, or open the document in Word for Windows or Mac and click Insert Letterhead. The letter text is not rewritten to flip that switch. Rewriting the document package can disturb content controls.

## Limits

- **Word for Windows and Word for Mac.** These are the clients that can turn on Different First Page. Calibri, Times New Roman, and Wingdings ship with Microsoft 365, so the type matches the template. This environment has no desktop Word, so the ribbon was not clicked there.
- **Word on the web.** The letterhead is stored in the first-page header. The Different First Page switch cannot be turned on by the add-in. Images in a header are inserted through Word’s own package import; that path is the one the tests exercise, and Word on the web has historically been the stricter client.
- **Word on iPad.** The manifest allows it because the add-in only requires WordApi 1.1. Page setup there follows the web behavior.
- **First-page header.** Insert replaces the whole first-page header. Anything already in that header is replaced. Later-page headers are left alone unless they contain this letterhead.
- **Hosting and Word on the web.** The site is published so Word can load it. Word for Windows and Word for Mac load the command page as the top page in their own browser. Word on the web loads add-in pages inside a frame. If the host refuses to be framed, Word on the web cannot display the ribbon command even though the manifest is valid. That is a hosting limit, not a bug in the letterhead.
- **Wingdings.** The separator is the template’s Wingdings character `F074`, in the same place as the template. A PC without that font will substitute another symbol.

## Development

```bash
npm install
ADDIN_ORIGIN=https://your-host npm run build
npm test
npx office-addin-manifest validate public/manifest.xml
```

`npm test` rebuilds, then runs the package checks and the insert/remove checks. The package checks compare the generated header with the December template: the same text, colors, rule, table widths, logo bytes, and mailto links, and none of the letter-template body. The Word checks use a fake host that throws if the letter body is touched. They cover Different First Page, the header-distance fallback, replacement instead of a second copy, the docx fallback when Flat OPC is rejected, and Remove.

The manifest validates with `office-addin-manifest`. It targets Word on Windows, Mac, and the web.

Source of the letterhead: `src/letterhead/source/`. The built pages are in `public/`. `public/commands.html` is the function file behind the ribbon buttons. `public/taskpane.html` is the small pane with the same two actions.
