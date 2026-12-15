# Kapadia Law letterhead for Word

Word add-in for the Law Offices of Tejas S. Kapadia, PC. A **Kapadia Law** group on the Home tab has **Insert Letterhead** and **Remove Letterhead**.

Insert Letterhead puts the firm’s current letterhead on page 1 only. On Word for Windows and Word for Mac it turns on Different First Page and writes the first-page header. On Word on the web, where that switch cannot be turned on, it inserts the same letterhead at the top of the letter. The letter text is left as it was. Clicking Insert again replaces the letterhead instead of adding a second copy. Remove Letterhead clears it from the header and from the top of the letter.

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

## Where to host it

Word on the web loads `commands.html`, `taskpane.html`, and the icons inside a frame. The parent page is an Office host such as `https://word.office.com` or `https://*.officeapps.live.com`. The add-in pages have to be served with no `X-Frame-Options` header, and if a `Content-Security-Policy` is sent, its `frame-ancestors` must include those Office sites. A page cannot relax that with a meta tag. The files also have to load with no sign-in.

Grok Build cannot be that host. Its publish path serves every page with headers that forbid framing, and a `vercel.json` `Content-Security-Policy` or `X-Frame-Options` does not change those headers. This repository has no published app yet, so there is no live response to inspect. Nothing was deployed to another host.

Host the `public` folder on **Azure Static Web Apps**. That product can set the response headers, it stays in the firm’s Azure tenant, and the free plan is enough for these files. `public/staticwebapp.config.json` is already the header file Azure reads. It sets only `frame-ancestors` (so it does not block `office.js`) and does not set `X-Frame-Options`:

```json
{
  "globalHeaders": {
    "Content-Security-Policy": "frame-ancestors https://*.office.com https://*.office365.com https://*.officeapps.live.com https://*.sharepoint.com https://*.microsoft365.com https://*.microsoft.com https://*.live.com"
  }
}
```

1. In the firm’s Azure subscription, create a Static Web App and deploy the `public` folder as the app location. No build command is required.
2. Confirm the headers: `curl -I https://<app>.azurestaticapps.net/commands.html`. The response should include `content-security-policy` with `frame-ancestors`, and it should not include `x-frame-options`.
3. Rebuild the manifest with that origin, then deploy `public` again:

```bash
ADDIN_ORIGIN=https://<app>.azurestaticapps.net npm run build
```

**GitHub Pages** is the simpler alternative. On December 15, 2026, `https://pages.github.com` and `https://officedev.github.io/Office-Add-in-samples/` answered with neither `X-Frame-Options` nor `Content-Security-Policy`, so Office can frame them. Publish the `public` folder, run the same `curl -I` check, and rebuild the manifest with the `https://<user>.github.io/<repo>` origin. GitHub Pages cannot set `frame-ancestors`. If GitHub later sends a framing block, move the files to Azure.

The manifest in this repo still names `https://localhost:8080`. That file is not ready to upload. There is no live frameable origin yet.

## Deploy it for the firm

Tejas, as global admin, deploys the manifest once for the tenant after the files are on Azure or GitHub Pages.

Manifest address: `https://<the-frameable-host>/manifest.xml`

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
- If the ordinary header (the one used on later pages) already contains this same letterhead, that copy is removed once Different First Page is on. A running header that does not include the street address is left alone.
- When Different First Page cannot be turned on and is not already on, inserts the same package at the **start** of the letter (`body.insertOoxml` / `body.insertFileFromBase64` with `InsertLocation.start`) and wraps that inserted range in a hidden content control tagged `KapadiaLaw.Letterhead`. A second click replaces that block. The paragraphs that were already in the letter stay after it. Any copy of this letterhead in a header is removed so page 2 does not pick it up.

Word on the web still has no page-setup API. `differentFirstPageHeaderFooter` is `WordApiDesktop` 1.3 in the current Word JavaScript preview docs. Microsoft’s reply on Office.js issue 3450 is that no API enables Different First Page, and `setSelectedDataAsync` drops `w:titlePg` while parsing OOXML. A November 7, 2026 note on the Microsoft 365 Developer Community says `body.getOoxml()` on Word on the web returns a default final `sectPr`, not the document’s real section properties. Writing that package back would risk the letter’s margins, headers, and content controls, so the add-in does not round-trip the body. The visible result on the web is the letterhead at the top of page 1, in the body rather than in the header band. It sits below the document’s existing top margin, because margins are part of the same desktop-only page setup.

## Limits

- **Word for Windows and Word for Mac.** These clients put the letterhead in the first-page header. Calibri, Times New Roman, and Wingdings ship with Microsoft 365. This environment has no desktop Word, so the ribbon was not clicked there. There is no Microsoft 365 sign-in on this machine, so the add-in was not sideloaded into Word on the web either.
- **Word on the web.** Insert and Remove use WordApi 1.1 (`insertFileFromBase64`, `insertOoxml`, content controls, and `getFileAsync`), which Word on the web supports. The letterhead is in the body when Different First Page is off, and in the first-page header when a document already has that setting (the firm’s December template does). Page 2 stays clear in both cases. The body placement is lower on the page than the header placement.
- **Word on iPad.** The manifest allows it because the add-in only requires WordApi 1.1. Page setup there follows the web behavior.
- **First-page header.** When the header path runs, Insert replaces the whole first-page header. Later-page headers are left alone unless they contain this letterhead.
- **Framing.** Word for Windows and Word for Mac load the command page as the top page. Word on the web frames it. Grok Build forbids that framing. Azure Static Web Apps is the host that can allow it. GitHub Pages currently allows it because it sends no framing header.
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
