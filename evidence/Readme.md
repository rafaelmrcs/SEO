# Public SEO checks · 31 December 2026

The workbook contains drafts. No private data or deployment records were available. For client reporting, distinguish crawl observations from search indexing and from measured traffic.

## Reproduce the checks

- NZIL source [sitemap](https://www.nzil.co.nz/sitemap.xml) is saved as sitemap.xml. File IDs 0–87 correspond to the first 88 entries of urls.txt in order. status.txt records final HTTP codes and destinations after following redirects. audit.csv contains extracted HTML fields. For Shopify titles the workbook omits SVG payment titles after the first HTML title.
- The migration sheet counts other sitemap pages linking via an exact relative path or absolute URL in extracted anchors. This includes menus and excludes JavaScript navigation, fragments and query variants. Three consultation workflow routes had no matching incoming links. Test the journey through the actual form before assuming they need public navigation. The proposed GHL paths preserve the current paths. No change of preferred host or redirect has been authorised.
- Geminos files 88–90 and 94 plus geminos.store.html cover the review. Check the [NIAAA source](https://www.niaaa.nih.gov/publications/brochures-and-fact-sheets/hangovers) against the hydration article. Obtain the completed product study before making efficacy claims.
- Fetched Co files 91–93, fetchedco.com.au.html, all.html and fetched-co-box-subscription.html cover shopping. one-off-box.html is the final HTML after one redirect. Blank image alternatives can be intentional. Review images in context.
- Dropship AU dns.json stores the NS lookup for the supplied hostname. au-home.html, au-store.html and au-blog.html are public HTML from the unconfirmed www.dropship.net.au candidate. An embedded container ID does not establish event delivery.
- StoryWorld and Darryl direct command-line requests returned 403. The public web reader could open the pages. The two domain-named HTML files are access responses only. Check actual Googlebot access via URL Inspection. Links reviewed include [SEO](https://storyworldcommerce.com/seo), [portfolio](https://storyworldcommerce.com/our-worlds), [qualification](https://storyworldcommerce.com/qualification), [coaching](https://darrylmontgomery.com/coaching), [contact](https://darrylmontgomery.com/contact) and [appointment](https://darrylmontgomery.com/appointment). No submissions were made.

## Reporting

Use Search Console Web exports by page and query, with country and device splits for changed pages. Compare like periods with consistent filters. For Fetched Co prioritise high-impression pages with weaker CTR than comparable queries at similar positions. The two products selected are provisional. In GA4 filter session default channel group to Organic Search, then compare sessions, engaged sessions, engagement rate and key events by landing page, hostname and device.

For each monthly site update record shipped URLs and dates, change in clicks and impressions, CTR and position, organic sessions and key events, tracking gaps, unresolved checks and owner. Record unavailable metrics as unknown. Use the Measure sheet for page changes and duplicate a formula row for additional URLs. The workbook builder overwrites its output, so preserve edited workbooks separately.
