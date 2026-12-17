# Google Indexing API Publisher

[![Install with Pinokio](https://badges.pinokio.co/install.svg)](https://pinokio.co/resolve?url=https://github.com/haseemajaz/Google-Indexing-API-Publisher)

A small Python desktop tool that submits a list of URLs to Google's Indexing API and reports the result for each URL. You pick a service account JSON key and an Excel file, and the tool does the rest from a simple window. No command line flags to memorise, and no URLs to paste one by one.

## Who this is for

- SEO professionals who need to notify Google about new or updated pages in batches.
- WordPress and WooCommerce site owners who publish or update product and content pages and want a simple local tool for submissions.
- Developers who want a short, readable example of calling the Indexing API with a service account.

## What it does

- Reads URLs from an `.xlsx` file. Put the title `URL` in cell A1, then one URL per row below it in column A.
- Authenticates with your Google service account JSON key file, which you select in the window.
- Sends a `URL_UPDATED` notification to the Indexing API for each URL.
- Shows per URL success or error feedback in the window, so you can see exactly which submissions worked and which failed, and why.
- Runs as a tkinter desktop app, so it works on Windows, macOS, and Linux with Python installed.

## Before you start: honest limits

Please read this before using the tool. It will save you disappointment later.

- Google's Indexing API is officially intended for pages with job posting structured data or livestream broadcast structured data. Using it for other page types is outside Google's stated use case, and Google may ignore those notifications.
- Submitting a URL does not guarantee indexing, ranking, or any change in search results. Google decides what to crawl and index.
- The API has quotas and rate limits. Large batches can hit those limits, and submissions beyond quota will fail until the quota resets.
- The service account must be added as an owner of the property in Google Search Console, or submissions for that property will be rejected.
- Never commit your service account JSON key to GitHub or share it with anyone. Anyone with that key can act as your service account. Keep it on your own machine, and add it to your `.gitignore` if you work in a repository.

## Quick start

1. Clone or download this repository.
2. Install the dependencies:

   ```bash
   pip install oauth2client httplib2 pandas openpyxl
   ```

3. Create a Google Cloud service account, enable the Indexing API for its project, and download its JSON key. Google's setup guide is here: [Indexing API documentation](https://developers.google.com/search/apis/indexing-api/v3/using-api).
4. In Google Search Console, add the service account email address as an owner of your property.
5. Create `urls.xlsx` with the title `URL` in cell A1 and one URL per row below it in column A.
6. Run the tool:

   ```bash
   python "bulk indexing.py"
   ```

7. In the window, select your service account JSON key and your `urls.xlsx` file, then start the submission and watch the per URL results.

## FAQ

**I submitted my URLs. Why are they not indexed yet?**

A successful submission only means Google received the notification. It is not a promise to crawl or index the page, and the API is officially meant for job posting and livestream pages. Check the page in Search Console, make sure it is crawlable and indexable, and give Google time.

**Can I use this with WordPress or WooCommerce?**

Yes. The tool works with URLs from any site, including WordPress posts and WooCommerce product pages. Export or copy the URLs into `urls.xlsx`, one per row under the `URL` title in A1, and submit them the same way.

**Where does my service account key go?**

Nowhere. The key stays on your local machine and is only used to authenticate requests to Google from your computer. Do not upload it to this repository, any other repository, or any website.

**Why did some URLs fail while others succeeded?**

Common causes are quota limits, a service account that is not an owner of that property in Search Console, or a malformed URL. The window shows the error for each failed URL so you can fix the cause and resubmit only those.

## Contributing

Contributions are welcome. Bug reports, clearer error messages, documentation fixes, and small usability improvements are all appreciated. Please open an issue first for larger changes so we can agree on the approach, and never include a real service account key in an issue, pull request, or test file.

## License

This project is licensed under the MIT License. See the [LICENSE](LICENSE) file for details.

## About the author

Built by Muhammad Haseem Ajaz, Technical SEO Expert and CTO at Tetra Pakistan. More about my work: [haseemajaz.com](https://haseemajaz.com)
