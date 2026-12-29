import os
import re

import pandas as pd
import requests


class CMA:
    def __init__(self, output_file="company_details.xlsx"):
        self.count = 0
        self.output_file = output_file
        self.cookies = {
            "WSS_FullScreenMode": "false",
        }
        self.headers = {
            "authority": "cma.org.sa",
            "accept": "application/json, text/javascript, */*; q=0.01",
            "accept-language": "en-US,en;q=0.9",
            "content-type": "application/json",
            "referer": "https://cma.org.sa/en/Market/AuthorisedPersons/Pages/default.aspx",
            "sec-ch-ua": '"Google Chrome";v="119", "Chromium";v="119", "Not?A_Brand";v="24"',
            "sec-ch-ua-mobile": "?0",
            "sec-ch-ua-platform": '"Windows"',
            "sec-fetch-dest": "empty",
            "sec-fetch-mode": "cors",
            "sec-fetch-site": "same-origin",
            "user-agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/119.0.0.0 Safari/537.36"
            ),
            "x-requested-with": "XMLHttpRequest",
        }

    def target(self, url):
        if not os.path.exists(self.output_file):
            df = pd.DataFrame(
                columns=["Title", "Email", "Licenses", "Website", "LastUpdate", "ID"]
            )
        else:
            df = pd.read_excel(self.output_file)

        print("\n---------------------------------------------")
        print("Currently Scraping URL:", url)
        print("---------------------------------------------\n")

        response = requests.get(
            url=url,
            cookies=self.cookies,
            headers=self.headers,
            timeout=30,
        )
        response.raise_for_status()
        data = response.json().get("data", [])

        rows = []
        for entry in data:
            title = entry.get("Title", "")
            email = entry.get("Email", "")
            licenses_raw = entry.get("Licenses", "")
            website_raw = entry.get("URL", "")
            last_update = entry.get("LastUpdate", "")
            identifier = entry.get("ID", "")

            licenses_cleaned = re.sub(r"#\d+;", ",", licenses_raw)
            licenses_cleaned = re.sub(r"#|;", "", licenses_cleaned)
            licenses_cleaned = list(
                set(item.strip() for item in licenses_cleaned.split(",") if item.strip())
            )

            try:
                website_cleaned = re.sub(r",[^\$]+", "", website_raw)
            except TypeError:
                website_cleaned = website_raw

            print("Licenses:", licenses_cleaned)

            rows.append(
                {
                    "Title": title,
                    "Email": email,
                    "Licenses": licenses_cleaned,
                    "Website": website_cleaned,
                    "LastUpdate": last_update,
                    "ID": identifier,
                }
            )

            self.count += 1
            print("Total rows processed:", self.count)

        new_data = pd.DataFrame(rows)
        df = pd.concat([df, new_data], ignore_index=True)
        df.to_excel(self.output_file, index=False)
        print(f"Appended {len(rows)} rows to {self.output_file}")


if __name__ == "__main__":
    scraper = CMA()
    for page_index in range(1, 19):
        url = (
            "https://cma.org.sa/en/Market/AuthorisedPersons/_layouts/15/"
            "CMAInternet/CMAInternetHandler.ashx"
            f"?op=getAuthorisedPersons&listUrl=Organizations&license=&name="
            f"&pageIndex={page_index}&df=yyyy/MM/dd"
        )
        scraper.target(url)
