
import requests
from bs4 import BeautifulSoup

URL = "https://freesearchigrservice.maharashtra.gov.in/"

def main():
    print("Connecting to Maharashtra IGR...")

    session = requests.Session()

    headers = {
        "User-Agent": "Mozilla/5.0"
    }

    try:
        response = session.get(URL, headers=headers, timeout=30)
        response.raise_for_status()

        soup = BeautifulSoup(response.text, "html.parser")

        print("\n========== FORM DETAILS ==========")

        for form in soup.find_all("form"):
            print("Action:", form.get("action"))
            print("Method:", form.get("method"))

        print("\n========== INPUT FIELDS ==========")

        for field in soup.find_all("input"):
            print({
                "name": field.get("name"),
                "id": field.get("id"),
                "type": field.get("type")
            })

        print("\n========== DROPDOWN FIELDS ==========")

        for dropdown in soup.find_all("select"):
            print("\nName:", dropdown.get("name"))
            print("ID:", dropdown.get("id"))

            for option in dropdown.find_all("option"):
                print(
                    "Text:", option.get_text(strip=True),
                    "| Value:", option.get("value")
                )

        print("\nInspection completed successfully.")

    except requests.RequestException as error:
        print("Error:", error)


if __name__ == "__main__":
    main()
