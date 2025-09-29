import os
import requests

# Get your eBird API key from environment variables
API_KEY = os.environ.get("EBIRD_API_KEY")

# The state/province code you want to search.
# This example uses Colorado.
STATE_CODE = "US-CO"

# The eBird API endpoint for subnational2 regions (counties)
url = f"https://api.ebird.org/v2/ref/region/list/subnational2/{STATE_CODE}"

headers = {
    "X-eBirdApiToken": API_KEY
}

try:
    response = requests.get(url, headers=headers)
    response.raise_for_status()

    counties = response.json()

    if counties:
        print(f"Counties for {STATE_CODE}:")
        for county in counties:
            print(f"{county['name']}: {county['code']}")
    else:
        print(f"No counties found for {STATE_CODE}")

except requests.exceptions.RequestException as e:
    print(f"An error occurred: {e}")
