import os
import requests
import json
import time
import argparse
import sys
from openpyxl import Workbook

# Get your eBird API key from environment variables
API_KEY = os.environ.get("EBIRD_API_KEY")
if not API_KEY:
    print("Error: EBIRD_API_KEY environment variable not set.")
    sys.exit(1)

# Base URL for the eBird API
BASE_URL = "https://api.ebird.org/v2"

# Headers for all API requests
HEADERS = {
    "X-eBirdApiToken": API_KEY
}

def get_counties_for_state(state_code):
    """Fetches a list of counties for a given state."""
    url = f"{BASE_URL}/ref/region/list/subnational2/{state_code}"
    try:
        response = requests.get(url, headers=HEADERS, timeout=15)
        response.raise_for_status()
        return response.json()
    except requests.exceptions.RequestException as e:
        print(f"Error fetching counties for {state_code}: {e}")
        return None

def find_county_code(county_name, state_code):
    """Finds the county code for a given county name and state."""
    counties = get_counties_for_state(state_code)
    if not counties:
        return None
    
    # Try exact match first
    for county in counties:
        if county['name'].lower() == county_name.lower():
            return county['code']
    
    # Try partial match
    for county in counties:
        if county_name.lower() in county['name'].lower():
            return county['code']
    
    return None

def get_hotspots_in_county(county_code):
    """Fetches a list of all hotspots in a given county."""
    url = f"{BASE_URL}/ref/hotspot/{county_code}"
    params = {"fmt": "json"}
    try:
        response = requests.get(url, headers=HEADERS, params=params, timeout=15)
        response.raise_for_status()
        try:
            return response.json()
        except ValueError:
            print("Error: Hotspots endpoint returned non-JSON response body.")
            print(response.text[:1000])
            return None
    except requests.exceptions.HTTPError as http_err:
        status = getattr(http_err.response, "status_code", "?")
        body = getattr(http_err.response, "text", "")
        print(f"HTTP error fetching hotspots for {county_code}: {status}")
        if body:
            print(body[:1000])
        return None
    except requests.exceptions.RequestException as e:
        print(f"Network error fetching hotspots for {county_code}: {e}")
        return None

def get_species_count_for_hotspot(location_id):
    """Fetches the number of species reported for a specific hotspot."""
    url = f"{BASE_URL}/data/obs/{location_id}/recent"
    params = {'maxResults': 10000}  # Get up to 10k recent observations
    try:
        response = requests.get(url, headers=HEADERS, params=params, timeout=15)
        response.raise_for_status()
        try:
            observations = response.json()
        except ValueError:
            print("Error: Recent observations endpoint returned non-JSON response body.")
            print(response.text[:1000])
            return 0
        if not isinstance(observations, list):
            print("Unexpected response shape for observations; expected a list.")
            print(str(observations)[:1000])
            return 0
        
        # Count unique species from observations
        species_set = set()
        for obs in observations:
            if 'speciesCode' in obs:
                species_set.add(obs['speciesCode'])
        
        return len(species_set)
    except requests.exceptions.HTTPError as http_err:
        status = getattr(http_err.response, "status_code", "?")
        body = getattr(http_err.response, "text", "")
        print(f"HTTP error fetching species for hotspot {location_id}: {status}")
        if body:
            print(body[:1000])
        return 0
    except requests.exceptions.RequestException as e:
        print(f"Network error fetching species for hotspot {location_id}: {e}")
        return 0

def sort_hotspots_by_species(hotspots):
    """Sorts a list of hotspot dictionaries by species count."""
    hotspot_data = []
    
    for hotspot in hotspots:
        loc_id = hotspot['locId']
        loc_name = hotspot['locName']
        print(f"Fetching species count for: {loc_name} ({loc_id})...")
        
        species_count = get_species_count_for_hotspot(loc_id)
        
        hotspot_data.append({
            'name': loc_name,
            'species_count': species_count,
            'locId': loc_id
        })
        
        time.sleep(1)
        
    sorted_hotspots = sorted(hotspot_data, key=lambda x: x['species_count'], reverse=True)
    return sorted_hotspots

def write_to_excel(data, filename="ebird_hotspots.xlsx"):
    """Writes the list of hotspot data to an Excel spreadsheet."""
    # Create a new workbook and select the active worksheet
    wb = Workbook()
    ws = wb.active
    ws.title = "Top Hotspots"

    # Write the header row
    ws['A1'] = "Hotspot Name"
    ws['B1'] = "Species Count"
    
    # Write the data, starting in the second row
    row_num = 2
    for item in data:
        ws[f'A{row_num}'] = item['name']
        ws[f'B{row_num}'] = item['species_count']
        row_num += 1

    # Save the workbook to a file
    wb.save(filename)
    print(f"\nSpreadsheet '{filename}' created successfully! 📊")

def main():
    parser = argparse.ArgumentParser(description='Rank eBird hotspots by species count for a given county')
    parser.add_argument('county', help='County name (e.g., "Denver", "Boulder")')
    parser.add_argument('--state', default='US-CO', help='State code (default: US-CO)')
    parser.add_argument('--output', default='ebird_hotspots.xlsx', help='Output Excel filename (default: ebird_hotspots.xlsx)')
    
    args = parser.parse_args()
    
    print(f"Looking up county code for '{args.county}' in {args.state}...")
    
    # Find the county code
    county_code = find_county_code(args.county, args.state)
    if not county_code:
        print(f"Error: Could not find county '{args.county}' in {args.state}")
        print("Available counties:")
        counties = get_counties_for_state(args.state)
        if counties:
            for county in counties[:10]:  # Show first 10 counties
                print(f"  - {county['name']}")
            if len(counties) > 10:
                print(f"  ... and {len(counties) - 10} more")
        sys.exit(1)
    
    print(f"Found county code: {county_code}")
    print(f"Starting hotspot ranking for {county_code}...")
    
    # Get hotspots for the county
    all_hotspots = get_hotspots_in_county(county_code)
    
    if all_hotspots:
        print(f"Found {len(all_hotspots)} hotspots. Getting species counts...")
        
        ranked_hotspots = sort_hotspots_by_species(all_hotspots)
        
        # Write the sorted data to an Excel file
        write_to_excel(ranked_hotspots, args.output)
        
        # Print top 5 results
        print(f"\nTop 5 hotspots in {args.county}:")
        for i, hotspot in enumerate(ranked_hotspots[:5], 1):
            print(f"{i}. {hotspot['name']}: {hotspot['species_count']} species")
    else:
        print("Could not retrieve hotspots. Please check the county name and your API key.")

if __name__ == "__main__":
    main()
