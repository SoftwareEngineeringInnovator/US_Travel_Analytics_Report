
# Week 4 - Individual Project
# U.S. Travel Analytics Report

# Project: State Travel Report
# Description:
# Retrieve U.S. state information from two APIs,
# combine the datasets, analyze travel costs,
# and generate an Excel report.

# PART 1: Data Retrieval

# 1. Import the necessary Python modules.
import requests
import json
from openpyxl import Workbook

# 2. Define the API URLs.

# States API: State name, region, and population
states_url = "https://state-data-api.proxy.beeceptor.com/state-details"

# Travel API: State name, attraction, and average trip cost
travel_url = "https://state-data-api.proxy.beeceptor.com/state-travel-data"

# Testing API variables
print("States API:", states_url)
print("Travel API:", travel_url)

# 3. Send a GET request to the States API.
states_response = requests.get(states_url, timeout=10)

# Check the HTTP response status code.
print("States API status code:", states_response.status_code)

# 4. Convert the States API JSON response into Python data.
states_data = json.loads(states_response.text)

# Verify the type and structure of the data.
print("States data type:", type(states_data))
print("States data preview:", str(states_data)[:500])

# Count the number of states retrieved.
print("Total states retrieved:", len(states_data))

# 5. Send a GET request to the Travel API.
travel_response = requests.get(travel_url, timeout=10)

# Check the HTTP response status code.
print("Travel API status code:", travel_response.status_code)