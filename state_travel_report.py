# Week 4 - Individual Project
# U.S. Travel Analytics Report

# Project: State Travel Report
# Description:
# Retrieve U.S. state information from two APIs,
# combine the datasets, analyze travel costs,
# and generate an Excel report.

# PART 1: Data Retrieval

# 1. Import the necessary Python modules
import requests
import json
from openpyxl import Workbook

# 2. Define the API URLs

# States API: State name, region, and population
states_url = "https://state-data-api.proxy.beeceptor.com/state-details"

# Travel API: State name, attraction, and average trip cost
travel_url = "https://state-data-api.proxy.beeceptor.com/state-travel-data"

# Testing API variables
print("States API:", states_url)
print("Travel API:", travel_url)

# 3. Send a GET request to the States API
states_response = requests.get(states_url, timeout=10)

# Check the HTTP response status code.
print("States API status code:", states_response.status_code)

# 4. Convert the States API JSON response into Python data
states_data = json.loads(states_response.text)

# Verify the type and structure of the data
print("States data type:", type(states_data))
print("States data preview:", str(states_data)[:500])

# Count the number of states retrieved
print("Total states retrieved:", len(states_data))

# 5. Send a GET request to the Travel API
travel_response = requests.get(travel_url, timeout=10)

# Check the HTTP response status code
print("Travel API status code:", travel_response.status_code)

# 6. Deserialize the Travel API JSON response
travel_data = json.loads(travel_response.text)

# Verify the data type and examine its structure
print("Travel data type:", type(travel_data))
print("Travel data preview:", str(travel_data)[:500])

# Count the number of travel records
print("Total travel records retrieved:", len(travel_data))

# PART 2: Data Integration

# 1. Verify the shared state identifier in both datasets
print("First state from States API:", states_data[0]["state"])
print("First state from Travel API:", travel_data[0]["state"])

# Check that both state names match
print("State names match:", states_data[0]["state"] == travel_data[0]["state"])

# 2. Create an empty list to store the combined data
combined_data = []

# 3. Match state records using nested for loops
for state_info in states_data:
    for travel_info in travel_data:
        if state_info["state"] == travel_info["state"]:

            # Create a dictionary with information from both APIs
            combined_state = {
                "state": state_info["state"],
                "region": state_info["region"],
                "population": state_info["population"],
                "top_attraction": travel_info["top_attraction"],
                "average_trip_cost": travel_info["average_trip_cost"]
            }

            # Add combined dictionary
            combined_data.append(combined_state)

            print("Matched State:", state_info["state"])
            break

# Count the number of states combined
print("Total States Combined", len(combined_data))

# Verify the structure of the combined dataset
print("First combined state:", combined_data[0])

# Verify the fields in the first combined dictionary
print("Combined data keys:", list(combined_data[0].keys()))

# PART 3: Travel Cost Classification

# Create a function to classify the average trip cost
def classify_trip_cost(average_trip_cost):
    if average_trip_cost < 750:
        return "Budget-Friendly"
    elif average_trip_cost < 1500:
        return "Moderate"
    else:
        return "Luxury"

# Add a travel category to each combined state
for state in combined_data:
    state["travel_category"] = classify_trip_cost(state["average_trip_cost"])

# Verify the first updated state.
print("First classified state:", combined_data[0])

# Test the travel cost classification function
print("Cost 749:", classify_trip_cost(749))
print("Cost 750:", classify_trip_cost(750))
print("Cost 1499:", classify_trip_cost(1499))
print("Cost 1500:", classify_trip_cost(1500))

# PART 4: Excel Report - Travel Destinations

# 1. Create a new Excel workbook
wb = Workbook()

# 2. Select the active worksheet
ws = wb.active

# 3. Rename the worksheet
ws.title = "Travel Destinations"

# Verify the worksheet name
print("Worksheet name:", ws.title)

# 4. Add the required column headers
headers = [
    "State",
    "Region",
    "Population",
    "Top Attraction",
    "Average Trip Cost",
    "Travel Category"
]

ws.append(headers)

# Verify the column headings
print("Excel headers:", list(ws.values)[0])

# 5. Add the combined state information to Excel
for state in combined_data:
    ws.append([
        state["state"],
        state["region"],
        state["population"],
        state["top_attraction"],
        state["average_trip_cost"],
        state["travel_category"]
    ])

# Verify the number of rows in the worksheet
print("Total Excel rows:", ws.max_row)

# Verify the number of state records, excluding the header
print("Total states in Excel:", ws.max_row - 1)

# PART 5: Excel Report - Regional Summary

# 1. Create the Regional Summary worksheet
summary_ws = wb.create_sheet("Regional Summary")

# Verify the worksheet names
print("Workbook worksheets:", wb.sheetnames)

# 2. Add the Regional Summary column headers
summary_headers = [
    "Region",
    "Number of States",
    "Total Population",
    "Average Trip Cost"
]

summary_ws.append(summary_headers)

# Verify the Regional Summary headers
print("Regional Summary headers:", list(summary_ws.values)[0])

# 3. Create a function to calculate regional statistics
def calculate_region_summary(combined_data, region_name):
    state_count = 0
    total_population = 0
    total_trip_cost = 0

    # Loop through all combined state records
    for state in combined_data:
        if state["region"] == region_name:
            state_count = state_count + 1
            total_population = total_population + state["population"]
            total_trip_cost = total_trip_cost + state["average_trip_cost"]

    # Calculate the average trip cost for the region
    if state_count > 0:
        average_trip_cost = round(total_trip_cost / state_count, 2)
    else:
        average_trip_cost = 0

    return state_count, total_population, average_trip_cost

# Test the function using the South region
print("South region summary:", calculate_region_summary(combined_data, "South"))

# 4. Add the regional statistics to the Excel worksheet

regions = ["Midwest", "West", "South", "Northeast"]

for region in regions:
    state_count, total_population, average_trip_cost = calculate_region_summary(combined_data, region)

    summary_ws.append([
        region,
        state_count,
        total_population,
        average_trip_cost
    ])

# Verify all Regional Summary worksheet rows
for row in summary_ws.iter_rows(values_only=True):
    print(row)

# BONUS: Budget-Friendly Destinations

# 1. Create the bonus worksheet
budget_ws = wb.create_sheet("Budget-Friendly Destinations")

# Verify the workbook worksheets
print("Workbook worksheets:", wb.sheetnames)

# 2. Add the Budget-Friendly Destinations headers
budget_headers = [
    "State",
    "Region",
    "Top Attraction",
    "Average Trip Cost"
]

budget_ws.append(budget_headers)

# Verify the bonus worksheet headers
print("Budget-Friendly headers:", list(budget_ws.values)[0])

# 3. Add only Budget-Friendly destinations
for state in combined_data:
    if state["travel_category"] == "Budget-Friendly":
        budget_ws.append([
            state["state"],
            state["region"],
            state["top_attraction"],
            state["average_trip_cost"]
        ])

# Verify the number of Budget-Friendly destinations
print("Budget-Friendly destinations:", budget_ws.max_row - 1)

# PART 6: Final Report and Program Output

# Save the completed Excel workbook
wb.save("state_travel_report.xlsx")

# Display the required confirmation information
print("\nState Travel Report successfully created!")
print("Total States Processed:", len(combined_data))
print("File Name: state_travel_report.xlsx")