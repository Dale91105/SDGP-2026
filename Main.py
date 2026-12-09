
import openpyxl

# ==========================================
# 1. LOAD EXCEL WORKBOOKS
# ==========================================

# Load the Excel file containing delivery areas and sector connections
workbook = openpyxl.load_workbook("data/TableA.xlsx")
sheet = workbook.active

# Load the Excel file containing package delivery information
workbook = openpyxl.load_workbook("data/tablec1.xlsx")
firstTable = workbook.active



# ==========================================
# 2. INITIALISE VARIABLES
# ==========================================

allPackagesDelivered = False
overall_time = {'A', 'B', 'C', 'D'}
tablec1 = []

# The four delivery areas
sections = ['A', 'B', 'C', 'D']

finishedSection = False

# Select which shift to process
shift = 1

# Lists and dictionaries used to store Excel data
TableA = []
TableB = []
Routes = {}
UsedRoutes = []

# Keep track of delivery statistics
timeForTrucks = 0
packagesDelivered = 0


# ==========================================
# 3. SHORTEST ROUTE ALGORITHM
# ==========================================

def shortest_route(routes, start, destination):

    # Store the shortest known distance to each sector
    distances = {}

    # Store the previous sector in the shortest route
    previous = {}

    # List of sectors that have not yet been visited
    unvisited = []

    # Initially set the distance to every sector as infinity
    for sector in routes:
        distances[sector] = float("inf")
        unvisited.append(sector)

    # The starting sector has a distance of 0
    distances[start] = 0

    # Continue until all reachable sectors have been visited
    while unvisited:

        # Find the unvisited sector with the lowest travel time
        current_sector = min(
            unvisited,
            key=lambda sector: distances[sector]
        )

        # Stop if the remaining sectors cannot be reached
        if distances[current_sector] == float("inf"):
            break

        # Mark the current sector as visited
        unvisited.remove(current_sector)

        # Stop once the destination has been reached
        if current_sector == destination:
            break

        # Check all neighbouring sectors connected to the current sector
        for neighbour in routes[current_sector]:

            # Calculate the travel time through the current sector
            new_time = (
                distances[current_sector]
                + routes[current_sector][neighbour]
            )

            # Update the shortest distance if a quicker route is found
            if new_time < distances[neighbour]:

                distances[neighbour] = new_time

                # Remember which sector was visited before this neighbour
                previous[neighbour] = current_sector

    # Check whether the destination can be reached
    if distances.get(destination, float("inf")) == float("inf"):
        return None, float("inf")

    # Work backwards from the destination to rebuild the shortest route
    path = []
    current = destination

    while current != start:
        path.append(current)
        current = previous[current]

    # Add the starting sector and reverse the route
    path.append(start)
    path.reverse()

    # Return the completed route and its total travel time
    return path, distances[destination]


# ==========================================
# 4. READ DELIVERY AREA INFORMATION
# ==========================================

# Read the first table from Excel
for row in sheet.iter_rows(values_only=True):

    # Remove empty cells
    clean_row = [item for item in row if item is not None]

    TableA.append(clean_row)


# ==========================================
# 5. READ SECTOR CONNECTIONS
# ==========================================

# Read the sector connections from columns E to G
for row in sheet.iter_rows(
    min_row=2,
    min_col=5,
    max_col=7,
    values_only=True
):

    # Only add rows that contain a sector connection
    if row[0] is not None:
        TableB.append(row)


# ==========================================
# 6. CREATE ROUTE DICTIONARY
# ==========================================

for i in range(len(TableB)):

    # Get the two connected sectors and their travel time
    sector1 = str(TableB[i][0]).upper()
    sector2 = str(TableB[i][1]).upper()
    travel_time = TableB[i][2]

    # Add the connection in both directions
    Routes.setdefault(sector1, {})[sector2] = travel_time
    Routes.setdefault(sector2, {})[sector1] = travel_time


# ==========================================
# 7. STORE DELIVERY AREAS
# ==========================================

Areas = []

# Add the four delivery areas from TableA
for i in range(1, 5):
    Areas.append(TableA[i])


# ==========================================
# 8. READ PACKAGE INFORMATION
# ==========================================

# Read the package information from the second workbook
for row in firstTable.iter_rows(values_only=True):

    # Remove empty cells
    clean_row = [item for item in row if item is not None]

    # Only add rows containing data
    if clean_row:
        tablec1.append(clean_row)


# ==========================================
# 9. DELIVER PACKAGE FUNCTION
# ==========================================

def deliverPackage(destination):

    global currentSector, timeForTrucks

    # Set the starting point to the truck's current location
    start = str(currentSector)

    print("\nVisiting sector:", destination)
    print("Starting sector:", start)

    # Find the shortest route to the package destination
    path, total_time = shortest_route(
        Routes,
        start,
        destination
    )

    # Check whether a route was found
    if path is not None:

        # Display the shortest route
        print("Quickest route:", " -> ".join(path))
        print("Travel time:", total_time, "minutes")

        # Add the journey time to the truck's total travel time
        timeForTrucks += total_time

        # Update the truck's current location
        currentSector = path[-1]

        print("New current sector:", currentSector)

        return True

    else:
        print("No route available!")
        return False


# ==========================================
# 10. PROCESS ALL FOUR DELIVERY AREAS
# ==========================================


while (shift < 5):
    print("================================")
    print("         SHIFT", shift     )
    print("================================\n")


    # Go through each delivery area: A, B, C and D
    for areadestination in sections:

        print("\n================================")
        print("STARTING DELIVERY AREA:", areadestination)
        print("================================\n")

        # Find and display the distance from headquarters
        for area in Areas:

            if str(area[0]).upper() == areadestination:

                print(
                    "Distance from headquarters:",
                    area[1],
                    "minutes"
                )

        # Start the truck at sector 1 of the selected area
        currentSector = areadestination + "1"

        print("Starting sector:", currentSector)

        # Reset the section's completion status
        finishedSection = False

        # Process packages belonging to the current shift and area
        for row in tablec1:

            # Check that the row contains the expected information
            if len(row) >= 2:

                # Check whether the package belongs to this shift
                # and the current delivery area
                if (
                    row[0] == shift
                    and str(row[1]).upper().startswith(areadestination)
                ):

                    # Get the package destination
                    destination = str(row[1]).upper()

                    # Deliver the package
                    successful = deliverPackage(destination)

                    # Only count successful deliveries
                    if successful:
                        packagesDelivered += 1

        # Display the results for this area
        print("\nFinished area:", areadestination)
        print("Last sector visited:", currentSector)

        overall_time.update({str(currentSector[0]): str(timeForTrucks)})
        print("sector ", currentSector)
        timeForTrucks = 0
    shift += 1





# ==========================================
# CALCULATE TIME TAKEN
# ==========================================

#for i in range(0, len(overall_time)):
    





# ==========================================
# 11. DISPLAY FINAL RESULTS
# ==========================================




print("\n================================")
print("ALL AREAS PROCESSED")
print("================================\n")

print("Packages delivered:", packagesDelivered)

print("Total sector travel time:", str(overall_time).join(", "), "minutes")

