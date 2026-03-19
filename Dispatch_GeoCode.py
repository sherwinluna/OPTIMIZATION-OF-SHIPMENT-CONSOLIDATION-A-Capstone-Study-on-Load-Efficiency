import pyodbc
import pandas as pd
from geopy.geocoders import Nominatim   #pip install geopy
import time
from ReadSystemProperties import read_property_file

# ---- MS Access connection ----
config = read_property_file('config.properties')
#db_file = r"C:\Users\Sherwin\Downloads\JupiterNotebook_Workspace\UA&P\Capstone2\DispatchLoader.accdb"
db_file = config.get('system.path')
conn_str = (
    r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
    fr"DBQ={db_file};"
)
conn = pyodbc.connect(conn_str)
cursor = conn.cursor()

# ---- Load shipment table into pandas ----
df = pd.read_sql("SELECT id, SHIP_TO_LOCATION FROM ShipToLocations where latitude is null and longitude is null ", conn)

# ---- Geocoder ----
geolocator = Nominatim(user_agent="ph_geocoder")

def geocode_location(location):
    try:
        loc = geolocator.geocode(location + ", Philippines", timeout=10)
        if loc:
            return pd.Series([loc.latitude, loc.longitude])
    except Exception as e:
        print(f"Error: {e}")
    return pd.Series([None, None])

# ---- Apply geocoding ----
for idx, row in df.iterrows():
    lat, lon = geocode_location(row['SHIP_TO_LOCATION'])
    if lat and lon:
        cursor.execute(
            "UPDATE ShipToLocations SET latitude=?, longitude=? WHERE id=?",
            (lat, lon, row['id'])
        )
        conn.commit()
        print(f"Updated {row['SHIP_TO_LOCATION']} → {lat}, {lon}")
    time.sleep(1)  # respect API limits

cursor.close()
conn.close()

print("Done tagging location")

# Connect to the database
conn = pyodbc.connect(conn_str)
cursor = conn.cursor()

# Query to select longitude, latitude, and SHIP_TO_LOCATION from ShipToLocations
cursor.execute('''
    SELECT longitude, latitude, SHIP_TO_LOCATION 
    FROM ShipToLocations
''')

# Fetch all rows from ShipToLocations table
rows = cursor.fetchall()

# Loop through each row in ShipToLocations and update corresponding Dispatch table
for row in rows:
    longitude = row[0]#.longitude
    latitude = row[1]#.latitude
    ship_to_location = row[2]#.ship_to_location

    print(ship_to_location)

    # Update the Dispatch table where SHIP_TO_LOCATION matches
    update_query = '''
        UPDATE Dispatch
        SET latitude = ?, longitude = ?
        WHERE [SHIP TO LOCATION] = ?
    '''

    # Prepare the LIKE pattern by adding wildcards
    like_pattern = f"*{ship_to_location}*"

    # Execute the update query with the current values
    cursor.execute(update_query, (latitude, longitude, ship_to_location))

    # Commit the transaction to save changes
    conn.commit()

    update_query = '''
        update Dispatch set latitude=15.7294899, longitude=120.8728615 where [SHIP TO LOCATION] = 'SCIENCE OF MUNOS'
    '''
    cursor.execute(update_query)
    conn.commit()
    update_query = '''
            update Dispatch set latitude=18.2753372, longitude=121.6967438 where [SHIP TO LOCATION] = 'CAMALANUIGAN'
        '''
    cursor.execute(update_query)
    conn.commit()
    update_query = '''
                update Dispatch set latitude=14.8527393, longitude=120.8160376 where [Ship To Name] = 'PUREGOLD PRICE CLUB INC- MALOLOS'
            '''
    cursor.execute(update_query)
    conn.commit()
    update_query = '''
                    update Dispatch set latitude=14.214, longitude=121.117 where [SHIP TO LOCATION] = 'Co-loading SUPER 8 CANLUBANG'
                '''
    cursor.execute(update_query)
    conn.commit()
    update_query = '''
                        update Dispatch set latitude=14.214, longitude=121.117 where [SHIP TO LOCATION] = 'SUPER 8 AXIS Co-loading'
                    '''
    cursor.execute(update_query)
    conn.commit()

# Close the connection
cursor.close()
conn.close()

print("Data updated successfully!")

