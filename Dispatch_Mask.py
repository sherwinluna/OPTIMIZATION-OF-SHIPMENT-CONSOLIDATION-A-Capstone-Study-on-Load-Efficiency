import pyodbc
from faker import Faker
from ReadSystemProperties import read_property_file

# Initialize Faker
fake = Faker()

# Path to your MS Access database
config = read_property_file('config.properties')
#DB_PATH = r"C:\Users\Sherwin\Downloads\JupiterNotebook_Workspace\UA&P\Capstone2\DispatchLoader.accdb"
DB_PATH = config.get('system.path')

# Connection string
conn_str = (
    r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
    rf'DBQ={DB_PATH};'
)

def mask_hauler_names():
    """
    Update the Mask_Hauler_Name table and mask the Mask_HAULER_NAME column
    with random company names.
    """
    try:
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()

        # Fetch IDs
        cursor.execute("SELECT ID FROM Mask_Hauler_Name")
        rows = cursor.fetchall()

        for row in rows:
            random_company = fake.company()
            cursor.execute(
                "UPDATE Mask_Hauler_Name SET Mask_HAULER_NAME = ? WHERE ID = ?",
                (random_company, row.ID)
            )
        conn.commit()
        print("Mask_HAULER_NAME column updated with random company names.")
    except Exception as e:
        print("Error updating Mask_HAULER_NAME:", e)
    finally:
        conn.close()


def mask_ship_to_names():
    """
    Update the Mask_Ship_to_Name table and mask the Mask_Ship_to_Name column
    with random person names.
    """
    try:
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()

        # Fetch IDs
        cursor.execute("SELECT ID FROM Mask_Ship_to_Name")
        rows = cursor.fetchall()

        for row in rows:
            random_name = fake.name()
            cursor.execute(
                "UPDATE Mask_Ship_to_Name SET Mask_Ship_to_Name = ? WHERE ID = ?",
                (random_name, row.ID)
            )
        conn.commit()
        print("Mask_Ship_to_Name column updated with random person names.")
    except Exception as e:
        print("Error updating Mask_Ship_to_Name:", e)
    finally:
        conn.close()


def run_qry_update1():
    """
    Call the qryUpdate query in MS Access.
    """
    try:
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()
        cursor.execute("EXEC qryMask_Hauler_Name_Update")
        conn.commit()
        print("qryUpdate executed successfully.")
    except Exception as e:
        print("Error executing qryUpdate:", e)
    finally:
        conn.close()

def run_qry_update2():
    """
    Call the qryUpdate query in MS Access.
    """
    try:
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()
        cursor.execute("EXEC qryMask_Ship_to_Name")
        conn.commit()
        print("qryUpdate executed successfully.")
    except Exception as e:
        print("Error executing qryUpdate:", e)
    finally:
        conn.close()


if __name__ == "__main__":
    mask_hauler_names()
    mask_ship_to_names()
    #run_qry_update1()
    #run_qry_update2()
