"""For testing: Run process.py like OpenOrchestrator would run it."""
import os
import json
import ast
import datetime
from robot_framework import globals
from robot_framework import lists
from robot_framework.SQL.sql_handler import SqlHandler
#from robot_framework.SQL import sql_handler
from robot_framework import globals
from OpenOrchestrator.database.queues import QueueStatus
from datetime import date

from OpenOrchestrator.orchestrator_connection.connection import (
    OrchestratorConnection
)
 
from robot_framework.process import process
from robot_framework import queue_framework
from robot_framework import initialize
from robot_framework import reset
#from datetime import date, datetime, timedelta
from OpenOrchestrator.common import datetime_util
from sqlalchemy import create_engine, text

orchestrator_connection = OrchestratorConnection(
    "Bogholderbakker_Performer_sandbox",
    os.getenv("OpenOrchestratorSQL_prod"),
    os.getenv("OpenOrchestratorKey_prod"),
    None,
    None,
    None
)


print("sandbox started...okay")


#specific_content = json.loads(queue_element.data)
#queue_framework.main()
#__main__()
#lists.send_manuelliste(orchestrator_connection, globals.aktuel_bogholderbakke)

#globals.start = date.today()

#globals.start = datetime_util.format_datetime(datetime.today())
"""
globals.aktuel_Queue = "Bogholderbakke_HåndterAfvist"
globals.Machine_type = "TEST"


sql_handler = SqlHandler(orchestrator_connection)
engine = sql_handler.get_engine(globals.Machine_type)

run_date = datetime.datetime.now()
run_date = run_date.strftime("%d-%m-%Y")
#run_date = "29-06-2026"

queue_data_dataframe = sql_handler.get_queue_data(engine, run_date, globals.aktuel_Queue, globals.Machine_type)

for row in queue_data_dataframe.itertuples():
    #print(row.Index, row.data, row.message)
    #row_data = ast.literal_eval(row.data)
    globals.driftliste.append({
        "status": row.status,
        "reference": row.reference,
        "message": row.message,
        "start_date": row.start_date,
        "created_by": row.created_by,
        "data": row.data
    })
    
    
lists.send_driftliste(orchestrator_connection, globals.aktuel_bogholderbakke)

"""
def add_queue_items_to_queue(target, source):
    # Prepare references and data for the bulk creation function
    references = tuple(item["Reference"] for item in queue_items)  # Extract references as a tuple
    data = tuple(json.dumps(item["SpecificContent"], ensure_ascii=False) for item in queue_items)  # Convert SpecificContent to JSON strings

    # Bulk add queue items to OpenOrchestrator
    
    try:
        orchestrator_connection.bulk_create_queue_elements(target, references, data, created_by=source)
        orchestrator_connection.log_info(f"Successfully added {len(queue_items)} items to the queue.")
    except Exception as e:
        print(f"An error occurred while adding items to the queue: {str(e)}")
        orchestrator_connection.log_error(f"An error occurred while adding items to the queue: {str(e)}")

row_data = {
    'Bakke':"FakturaKontrolCenter",
    'Queue':"Bogholderbakke_FakturaKontrolCenter"
}
queue_items =[]
queue_items.append({
    "SpecificContent": row_data,
    "Reference": date.today().strftime("%d.%m.%Y")
})
add_queue_items_to_queue("Bogholderbakker_Skal_Behandles", "Bogholderbakker_Performer")

reset.open_all(orchestrator_connection)


queue_element_1 = orchestrator_connection.get_next_queue_element("Bogholderbakker_Skal_Behandles")
specific_content_1 = json.loads(queue_element_1.data)

# Assign variables from SpecificContent
globals.aktuel_bogholderbakke = specific_content_1.get("Bakke", None)
globals.aktuel_Queue = specific_content_1.get("Queue", None)
    
n = 1
while n < 50:
    if n == 1:
        orchestrator_connection.set_queue_element_status(queue_element_1.id, QueueStatus.DONE)
    queue_element = orchestrator_connection.get_next_queue_element(globals.aktuel_Queue)
    process(orchestrator_connection, queue_element)
    n += 1
    


    
    
    
"""    
    if not len(globals.manuelliste) == 0:
        lists.send_manuelliste(orchestrator_connection, globals.aktuel_bogholderbakke)





# -----------------------------------
import subprocess

subprocess.run(["python", "-m", "robot_framework", "pn", "cs", "ck", "args", "trigger_id"])

# uv venv
# .venv\Scripts\activate
# uv pip install -e .

"""