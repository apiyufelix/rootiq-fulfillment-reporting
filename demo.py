"""Deterministic fictional records. No employer data or customer identifiers."""
from datetime import date, timedelta
import random
import pandas as pd

def demo_data():
    rng = random.Random(325)
    snapshot = date(2026, 12, 22)
    records = []
    for i in range(1, 1201):
        age = rng.choices(range(1, 16), weights=[16,18,18,15,10,7,6,3,2,1,1,1,1,1,1])[0]
        modified = rng.randint(0, min(age, 4))
        edd_offset = rng.choices([-3,-2,-1,0,1,2,3,4,5], weights=[1,2,5,12,15,20,20,15,10])[0]
        records.append({
            "Carton": f"DEMO-C{i:07d}", "Order type":rng.choices(["RG","CY","PC"],[72,25,3])[0],
            "Ship via":rng.choices(["CAA","CAB","FWL","DEMO-US-A","DEMO-US-B"],[10,5,5,50,30])[0],
            "Status":rng.choices(["00","10","20"],[75,20,5])[0],
            "EDD":(snapshot+timedelta(days=edd_offset)).strftime("%Y%m%d"),
            "Order date":(snapshot-timedelta(days=age)).strftime("%Y%m%d"),
            "Last modified":(snapshot-timedelta(days=modified)).strftime("%Y%m%d"),
            "Quantity":rng.randint(1,7), "Tracking number":f"DEMO-TRACK-{i:010d}",
            "PHROTP":rng.choices(["5B","5C","DEMO"],[70,10,20])[0],
            "Territory":rng.choices(["1","2","3"],[10,65,25])[0],
        })
    # Deliberate missing territory to demonstrate the review queue.
    records[0].update({"Territory":"","EDD":snapshot.strftime("%Y%m%d"),"PHROTP":"DEMO"})
    return pd.DataFrame(records)
