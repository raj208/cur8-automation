import requests
import pandas as pd
from datetime import datetime

today = datetime.today().strftime("%d-%m-%Y")

url = f"https://devreal.darwix.ai/api/live-nudges?company_id=31&manager_id=4341&from_date={today}&to_date={today}"

response = requests.get(url)
data = response.json()

df = pd.DataFrame(data)

# IMPORTANT LINE
df.to_csv("output.csv", index=False, encoding="utf-8-sig")

print("CSV saved successfully with proper Hindi encoding.")
