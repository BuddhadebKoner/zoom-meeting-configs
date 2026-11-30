#!/usr/bin/env python3
"""
Run this once to create a users.xlsx template for zoom_bot.py.
Then fill in identities and meeting links you are authorized to use.
"""

import pandas as pd

data = {
    "identity":   [f"User {str(i).zfill(2)}" for i in range(1, 11)],
    "zoom_url": [""] * 10,
    "status": ["Pending"] * 10,
}

df = pd.DataFrame(data)
df.to_excel("users.xlsx", index=False)
print("users.xlsx created with 10 template rows.")
print("Fill in zoom_url with an authorized meeting link before running zoom_bot.py.")
