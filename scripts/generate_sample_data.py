"""
Script to generate sample CERT r1-like dataset for local testing on macOS / Linux / Windows.
Creates:
  - data/logon.csv
  - data/device.csv
"""

import os
import random
from datetime import datetime, timedelta
import pandas as pd
import numpy as np

def generate_data(num_users=80, num_days=420):
    os.makedirs('data', exist_ok=True)
    random.seed(42)
    np.random.seed(42)

    users = [f'DTAA/USR{i:04d}' for i in range(1, num_users + 1)]
    pcs = [f'PC-{i:04d}' for i in range(1, int(num_users * 1.25) + 1)]

    user_primary_pc = {u: pcs[i % len(pcs)] for i, u in enumerate(users)}

    start_date = datetime(2010, 1, 4, 8, 0, 0)
    logon_rows = []
    device_rows = []

    logon_id = 1
    dev_id = 1

    print(f"Generating synthetic dataset for {num_users} users across {num_days} days...")

    for day in range(num_days):
        current_day = start_date + timedelta(days=day)
        is_weekend = current_day.weekday() >= 5

        for user in users:
            primary_pc = user_primary_pc[user]

            if is_weekend:
                if random.random() > 0.05:
                    continue
                login_hour = random.choice([10, 14, 20, 23])
            else:
                if random.random() > 0.85:
                    continue
                login_hour = int(np.random.normal(9, 1.2))
                login_hour = max(6, min(22, login_hour))

            login_minute = random.randint(0, 59)
            login_second = random.randint(0, 59)
            login_time = current_day.replace(hour=login_hour, minute=login_minute, second=login_second)

            if random.random() < 0.03:
                used_pc = random.choice(pcs)
            else:
                used_pc = primary_pc

            logon_rows.append({
                'id': f'{{{logon_id:08d}-0000-0000-0000-000000000000}}',
                'date': login_time.strftime('%m/%d/%Y %H:%M:%S'),
                'user': user,
                'pc': used_pc,
                'activity': 'Logon'
            })
            logon_id += 1

            work_duration = timedelta(hours=random.uniform(4, 9))
            logoff_time = login_time + work_duration

            if random.random() < 0.08:
                connect_time = login_time + timedelta(hours=random.uniform(1, 3))
                disconnect_time = connect_time + timedelta(minutes=random.uniform(10, 60))
                device_rows.append({
                    'id': f'{{{dev_id:08d}-dev-0000-0000-000000000000}}',
                    'date': connect_time.strftime('%m/%d/%Y %H:%M:%S'),
                    'user': user,
                    'pc': used_pc,
                    'activity': 'Connect'
                })
                dev_id += 1
                device_rows.append({
                    'id': f'{{{dev_id:08d}-dev-0000-0000-000000000000}}',
                    'date': disconnect_time.strftime('%m/%d/%Y %H:%M:%S'),
                    'user': user,
                    'pc': used_pc,
                    'activity': 'Disconnect'
                })
                dev_id += 1

            logon_rows.append({
                'id': f'{{{logon_id:08d}-0000-0000-0000-000000000000}}',
                'date': logoff_time.strftime('%m/%d/%Y %H:%M:%S'),
                'user': user,
                'pc': used_pc,
                'activity': 'Logoff'
            })
            logon_id += 1

    df_logon = pd.DataFrame(logon_rows)
    df_device = pd.DataFrame(device_rows)

    df_logon.to_csv('data/logon.csv', index=False)
    df_device.to_csv('data/device.csv', index=False)
    print(f"Done! Created data/logon.csv ({len(df_logon):,} rows) and data/device.csv ({len(df_device):,} rows).")

if __name__ == '__main__':
    generate_data()
