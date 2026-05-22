# Enterprise EBS Inventory Report

Python script to collect AWS EBS volume inventory details and export them into an Excel report.

Supports:
- Single-region scanning
- Multi-region scanning

---

# Features

- Retrieves EBS volumes from AWS
- Handles AWS pagination automatically
- Fetches EC2 instance states in bulk
- Detects attached and unattached volumes
- Exports inventory into Excel format
- Supports multi-region scanning

---

# Inventory Details

The report includes:

- Volume ID
- Region
- Volume State
- Volume Size
- Volume Type
- Encryption Status
- Snapshot ID
- Name Tag
- Instance ID
- Instance State

---

# Prerequisites

Install required packages:

```bash
pip install boto3 openpyxl
```

---

# AWS Permissions Required

```json
{
  "Effect": "Allow",
  "Action": [
    "ec2:DescribeVolumes",
    "ec2:DescribeInstances"
  ],
  "Resource": "*"
}
```

---

# AWS Authentication

Use SSO OR use an EC2 IAM Role.(Better go with SSO)

---

# Configuration

## Single Region

```python
REGIONS = [
    "ap-south-1"
]
```

---

## Multi-Region

```python
REGIONS = [
    "ap-south-1",
    "us-east-1",
    "eu-west-1"
]
```

---

# Run the Script

```bash
python ebs_inventory.py (Based on the naming convention of the py file)
```

---

# Example Console Output

```bash
========== EBS INVENTORY REPORT ==========

Scanning region: ap-south-1
Volumes Found: 420

Scanning region: us-east-1
Volumes Found: 610

=========================================
Total Volumes Collected: 1030
=========================================

✅ Excel report generated:
ebs_volume_report_20260522_143210.xlsx
```

---

# Example Excel Output

| Volume ID | Region | State | Instance ID | Instance State |
|---|---|---|---|---|
| vol-001 | ap-south-1 | in-use | i-12345 | running |
| vol-002 | us-east-1 | available | Not Attached | - |

---

# Notes

- Unattached volumes appear as:
  - `Not Attached`
- Missing EC2 states appear as:
  - `Unknown`
- If no volumes exist, Excel file will not be generated.



# Output File


ebs_volume_report_YYYYMMDD_HHMMSS.xlsx

