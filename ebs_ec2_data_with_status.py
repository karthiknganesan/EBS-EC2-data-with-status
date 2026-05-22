# Description:
# Single-region enterprise EBS inventory script
# Optimized for large environments (1000+ volumes)
# Exports EBS details to Excel

import boto3
from botocore.exceptions import ClientError
from openpyxl import Workbook

# ==========================================
# CONFIGURATION
# ==========================================

REGION = "ap-south-1"   # Change region here
OUTPUT_FILE = "ebs_volume_report.xlsx"

# ==========================================
# HELPERS
# ==========================================

def chunk_list(data, chunk_size=100):                # To prevent API Hitting limits when fetching instance states
    """Split list into chunks"""
    for i in range(0, len(data), chunk_size):
        yield data[i:i + chunk_size]


def get_instance_state_map(ec2, instance_ids):

    instance_state_map = {}

    if not instance_ids:
        return instance_state_map

    try:
        for batch in chunk_list(list(instance_ids), 100):

            response = ec2.describe_instances(
                InstanceIds=batch
            )

            for reservation in response["Reservations"]:
                for instance in reservation["Instances"]:

                    instance_state_map[
                        instance["InstanceId"]
                    ] = instance["State"]["Name"]

    except ClientError as e:
        print(f"Error fetching instance states: {e}")

    return instance_state_map


# ==========================================
# MAIN LOGIC
# ==========================================

def get_ebs_inventory(region):

    ec2 = boto3.client("ec2", region_name=region)

    all_volumes = []

    try:

        paginator = ec2.get_paginator("describe_volumes")                   # Pagination to support large environments

        volumes = []

        # Pagination support
        for page in paginator.paginate():
            volumes.extend(page["Volumes"])

        print(f"Total volumes found: {len(volumes)}")

        # Collect unique instance IDs
        instance_ids = set()

        for vol in volumes:
            for attachment in vol.get("Attachments", []):
                instance_ids.add(
                    attachment["InstanceId"]
                )

        # Bulk fetch instance states
        instance_state_map = get_instance_state_map(                    # Collect instance state in once to avoid multiple API calls
            ec2,
            instance_ids
        )

        # Build final inventory
        for vol in volumes:

            tags = {
                tag["Key"]: tag["Value"]
                for tag in vol.get("Tags", [])
            }

            volume_data = {
                "VolumeId": vol["VolumeId"],
                "State": vol["State"],
                "Size": vol["Size"],
                "VolumeType": vol["VolumeType"],
                "Encrypted": vol["Encrypted"],
                "SnapshotId": vol.get("SnapshotId", "N/A"),
                "NameTag": tags.get("Name", "N/A"),
                "Attachments": []
            }

            for attachment in vol.get("Attachments", []):

                instance_id = attachment["InstanceId"]

                volume_data["Attachments"].append({
                    "InstanceId": instance_id,
                    "InstanceState": instance_state_map.get(
                        instance_id,
                        "Unknown"
                    )
                })

            all_volumes.append(volume_data)

    except ClientError as e:
        print(f"AWS Error: {e}")

    return all_volumes


# ==========================================
# EXCEL EXPORT
# ==========================================

def write_to_excel(volumes_data, filename):

    wb = Workbook()
    ws = wb.active

    ws.title = "EBS Inventory"

    headers = [
        "Volume ID",
        "Volume State",
        "Size (GiB)",
        "Volume Type",
        "Encrypted",
        "Snapshot ID",
        "Name Tag",
        "Instance ID",
        "Instance State"
    ]

    ws.append(headers)

    for vol in volumes_data:

        if vol["Attachments"]:

            for att in vol["Attachments"]:

                ws.append([
                    vol["VolumeId"],
                    vol["State"],
                    vol["Size"],
                    vol["VolumeType"],
                    vol["Encrypted"],
                    vol["SnapshotId"],
                    vol["NameTag"],
                    att["InstanceId"],
                    att["InstanceState"]
                ])

        else:

            ws.append([
                vol["VolumeId"],
                vol["State"],
                vol["Size"],
                vol["VolumeType"],
                vol["Encrypted"],
                vol["SnapshotId"],
                vol["NameTag"],
                "Not Attached",
                "-"
            ])

    wb.save(filename)

    print(f"\n✅ Excel report generated: {filename}")


# ==========================================
# EXECUTION
# ==========================================

def main():

    print(f"\nScanning AWS Region: {REGION}\n")                             # Console output for progress tracking

    volumes = get_ebs_inventory(REGION)

    print(f"\nTotal inventory collected: {len(volumes)}")

    write_to_excel(
        volumes,
        OUTPUT_FILE
    )


if __name__ == "__main__":
    main()