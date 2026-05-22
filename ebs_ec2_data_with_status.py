import boto3
from botocore.exceptions import ClientError
from openpyxl import Workbook
from datetime import datetime

# =========================================================
# CONFIGURATION
# =========================================================

# Add one or multiple AWS regions
REGIONS = [
    "ap-south-1"
]

# Timestamp-based output file
OUTPUT_FILE = (
    f"ebs_volume_report_"
    f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
)

# =========================================================
# HELPERS
# =========================================================

def chunk_list(data, chunk_size=100):
    """
    Split list into smaller chunks
    """

    for i in range(0, len(data), chunk_size):
        yield data[i:i + chunk_size]


def get_instance_state_map(ec2, instance_ids):
    """
    Bulk fetch EC2 instance states
    """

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


# =========================================================
# MAIN INVENTORY FUNCTION
# =========================================================

def get_ebs_inventory(region):

    ec2 = boto3.client("ec2", region_name=region)

    all_volumes = []

    try:

        paginator = ec2.get_paginator("describe_volumes")

        volumes = []

        # Pagination support
        for page in paginator.paginate():

            volumes.extend(page["Volumes"])

        print(f"Volumes Found: {len(volumes)}")

        # Collect unique instance IDs
        instance_ids = set()

        for vol in volumes:

            for attachment in vol.get("Attachments", []):

                instance_ids.add(
                    attachment["InstanceId"]
                )

        # Bulk fetch EC2 states
        instance_state_map = get_instance_state_map(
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
                "Region": region,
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

        print(f"[{region}] AWS Error: {e}")

    return all_volumes


# =========================================================
# EXCEL EXPORT
# =========================================================

def write_to_excel(volumes_data, filename):

    wb = Workbook()

    ws = wb.active

    ws.title = "EBS Inventory"

    headers = [
        "Volume ID",
        "Region",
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
                    vol["Region"],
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
                vol["Region"],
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


# =========================================================
# MAIN
# =========================================================

def main():

    print("\n========== EBS INVENTORY REPORT ==========\n")

    all_volumes = []

    for region in REGIONS:

        print(f"Scanning region: {region}")

        region_volumes = get_ebs_inventory(region)

        all_volumes.extend(region_volumes)

    print("\n=========================================")
    print(f"Total Volumes Collected: {len(all_volumes)}")
    print("=========================================")

    if not all_volumes:

        print("\nNo EBS volumes found.")

    else:

        write_to_excel(
            all_volumes,
            OUTPUT_FILE
        )


if __name__ == "__main__":
    main()
