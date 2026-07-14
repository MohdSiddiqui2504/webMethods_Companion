import csv
import os


class CsvGenerator:
    """Writes the top-level service inventory to a CSV file."""

    # Columns match csv.csv reference format
    FIELDS = [
        "Package",
        "Service Name",
        "Full Qualified Name",
        "Namespace",
        "Entry Point",
        "Service Type",
        "Protocol(s)",
        "Integration Pattern",
        "Pattern Description",
    ]

    def write(self, services: list[dict], output_path: str):
        """Write service list to a CSV file at output_path."""
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)

        with open(output_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=self.FIELDS)
            writer.writeheader()
            for m in services:
                writer.writerow({
                    "Package":              m["package"],
                    "Service Name":         m["service_name"],
                    "Full Qualified Name":  m["fqn"],
                    "Namespace":            m["namespace"],
                    "Entry Point":          "Yes",
                    "Service Type":         m["svc_type"],
                    "Protocol(s)":          ", ".join(m["protocols"]),
                    "Integration Pattern":  m["pattern"],
                    "Pattern Description":  m["pattern_desc"],
                })

        print(f"  [OK]  CSV → {output_path}  ({len(services)} service(s))")
