"""
Deterministic synthetic Indian e-governance transaction workload generator.
Covers the three flagship high-integrity domains identified in the thesis:
  1. LAND_REGISTRY  - Parcel mutation & deed transfer records
  2. EHR_AUDIT      - Electronic health record access & update events
  3. WELFARE_DBT    - Public welfare Direct Benefit Transfer disbursements

No real personal data is used; all identifiers are synthetic.
"""

from __future__ import annotations

import random
from typing import Dict, List


STATES = ["MP", "MH", "KA", "TN", "UP", "GJ", "RJ", "WB"]
DISTRICTS = {
    "MP": ["Jabalpur", "Bhopal", "Indore"],
    "MH": ["Pune", "Nagpur", "Mumbai"],
    "KA": ["Bengaluru", "Mysuru", "Hubballi"],
    "TN": ["Chennai", "Coimbatore", "Madurai"],
    "UP": ["Lucknow", "Varanasi", "Kanpur"],
    "GJ": ["Ahmedabad", "Surat", "Vadodara"],
    "RJ": ["Jaipur", "Jodhpur", "Udaipur"],
    "WB": ["Kolkata", "Siliguri", "Durgapur"],
}
DOMAINS = ["LAND_REGISTRY", "EHR_AUDIT", "WELFARE_DBT"]


def generate_transactions(count: int, seed: int = 42) -> List[Dict]:
    rng = random.Random(seed)
    txs: List[Dict] = []
    for i in range(count):
        domain = DOMAINS[i % len(DOMAINS)]
        state = rng.choice(STATES)
        district = rng.choice(DISTRICTS[state])
        subject_id = f"SUB-{rng.randint(10000, 10999)}"
        base = {
            "tx_id": f"TX-{seed}-{i:06d}",
            "seq": i,
            "domain": domain,
            "state": state,
            "district": district,
            "subject_id": subject_id,
            "ts_epoch_ms": 1766200000000 + i * 100,
        }
        if domain == "LAND_REGISTRY":
            base["payload"] = {
                "parcel_id": f"{state}/{district[:3].upper()}/{rng.randint(1000,9999)}",
                "deed_type": rng.choice(["TRANSFER", "MUTATION", "MORTGAGE_RELEASE"]),
                "area_sqm": round(rng.uniform(80.0, 2400.0), 2),
                "consideration_inr": rng.randint(500000, 25000000),
                "registrar_office": f"SRO-{district[:3].upper()}-{rng.randint(1,5)}",
            }
        elif domain == "EHR_AUDIT":
            base["payload"] = {
                "encounter_id": f"ENC-{rng.randint(100000,999999)}",
                "facility_code": f"FAC-{state}-{rng.randint(10,99)}",
                "action": rng.choice(["READ", "APPEND_RX", "DISCHARGE_SUMMARY", "LAB_RESULT"]),
                "actor_role": rng.choice(["PHYSICIAN", "NURSE", "LAB_TECH", "AUDITOR"]),
                "consent_ref": f"ABDM-CNS-{rng.randint(100000,999999)}",
            }
        else:
            base["payload"] = {
                "scheme_code": rng.choice(["PM-KISAN", "PM-AWAS", "NREGA", "PDS-RATION"]),
                "disbursement_inr": rng.choice([2000, 6000, 12000, 15000, 40000]),
                "pfms_batch": f"PFMS-{rng.randint(1000,9999)}",
                "status": "APPROVED",
                "treasury_branch": f"TR-{district[:3].upper()}-01",
            }
        txs.append(base)
    return txs
