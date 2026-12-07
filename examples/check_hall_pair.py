"""Exercise the production pairing rule on two synthetic Hall traces."""
from copy import deepcopy

from txt2deck.analysis import pair_issues


def main():
    first = {
        "label": "0 deg, repeat 1",
        "conditions": {"angle_deg": 0, "set_field_oe": 100, "repeat": 1},
        "roles": {
            "temp": [60, 60], "field": [100, 100], "current": [1e-6, 1e-6],
            "count": [1, 2], "voltage": [1e-5, 1.1e-5], "offset": [0, 0],
        },
    }
    opposite = deepcopy(first)
    opposite["label"] = "180 deg"
    opposite["conditions"]["angle_deg"] = 180
    assert pair_issues([first, opposite], {}) == []
    print("0/180 degrees, same repeat: accepted")
    opposite["conditions"]["repeat"] = 2
    reasons = pair_issues([first, opposite], {})
    assert reasons == ["repeat differs or is missing"]
    print("0/180 degrees, different repeats: rejected (" + reasons[0] + ")")


if __name__ == "__main__":
    main()
