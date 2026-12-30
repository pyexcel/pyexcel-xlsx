from io import BytesIO
from datetime import time, datetime, timezone, timedelta

import pytest
from pyexcel_xlsx import get_data, save_data


@pytest.mark.parametrize(
    "zone", [None, timezone.utc, timezone(timedelta(hours=-5))]
)
def test_dates_and_times_with_a_time_zone(zone):
    stream = BytesIO()
    row = ["at", datetime(2020, 1, 2, 3, 4, 5, tzinfo=zone), time(6, 7, 8)]
    row.append(time(6, 7, 8, tzinfo=zone))
    save_data(stream, {"Sheet1": [row]})

    data = get_data(stream, library="pyexcel-xlsx")

    assert data["Sheet1"] == [
        ["at", datetime(2020, 1, 2, 3, 4, 5), time(6, 7, 8), time(6, 7, 8)]
    ]
