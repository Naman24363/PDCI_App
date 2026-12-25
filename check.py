import os
import sqlite3
import tempfile
from io import BytesIO
from pathlib import Path

with tempfile.TemporaryDirectory() as directory:
    os.environ["PDC_DB"] = str(Path(directory) / "empty.db")
    import app

    app.today()  # Check that Asia/Kolkata is available on this machine.
    client = app.app.test_client()
    assert b"Create administrator" in client.get("/").data
    assert client.post("/", data={"op": "setup"}).status_code == 403
    assert client.post("/", data={"op": "freeze"}).status_code == 403
    with app.db() as c:
        for table in ["people", "audit"]:
            assert c.execute("select count(*) from " + table).fetchone()[0] == 0
    # Linux allows deleting open files, so check for the Windows regression here.
    try:
        c.execute("SELECT 1")
    except sqlite3.ProgrammingError:
        pass
    else:
        raise AssertionError("Database connection remained open after leaving db()")
    with app.app.test_request_context():
        for fmt in ["pdf", "xlsx"]:
            data = app.export(fmt, "Attendance", ["Date", "Status"], []).response
            raw = b"".join(data)
            if fmt == "pdf":
                assert raw.startswith(b"%PDF")
            else:
                assert app.load_workbook(BytesIO(raw)).active["A1"].value == "Date"

print("Empty setup, CSRF rejection, exports, time zone and database cleanup passed")
