import os
import tempfile
from io import BytesIO
from pathlib import Path

with tempfile.TemporaryDirectory() as directory:
    os.environ["PDC_DB"] = str(Path(directory) / "empty.db")
    import app

    client = app.app.test_client()
    assert b"Create administrator" in client.get("/").data
    assert client.post("/", data={"op": "setup"}).status_code == 403
    assert client.post("/", data={"op": "freeze"}).status_code == 403
    with app.db() as c:
        for table in ["people", "audit"]:
            assert c.execute("select count(*) from " + table).fetchone()[0] == 0
    with app.app.test_request_context():
        for fmt in ["pdf", "xlsx"]:
            data = app.export(fmt, "Attendance", ["Date", "Status"], []).response
            raw = b"".join(data)
            if fmt == "pdf":
                assert raw.startswith(b"%PDF")
            else:
                assert app.load_workbook(BytesIO(raw)).active["A1"].value == "Date"
    print("Empty setup, CSRF rejection and export formats passed")
