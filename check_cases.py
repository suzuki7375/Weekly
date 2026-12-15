from unittest.mock import patch, MagicMock
from tempfile import TemporaryDirectory
from pathlib import Path
import os
import cases
import openpyxl

with TemporaryDirectory() as tmp:
    os.environ["WEEKLY_HOME"]=tmp
    import knowledge as k
    folder=Path(tmp).parent
    with TemporaryDirectory() as source:
        book=openpyxl.Workbook()
        book.active.append(["Monitor photodiode","cross section","8D"])
        book.save(Path(source)/"report.xlsx")
        cfg={"docs":{},"roots":[source,source]}
        account=["person@example.org","test","test"]
        app=MagicMock()
        app.get_accounts.return_value=[]
        app.acquire_token_interactive.return_value={"access_token":"mock",
            "id_token_claims":{"preferred_username":account[0]}}
        response=MagicMock(status_code=200)
        response.json.return_value={"value":[{"subject":"MPD","receivedDateTime":"2025-01-01",
            "body":{"content":"MPD 切片"},"webLink":"https://example.org/message"}]}
        with patch("cases.client",return_value=app),patch("cases.requests.get",
                side_effect=[MagicMock(status_code=401),response]) as get:
            report=k.search(cfg,"MPD 切片",mail=account)
            assert "第 1 列" in report and "example.org/message" in report,report
            assert app.acquire_token_interactive.call_count==2
            assert get.call_args.kwargs["params"]["$search"]=='"mpd OR 切片"'
            get.reset_mock()
            k.search(cfg,"MPD")
            get.assert_not_called()
print("OK")
