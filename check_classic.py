from datetime import datetime,timedelta
from types import SimpleNamespace
from unittest.mock import MagicMock,patch
from classic_mail import read
import cases

now=datetime.now()
def items(*entries):
    result=MagicMock()
    result.GetFirst.return_value=entries[0]
    result.GetNext.side_effect=[*entries[1:],None]
    return result

# No Body attribute exists on these objects.
today=SimpleNamespace(Class=43,ReceivedTime=now,Subject="Latest")
older=SimpleNamespace(Class=43,ReceivedTime=now-timedelta(days=1),Subject="Yesterday")
box=items(SimpleNamespace(Class=53,ReceivedTime=now),today,older)
assert read(box)=="Latest"
box.Sort.assert_called_once_with("[ReceivedTime]",True)
assert "沒有" in read(items(older))
today.Body="MPD 驗證"
assert read(items(today),["mpd"])[0][1]=="Latest MPD 驗證"
with patch("classic_mail.inbox",return_value=[]),patch("cases.requests.get") as web:
    assert cases.messages("classic","MPD")==[]
    web.assert_not_called()
print("OK")
