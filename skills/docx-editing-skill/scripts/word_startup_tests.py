"""Run in the skill environment. Only synthetic files in a private Word instance."""
from pathlib import Path
import tempfile
from unittest.mock import patch
from docx import Document
import live_word as x

def refuse(fn):
    try:
        fn()
    except RuntimeError:
        return
    raise AssertionError("Expected refusal")

def main():
    assert x.progress_limit("activation",True)==5
    assert x.progress_limit("preflight",False)==20
    assert x.progress_limit("activation",False)==60
    with patch.object(x.time,"monotonic",side_effect=[0,61]):
        x.call("DispatchEx",lambda:None)
    assert x.stalled.is_set()
    x.stalled.clear()  # test-only synthetic timeout
    with patch.object(x,"words",return_value={123}),patch.object(x,"dialogs",return_value=[]),patch.object(x,"roots",side_effect=[{}, {123:[1]}]),patch.object(x.win32gui,"IsWindowVisible",return_value=True),patch.object(x.win32gui,"IsWindowEnabled",return_value=True),patch.object(x.time,"sleep") as pause:
        x.wait_for_word_windows()
        pause.assert_called_once()
    with patch.object(x,"words",return_value={123}),patch.object(x,"dialogs",return_value=[]),patch.object(x,"roots",return_value={}),patch.object(x.time,"monotonic",side_effect=[0,31]):
        refuse(x.wait_for_word_windows)
    with tempfile.TemporaryDirectory() as tmp,x.lock(),x.private() as word:
        paths=[Path(tmp)/f"test{i}.docx" for i in range(4)]
        for p in paths:
            doc=Document()
            doc.add_paragraph("Leave this paragraph alone.")
            doc.save(p)
        docs=[x.open_copy(word,p,False) for p in paths]
        first=docs[0]
        hwnd=first.ActiveWindow.Hwnd
        initial=[x.signature(d) for d in docs]
        refuse(lambda:x.activate_window(first,paths[1],hwnd))
        refuse(lambda:x.activate_window(first,paths[0],hwnd+1))
        x.focused(docs[-1])
        for i in [0,2,1,3,3]:
            x.activate_window(docs[i],paths[i],docs[i].ActiveWindow.Hwnd)
            x.focused(docs[i])
        assert initial==[x.signature(d) for d in docs]
        first.Range(0,1).Text="X"
        refuse(lambda:x.activate_window(first,paths[0],hwnd))
        x.focused(docs[-1])
        for d in docs:
            d.Close(0)
    print("PASS startup limits, delayed readiness, four documents, wrong path/window, unsaved refusal and unchanged signatures")

if __name__=="__main__":
    main()
