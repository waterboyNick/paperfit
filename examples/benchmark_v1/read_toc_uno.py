"""Optional Linux visual QA: read refreshed TOC from a read-only LO document."""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import uno
from com.sun.star.beans import PropertyValue


def prop(key,value):
    p=PropertyValue();p.Name=key;p.Value=value;return p


def read(path):
    with tempfile.TemporaryDirectory() as td:
        pipe='paperfit_toc_'+str(os.getpid())
        proc=subprocess.Popen(['soffice','-env:UserInstallation='+Path(td).as_uri(),'--headless','--norestore','--nodefault','--nofirststartwizard',f'--accept=pipe,name={pipe};urp;StarOffice.ComponentContext'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
        doc=None
        try:
            local=uno.getComponentContext();resolver=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
            for _ in range(50):
                try:ctx=resolver.resolve(f'uno:pipe,name={pipe};urp;StarOffice.ComponentContext');break
                except Exception:time.sleep(.1)
            else:raise RuntimeError('LibreOffice listener unavailable')
            desktop=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
            doc=desktop.loadComponentFromURL(Path(path).resolve().as_uri(),'_blank',0,(prop('Hidden',True),prop('ReadOnly',True),prop('UpdateDocMode',3)))
            indexes=doc.getDocumentIndexes()
            if indexes.getCount()!=1:raise ValueError('Expected one native index')
            idx=indexes.getByIndex(0);idx.update()
            return idx.getAnchor().getString()
        finally:
            if doc:doc.close(True)
            proc.terminate();proc.wait(timeout=10)


if __name__=='__main__':print(json.dumps(read(sys.argv[1]),ensure_ascii=False))
