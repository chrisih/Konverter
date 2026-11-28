"""Private per-conversion LibreOffice instance. No TCP listener or interactive prompts."""
import pathlib
import subprocess
import sys
import tempfile
import time
import uuid
import uno
import unohelper
from com.sun.star.task import XInteractionHandler


class RejectInteraction(unohelper.Base, XInteractionHandler):
    def handle(self, request):
        for continuation in request.getContinuations():
            abort = continuation.queryInterface(uno.getTypeByName("com.sun.star.task.XInteractionAbort"))
            if abort is not None:
                abort.select()
                return


def prop(name, value):
    result = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    result.Name = name
    result.Value = value
    return result


def convert(source, destination, kind):
    filters = {"pdf": "impress_pdf_Export", "pptx": "Impress MS PowerPoint 2007 XML", "ppt": "MS PowerPoint 97"}
    if kind not in filters:
        raise ValueError("Unsupported output format")
    with tempfile.TemporaryDirectory(prefix="konverter-office-") as profile:
        pipe = "konverter_" + uuid.uuid4().hex
        process = subprocess.Popen([
            "/usr/bin/soffice", "-env:UserInstallation=" + pathlib.Path(profile).as_uri(),
            "--headless", "--nologo", "--nodefault", "--norestore", "--nofirststartwizard",
            "--accept=pipe,name=" + pipe + ";urp;StarOffice.ComponentContext"
        ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        document = None
        desktop = None
        try:
            local = uno.getComponentContext()
            resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
            deadline = time.monotonic() + 20
            while True:
                try:
                    context = resolver.resolve("uno:pipe,name=" + pipe + ";urp;StarOffice.ComponentContext")
                    break
                except Exception:
                    if process.poll() is not None or time.monotonic() >= deadline:
                        raise RuntimeError("LibreOffice could not start")
                    time.sleep(0.1)
            desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
            document = desktop.loadComponentFromURL(pathlib.Path(source).resolve().as_uri(), "_blank", 0, (
                prop("Hidden", True), prop("ReadOnly", True),
                prop("MacroExecutionMode", uno.getConstantByName("com.sun.star.document.MacroExecMode.NEVER_EXECUTE")),
                prop("UpdateDocMode", uno.getConstantByName("com.sun.star.document.UpdateDocMode.NO_UPDATE")),
                prop("InteractionHandler", RejectInteraction()),
            ))
            if document is None or not document.supportsService("com.sun.star.presentation.PresentationDocument"):
                raise ValueError("No readable presentation")
            count = document.getDrawPages().getCount()
            if count < 1 or count > 1000:
                raise ValueError("Presentation must contain 1 to 1000 slides")
            options = [prop("FilterName", filters[kind]), prop("Overwrite", False)]
            if kind == "pdf":
                options.append(prop("FilterData", uno.Any("[]com.sun.star.beans.PropertyValue", (
                    prop("ExportHiddenSlides", True), prop("ExportNotesPages", False),
                    prop("ExportBookmarks", False), prop("UseLosslessCompression", True),
                ))))
            document.storeToURL(pathlib.Path(destination).resolve().as_uri(), tuple(options))
            print(count)
        finally:
            try:
                if document is not None:
                    document.dispose()
                if desktop is not None:
                    desktop.terminate()
            finally:
                try:
                    process.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    process.kill()
                    process.wait()


if __name__ == "__main__":
    convert(*sys.argv[1:])
