from html import escape
from PyQt5.QtPrintSupport import QPrinter, QPrintDialog
from PyQt5.QtGui import QTextDocument
from PyQt5.QtWidgets import QDialog


# Seçilen tabloyu yazıcı penceresi üzerinden yazdırır.
def tablo_yazdir(parent, tablo, baslik):
    printer = QPrinter(QPrinter.HighResolution)
    printer.setDocName(baslik)
    dialog = QPrintDialog(printer, parent)
    if dialog.exec_() != QDialog.Accepted:
        return False

    basliklar = [tablo.horizontalHeaderItem(i).text() if tablo.horizontalHeaderItem(i) else "" for i in range(tablo.columnCount())]
    html = [
        "<html><head><meta charset='utf-8'><style>",
        "body{font-family:Arial;color:#172033;} h1{color:#183047;} table{border-collapse:collapse;width:100%;font-size:9pt;}",
        "th{background:#183047;color:white;padding:7px;} td{border:1px solid #cbd5e1;padding:6px;} ",
        "</style></head><body>",
        f"<h1>{escape(baslik)}</h1>",
        "<p>RAYAN AUTO SERVICE</p><table><thead><tr>",
    ]
    html.extend(f"<th>{escape(x)}</th>" for x in basliklar)
    html.append("</tr></thead><tbody>")
    for satir in range(tablo.rowCount()):
        html.append("<tr>")
        for sutun in range(tablo.columnCount()):
            oge = tablo.item(satir, sutun)
            html.append(f"<td>{escape(oge.text() if oge else '')}</td>")
        html.append("</tr>")
    html.append("</tbody></table></body></html>")
    belge = QTextDocument()
    belge.setHtml("".join(html))
    belge.print_(printer)
    return True
