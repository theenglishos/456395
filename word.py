"""Read content.docx into the same plain text that content.md uses. Text is never edited."""
import sys

from docx import Document
from docx.oxml.ns import qn

def _numbered(p):
    """True if Word draws an automatic number or bullet for this paragraph."""
    pr = p._p.pPr
    num = pr.numPr if pr is not None else None
    style = p.style
    while num is None and style is not None:
        spr = style.element.pPr
        num = spr.numPr if spr is not None else None
        style = style.base_style
    return num is not None and num.numId is not None and num.numId.val != 0

def read(path="content.docx"):
    doc = Document(path)
    body = doc.element.body
    # things that would silently go missing: stop instead
    for tag, name in (("w:tbl", "ဇယား"), ("w:footnoteReference", "အောက်ခြေမှတ်စု"),
                      ("w:endnoteReference", "နိဂုံးမှတ်စု"), ("w:txbxContent", "Text box"),
                      ("w:ins", "Track Changes (Accept All လုပ်ပါ)"), ("w:del", "Track Changes (Accept All လုပ်ပါ)"),
                      ("w:sdt", "Content control / Word ၏ အလိုအလျောက်မာတိကာ"), ("w:sym", "Insert Symbol စာလုံး")):
        if next(body.iter(qn(tag)), None) is not None:
            sys.exit(f"content.docx တွင် {name} ပါနေသဖြင့် ရပ်လိုက်ပါသည် (စာ ကျန်ခဲ့နိုင်ပါသည်)")
    out = []
    for p in doc.paragraphs:
        text = p.text
        if not text.strip():
            continue
        if _numbered(p):
            sys.exit("အလိုအလျောက် နံပါတ်/bullet တွေ့ပါသည်။ လက်ဖြင့်ရိုက်ထားသော စာသားအဖြစ် ပြောင်းပါ: " + text[:60])
        style = p.style.name
        if style == "Title":
            out.append("# " + " ".join(text.split("\n")))
        elif style == "Heading 1":
            out.append("## " + " ".join(text.split("\n")))
        else:
            out.extend(text.split("\n"))
    return "\n".join(out)
