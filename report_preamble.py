"""The two static chapters that open every bridge report.

This file is IDENTICAL in bimonthly-bridge-reports-main, Pilot, TER and
Monthly. Edit it in ONE place and copy it to the others; the Bimonthly
test suite (test_indicator_rules.py) checks the copies still match byte
for byte, so a change made in one project and not carried over fails
loudly rather than drifting silently.

WHAT IT IS

Two chapters, fixed for every bridge, every period and every report
kind, introduced at the review of TQR-ΚΡ-017-ΠΛΕ-2025-1 whose comments
both read "INSERT AS STATIC TEXT":

  1. Πλαίσιο ερμηνείας αποτελεσμάτων και ορίων παρακολούθησης
     How the report's results and limits are to be read -- the system is
     supporting monitoring rather than certification, its limits are
     reasoned technical estimates rather than certified failure
     thresholds, and an alarm is a monitoring rule having fired, not a
     finding of damage.

  2. Συντελεστές
     The organisations that set the control limits, and their roles.

Because the text is the same in all four report kinds, it lives here
once rather than being re-typed per project: it is legal/interpretive
framing where a divergence between two reports would be a defect, not a
variation.

WHY IT IS COPIED RATHER THAN IMPORTED

The four projects are separate repositories that are run independently
and are not installed as packages of one another, so there is no import
path between them. cover_page.py, thermal_compensation.py and
rms_event_detection.py are shared the same way; this follows that
established convention rather than inventing a second one.

USAGE

    import report_preamble
    report_preamble.insert_before(doc, anchor_paragraph)

`anchor_paragraph` is the paragraph the two chapters go in front of --
normally the report's first numbered chapter. Everything is inserted
before it, in order, and the anchor is given a page break so that
chapter starts on a fresh page. Pass `anchor=None` to append instead.

Chapter numbers are NOT baked into the text: `insert_before` takes
`start_number`, so a report whose preamble is chapters 1 and 2 asks for
1, and the caller renumbers its own chapters accordingly. `body_size`
matches whatever body size the surrounding report uses (10 pt in the
bimonthly and pilot reports, 11 in TER).
"""
from __future__ import annotations

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt


FRAMEWORK_TITLE = "Πλαίσιο ερμηνείας αποτελεσμάτων και ορίων παρακολούθησης"
CONTRIBUTORS_TITLE = "Συντελεστές"

# The seven organisations named in the Συντελεστές table, with their
# role. The list is the same for every bridge and is not derived from any
# data source, so it is transcribed rather than looked up.
CONTRIBUTORS = [
    ("Νέστωρ Τεχνική", "Μελετητής"),
    ("Level A-Αναστάσιος Κατσαρός", "Μελετητής"),
    ("Denco", "Επιστημονικός Σύμβουλος"),
    ("Insight Σύμβουλοι Μηχανικοί", "Επιστημονικός Σύμβουλος"),
    ("Λιόντος & Συνεργάτες", "Μελετητής"),
    ("Sustchem Τεχνική Συμβουλευτική", "Μελετητής"),
    ("Technika", "Μελετητής"),
]

CONTRIBUTORS_TABLE_HEADER = ("Α/Α", "Επωνυμία", "Ρόλος")

FRAMEWORK_PARAGRAPHS = [
    "Το εγκατεστημένο Σύστημα Δομικής Παρακολούθησης Πραγματικού Χρόνου "
    "(Real Time Structural Health Monitoring – RTSHM) αποτελεί σύστημα "
    "υποστηρικτικής παρακολούθησης της συμπεριφοράς της γέφυρας μέσω της "
    "συλλογής, καταγραφής και αυτοματοποιημένης επεξεργασίας δεδομένων από "
    "τους εγκατεστημένους αισθητήρες. Τα αποτελέσματα του Συστήματος, "
    "συμπεριλαμβανομένων των επιμέρους δεικτών, ειδοποιήσεων και συναγερμών, "
    "παρέχουν τεχνική πληροφόρηση προς αξιολόγηση και δεν συνιστούν αυτοτελή "
    "πιστοποίηση της στατικής ή δομικής επάρκειας, της φέρουσας ικανότητας ή "
    "της ασφάλειας της γέφυρας.",

    "Τα όρια παρακολούθησης, οι τιμές αναφοράς και οι κανόνες ενεργοποίησης "
    "των σχετικών ειδοποιήσεων και συναγερμών έχουν καθοριστεί από τον "
    "Ανάδοχο βάσει των τεχνικών στοιχείων που ήταν διαθέσιμα κατά τον χρόνο "
    "σχεδιασμού και παραμετροποίησης του Συστήματος, των διαθέσιμων μελετών "
    "και σχεδίων, των αποτελεσμάτων υπολογιστικών ή αναλυτικών εκτιμήσεων, "
    "των δεδομένων παρακολούθησης και, όπου απαιτήθηκε, εύλογων τεχνικών "
    "παραδοχών.",

    "Οι παραδοχές αυτές δύνανται να αφορούν, μεταξύ άλλων, τη γεωμετρία και "
    "τα χαρακτηριστικά του φορέα, τις ιδιότητες των υλικών, την ποσότητα και "
    "διάταξη του οπλισμού, τις συνθήκες στήριξης, τα φορτία και την "
    "υφιστάμενη κατάσταση της κατασκευής, στον βαθμό που τα αντίστοιχα "
    "στοιχεία δεν ήταν διαθέσιμα ή δεν ήταν δυνατόν να επιβεβαιωθούν πλήρως "
    "στο πλαίσιο του αντικειμένου του Συστήματος. Ως εκ τούτου, τα "
    "καθορισμένα όρια αποτελούν εύλογες τεχνικές εκτιμήσεις για τους σκοπούς "
    "της παρακολούθησης και δεν πρέπει να θεωρούνται, εκτός εάν ρητά "
    "αναφέρεται διαφορετικά, ως πιστοποιημένα όρια αστοχίας, φέρουσας "
    "ικανότητας, ασφαλούς λειτουργίας ή δομικής επάρκειας της κατασκευής.",

    "Η ενεργοποίηση ειδοποίησης ή συναγερμού σημαίνει ότι, σύμφωνα με τα "
    "δεδομένα που ήταν διαθέσιμα στο Σύστημα κατά τον συγκεκριμένο χρόνο, "
    "πληρώθηκε προκαθορισμένος κανόνας παρακολούθησης ή σημειώθηκε υπέρβαση "
    "καθορισμένου ορίου. Η ενεργοποίηση αυτή δεν συνιστά διαπίστωση βλάβης, "
    "αστοχίας ή επικίνδυνης κατάστασης. Μπορεί να σχετίζεται τόσο με "
    "πραγματική μεταβολή της συμπεριφοράς του φορέα όσο και με "
    "περιβαλλοντικές ή λειτουργικές επιδράσεις, έκτακτες φορτίσεις, "
    "αποκλίσεις αισθητήρων ή βαθμονόμησης, μεταβολές της κατάστασης "
    "αναφοράς, ελλιπή ή μη αντιπροσωπευτικά δεδομένα, δυσλειτουργίες του "
    "εξοπλισμού ή άλλους παράγοντες που απαιτούν περαιτέρω τεχνική "
    "διερεύνηση.",

    "Κατά συνέπεια, η μεταγενέστερη διαπίστωση ότι ένας συναγερμός δεν "
    "αντιστοιχούσε σε πραγματική δομική βλάβη δεν συνεπάγεται αφ’ εαυτής "
    "εσφαλμένη λειτουργία του Συστήματος ή πλημμελή καθορισμό των ορίων, "
    "εφόσον ο συναγερμός παρήχθη σύμφωνα με την ισχύουσα παραμετροποίηση, "
    "τους καθορισμένους κανόνες και τα διαθέσιμα κατά τον χρόνο εκείνο "
    "δεδομένα. Αντίστοιχα, η μη ενεργοποίηση συναγερμού ή η διατήρηση των "
    "μετρούμενων μεγεθών εντός των καθορισμένων ορίων παρακολούθησης δεν "
    "αποτελεί πιστοποίηση ή εγγύηση ότι η γέφυρα είναι απαλλαγμένη από "
    "βλάβες, φθορές ή άλλους μηχανισμούς που δύνανται να επηρεάζουν τη "
    "δομική της επάρκεια.",

    "Το Σύστημα παρακολουθεί αποκλειστικά τα φυσικά μεγέθη και τις θέσεις "
    "που καλύπτονται από τον εγκατεστημένο εξοπλισμό και, ως εκ τούτου, δεν "
    "είναι δυνατόν να ανιχνεύει κάθε πιθανή μορφή βλάβης ή αστοχίας της "
    "κατασκευής. Τα αποτελέσματά του εξαρτώνται επίσης από την ποιότητα και "
    "πληρότητα των διαθέσιμων δεδομένων, την ορθή λειτουργία και βαθμονόμηση "
    "των αισθητήρων, τη διαθεσιμότητα των υποσυστημάτων τροφοδοσίας, "
    "επικοινωνίας και αποθήκευσης και την εκάστοτε παραμετροποίηση των "
    "χρησιμοποιούμενων αλγορίθμων.",

    "Κάθε συναγερμός, σημαντική μεταβολή ή άλλη ένδειξη που χρήζει "
    "διερεύνησης πρέπει να αξιολογείται από αρμόδιο και κατάλληλα "
    "καταρτισμένο τεχνικό προσωπικό και, εφόσον κρίνεται αναγκαίο, να "
    "ακολουθείται από έλεγχο των πρωτογενών δεδομένων, έλεγχο της ορθής "
    "λειτουργίας των αισθητήρων, επιτόπια αυτοψία, πρόσθετους ελέγχους ή "
    "συνολική δομική αξιολόγηση. Οποιαδήποτε απόφαση σχετικά με την ασφάλεια "
    "της γέφυρας, τη συνέχιση ή τον περιορισμό της κυκλοφορίας, την ανάγκη "
    "επέμβασης ή τη λήψη άλλων μέτρων δεν πρέπει να λαμβάνεται αποκλειστικά "
    "βάσει ενός αυτοματοποιημένου δείκτη, μιας μέτρησης ή ενός συναγερμού "
    "του Συστήματος.",

    "Σε περίπτωση που μεταγενέστερα στοιχεία, επιθεωρήσεις, διερευνητικές "
    "εργασίες ή άλλες τεχνικές πληροφορίες καταδείξουν ότι ουσιώδη "
    "χαρακτηριστικά της πραγματικής κατασκευής διαφοροποιούνται από τα "
    "στοιχεία ή τις παραδοχές που χρησιμοποιήθηκαν για τον καθορισμό των "
    "ορίων παρακολούθησης, τα σχετικά όρια και η παραμετροποίηση του "
    "Συστήματος πρέπει να επανεξετάζονται και, όπου απαιτείται, να "
    "αναπροσαρμόζονται.",

    "Η λειτουργία του Συστήματος και η παρούσα τεχνική αξιολόγηση δεν "
    "υποκαθιστούν τις κατά νόμο ή συμβατικά προβλεπόμενες υποχρεώσεις του "
    "κυρίου της γέφυρας, του φορέα λειτουργίας ή συντήρησης και των λοιπών "
    "αρμόδιων φορέων ως προς την επιθεώρηση, συντήρηση, αξιολόγηση της "
    "δομικής επάρκειας και λήψη των αναγκαίων μέτρων ασφαλείας.",

    "Οι ανωτέρω επισημάνσεις προσδιορίζουν το τεχνικό πλαίσιο εντός του "
    "οποίου πρέπει να ερμηνεύονται τα αποτελέσματα της παρούσας έκθεσης και "
    "δεν τροποποιούν τις συμβατικές υποχρεώσεις των μερών ούτε περιορίζουν "
    "ευθύνη στον βαθμό που τέτοιος περιορισμός δεν επιτρέπεται από την "
    "εφαρμοστέα νομοθεσία ή τους όρους της σχετικής σύμβασης.",
]

CONTRIBUTORS_PARAGRAPHS = [
    "Κατά το υπό αναφορά χρονικό διάστημα, η υλοποίηση των εργασιών του "
    "έργου «Έξυπνες Γέφυρες Περιφερειών» πραγματοποιήθηκε μέσω της "
    "συντονισμένης συνεργασίας των μελετητών και επιστημονικών συμβούλων, "
    "καθώς και των εξειδικευμένων στελεχών του Αναδόχου. Τα στοιχεία που "
    "παρουσιάζονται αποτυπώνουν τη συνεργασία όλων των εμπλεκόμενων φορέων "
    "και στελεχών σχετικά με τον σχεδιασμό, την παρακολούθηση των ορίων και "
    "δεικτών, καθώς και την προετοιμασία και ολοκλήρωση του παρόντος "
    "παραδοτέου. Συγκεκριμένα πραγματοποιήθηκε ο καθορισμός των ορίων "
    "ελέγχου (στάθμες επιτελεστικότητας) από τους παρακάτω μελετητές, μέσα "
    "από την εκπόνηση δευτεροβάθμιου ελέγχου σε συνδυασμό με κριτήρια "
    "ελέγχου που τέθηκαν από τους επιστημονικούς συμβούλους του έργου.",

    "Στον ακόλουθο πίνακα παρουσιάζονται οι βασικοί συντελεστές που "
    "συμμετείχαν στην υλοποίηση καθώς και οι αντίστοιχοι ρόλοι και "
    "αρμοδιότητές τους στο πλαίσιο των δράσεων που πραγματοποιήθηκαν.",
]


def heading_texts(start_number: int = 1) -> tuple[str, str]:
    """The two chapter headings, numbered from `start_number`.

    Returned rather than stored as constants because the chapter numbers
    depend on where the preamble sits in each report, and every project
    writes its chapter number into the heading text.
    """
    return (f"{start_number}. {FRAMEWORK_TITLE}",
            f"{start_number + 1}. {CONTRIBUTORS_TITLE}")


def insert_before(doc, anchor=None, *, start_number: int = 1,
                  heading_level: int = 1, body_size: int = 10,
                  font_name: str = "Arial", page_break_anchor: bool = True):
    """Write both chapters into `doc`, in front of paragraph `anchor`.

    Parameters
    ----------
    doc : docx.Document
    anchor : docx.text.paragraph.Paragraph or None
        The paragraph the preamble goes before -- normally the report's
        first numbered chapter heading. When None, the chapters are
        appended at the end of the document instead, which is what a
        report that builds itself strictly front-to-back wants.
    start_number : int
        Chapter number of «Πλαίσιο ερμηνείας»; Συντελεστές takes the
        next one.
    heading_level : int
        1 in the bimonthly and TER reports, 2 in Monthly, whose
        top-level chapters are Heading 2.
    body_size : int
        Body text size in points, to match the surrounding report.
    page_break_anchor : bool
        Give the anchor a page break so the chapter after the preamble
        starts on a fresh page. Set on the anchor rather than emitted as
        a trailing empty paragraph, which would leave a stray blank line
        at the foot of the Συντελεστές page. Ignored when anchor is None.

    Returns
    -------
    list
        The paragraphs and the table that were added, in document order.
    """
    framework_heading, contributors_heading = heading_texts(start_number)

    def body(text):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.font.name = font_name
        run.font.size = Pt(body_size)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        return p

    def heading(text):
        h = doc.add_paragraph(text, style=f"Heading {heading_level}")
        if h.runs:
            h.runs[0].bold = True
        return h

    blocks = [heading(framework_heading)]
    blocks += [body(t) for t in FRAMEWORK_PARAGRAPHS]
    blocks.append(heading(contributors_heading))
    blocks += [body(t) for t in CONTRIBUTORS_PARAGRAPHS]

    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for cell, text in zip(table.rows[0].cells, CONTRIBUTORS_TABLE_HEADER):
        _cell(cell, text, bold=True, size=body_size, font_name=font_name)
    for i, (name, role) in enumerate(CONTRIBUTORS, start=1):
        cells = table.add_row().cells
        _cell(cells[0], str(i), size=body_size, font_name=font_name)
        _cell(cells[1], name, size=body_size, font_name=font_name)
        _cell(cells[2], role, size=body_size, font_name=font_name)

    if anchor is not None:
        # add_paragraph/add_table appended these at the end of the body;
        # move them, in order, to just before the anchor.
        for block in blocks:
            anchor._element.addprevious(block._element)
        anchor._element.addprevious(table._element)
        if page_break_anchor:
            anchor.paragraph_format.page_break_before = True

    return blocks + [table]


def _cell(cell, text, *, bold: bool = False, size: int = 10,
          font_name: str = "Arial"):
    """Set one table cell's text, centred, at the given size."""
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = bold
    run.font.name = font_name
    run.font.size = Pt(size)
