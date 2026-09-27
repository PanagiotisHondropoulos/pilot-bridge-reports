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
     The organisations that set the control limits, the responsible
     persons and their roles.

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
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Twips


FRAMEWORK_TITLE = "Πλαίσιο ερμηνείας αποτελεσμάτων και ορίων παρακολούθησης"
CONTRIBUTORS_TITLE = "Συντελεστές"

# The six organisations named in the Συντελεστές table, with the
# responsible person and their role. The list is the same for every
# bridge and is not derived from any data source, so it is transcribed
# rather than looked up.
CONTRIBUTORS = [
    ("Νέστωρ Τεχνική", "Βλάχος Νέστωρ", "Μελετητής"),
    ("Level A-Αναστάσιος Κατσαρός", "Κατσαρός Αναστάσιος", "Μελετητής"),
    ("Denco Structural Engineering", "Παναγιωτάκος Τηλέμαχος",
     "Επιστημονικός Σύμβουλος"),
    ("Insight Σύμβουλοι Μηχανικοί", "Φραγκιαδάκης Μιχαήλ", "Επιστημονικός Σύμβουλος"),
    ("Λιόντος & Συνεργάτες", "Λιόντος Κωνσταντίνος", "Μελετητής"),
    ("Technika", "Σπυράκος Κωνσταντίνος", "Μελετητής"),
]

CONTRIBUTORS_TABLE_HEADER = ("Α/Α", "Επωνυμία", "Ονοματεπώνυμο", "Ρόλος")

# Column widths for that table, in twips, exactly as the reviewer of
# TQR-ΚΡ-017-ΠΛΕ set them in Word ("New column width"): the four columns came
# out of add_table as equal quarters (2256 twips each), which left Α/Α far too
# wide and wrapped the longer organisation names. The reviewer's own numbers
# are kept rather than a re-derivation of them, and they still sum to the
# 9016 twips (15.9 cm) of usable page width.
CONTRIBUTORS_COLUMN_WIDTHS_TWIPS = (846, 2723, 2723, 2724)

FRAMEWORK_PARAGRAPHS = [
    "Το εγκατεστημένο Σύστημα Δομικής Παρακολούθησης (Structural Health "
    "Monitoring – SHM) αποτελεί σύστημα υποστηρικτικής παρακολούθησης της "
    "συμπεριφοράς της γέφυρας μέσω της συλλογής, καταγραφής και "
    "αυτοματοποιημένης επεξεργασίας δεδομένων από τους εγκατεστημένους "
    "αισθητήρες και αποτυπώνει τεχνική αξιολόγηση βάσει των δεδομένων, "
    "μετρήσεων και ενδείξεων που συλλέχθηκαν μέσω του Συστήματος κατά τη "
    "συγκεκριμένη περίοδο αναφοράς, σε συνδυασμό με τις διαθέσιμες τιμές "
    "αναφοράς, τις παραμέτρους και τα κριτήρια αξιολόγησης που έχουν "
    "ενσωματωθεί στο Σύστημα και τις λοιπές πληροφορίες που ήταν "
    "διαθέσιμες κατά τον χρόνο σύνταξής της. Τα αποτελέσματα του "
    "Συστήματος, συμπεριλαμβανομένων των επιμέρους δεικτών, ειδοποιήσεων "
    "και συναγερμών, παρέχουν τεχνική πληροφόρηση προς αξιολόγηση και δεν "
    "συνιστούν αυτοτελή πιστοποίηση της στατικής ή δομικής επάρκειας, της "
    "φέρουσας ικανότητας ή της ασφάλειας της γέφυρας.",

    "Η παρούσα αναφορά, καθώς και τα αποτελέσματα, οι δείκτες, οι "
    "ειδοποιήσεις και οι συναγερμοί του Συστήματος, δεν συνιστούν και δεν "
    "πρέπει να ερμηνεύονται ως πιστοποίηση ή εγγύηση της στατικής ή "
    "δομικής επάρκειας, της φέρουσας ικανότητας, της ασφάλειας ή της "
    "καταλληλότητας προς χρήση της γέφυρας, ούτε ως μελέτη στατικής "
    "επάρκειας, πραγματογνωμοσύνη, συνολική επιθεώρηση ή πλήρης δομική "
    "αξιολόγηση της κατασκευής. Ομοίως, δεν παρέχουν διαβεβαίωση ως προς "
    "τη μελλοντική κατάσταση, συμπεριφορά ή απόδοση της κατασκευής ούτε "
    "ως προς την απουσία υφιστάμενων ή μελλοντικών βλαβών, φθορών, "
    "αστοχιών ή άλλων καταστάσεων οι οποίες δεν είναι δυνατόν, λόγω της "
    "φύσης, της θέσης, της έκτασης ή των τεχνικών χαρακτηριστικών τους, "
    "να ανιχνευθούν μέσω του εγκατεστημένου Συστήματος.",

    "Τα όρια παρακολούθησης, οι τιμές αναφοράς και οι κανόνες "
    "ενεργοποίησης των σχετικών ειδοποιήσεων και συναγερμών έχουν "
    "καθοριστεί από τον Ανάδοχο βάσει των τεχνικών στοιχείων που ήταν "
    "διαθέσιμα κατά τον χρόνο σχεδιασμού και παραμετροποίησης του "
    "Συστήματος, των διαθέσιμων μελετών και σχεδίων, των αποτελεσμάτων "
    "υπολογιστικών ή αναλυτικών εκτιμήσεων, των δεδομένων παρακολούθησης "
    "και, όπου απαιτήθηκε, εύλογων τεχνικών παραδοχών.",

    "Οι παραδοχές αυτές δύνανται να αφορούν, μεταξύ άλλων, τη γεωμετρία "
    "και τα χαρακτηριστικά του φορέα, τις ιδιότητες των υλικών, την "
    "ποσότητα και διάταξη του οπλισμού, τις συνθήκες στήριξης, τα φορτία "
    "και την υφιστάμενη κατάσταση της κατασκευής, στον βαθμό που τα "
    "αντίστοιχα στοιχεία δεν ήταν διαθέσιμα ή δεν ήταν δυνατόν να "
    "επιβεβαιωθούν πλήρως στο πλαίσιο του αντικειμένου του Συστήματος. "
    "Ως εκ τούτου, τα καθορισμένα όρια αποτελούν εύλογες τεχνικές "
    "εκτιμήσεις για τους σκοπούς της παρακολούθησης και δεν πρέπει να "
    "θεωρούνται, εκτός εάν ρητά αναφέρεται διαφορετικά, ως πιστοποιημένα "
    "όρια αστοχίας, φέρουσας ικανότητας, ασφαλούς λειτουργίας ή δομικής "
    "επάρκειας της κατασκευής ούτε ισοδυναμούν με ανεξάρτητη επιβεβαίωση "
    "ή πιστοποίηση από τον Ανάδοχο των πραγματικών χαρακτηριστικών της "
    "κατασκευής.",

    "Η ενεργοποίηση ειδοποίησης ή συναγερμού σημαίνει ότι, σύμφωνα με τα "
    "δεδομένα που ήταν διαθέσιμα στο Σύστημα κατά τον συγκεκριμένο χρόνο, "
    "πληρώθηκε προκαθορισμένος κανόνας παρακολούθησης ή σημειώθηκε "
    "υπέρβαση καθορισμένου ορίου. Η ενεργοποίηση ειδοποίησης ή συναγερμού "
    "δεν συνιστά αφ' εαυτής διαπίστωση ή πιστοποίηση ύπαρξης βλάβης, "
    "αστοχίας ή επικίνδυνης κατάστασης. Μία τέτοια ένδειξη μπορεί να "
    "σχετίζεται τόσο με πραγματική μεταβολή της συμπεριφοράς του φορέα "
    "αλλά δύναται επίσης να οφείλεται ή να επηρεάζεται από "
    "περιβαλλοντικές ή λειτουργικές επιδράσεις, έκτακτες φορτίσεις, "
    "αποκλίσεις αισθητήρων ή βαθμονόμησης, μεταβολές της κατάστασης "
    "αναφοράς, ελλιπή ή μη αντιπροσωπευτικά δεδομένα, δυσλειτουργίες του "
    "εξοπλισμού ή άλλους παράγοντες που απαιτούν περαιτέρω τεχνική "
    "διερεύνηση. Ως εκ τούτου, τυχόν μεταγενέστερη διαπίστωση, κατόπιν "
    "πρόσθετης διερεύνησης ότι ένας συναγερμός δεν αντιστοιχούσε σε "
    "πραγματική δομική βλάβη δεν συνεπάγεται αφ' εαυτής εσφαλμένη ή "
    "πλημμελή λειτουργία του Συστήματος ή πλημμελή καθορισμό των ορίων, "
    "εφόσον ο συναγερμός παρήχθη σύμφωνα με την ισχύουσα παραμετροποίηση, "
    "τους καθορισμένους κανόνες και τα διαθέσιμα κατά τον χρόνο εκείνο "
    "δεδομένα.",

    "Αντίστοιχα, η μη ενεργοποίηση συναγερμού, η απουσία σημαντικής "
    "μεταβολής των παρακολουθούμενων μεγεθών ή η διατήρηση των σχετικών "
    "μετρήσεων εντός των καθορισμένων ορίων παρακολούθησης δεν συνιστά "
    "πιστοποίηση, διαβεβαίωση ή εγγύηση ότι η γέφυρα είναι απαλλαγμένη "
    "από βλάβες, φθορές ή άλλες καταστάσεις ή άλλους μηχανισμούς που "
    "δύνανται να επηρεάζουν τη δομική της επάρκεια, ιδίως στον βαθμό που "
    "οι σχετικές καταστάσεις δεν εμπίπτουν στις παραμέτρους που "
    "παρακολουθούνται ή δεν είναι τεχνικά ανιχνεύσιμες από το "
    "εγκατεστημένο Σύστημα.",

    "Τα αποτελέσματα της παρούσας αναφοράς αφορούν αποκλειστικά την "
    "περίοδο αναφοράς και τα δεδομένα και τις πληροφορίες που ήταν "
    "διαθέσιμα κατά τον χρόνο της αξιολόγησης. Δεν αποτελούν πρόβλεψη "
    "της μελλοντικής συμπεριφοράς της κατασκευής ούτε διαβεβαίωση ότι "
    "δεν δύναται να επέλθει μεταγενέστερα βλάβη, αστοχία, αιφνίδια "
    "μεταβολή ή άλλο περιστατικό, ιδίως συνεπεία μεταγενέστερων "
    "γεγονότων, έκτακτων φορτίσεων, ατυχημάτων, φυσικών φαινομένων, "
    "επεμβάσεων στην κατασκευή, προοδευτικής φθοράς ή άλλων παραγόντων "
    "που δεν υφίσταντο ή δεν ήταν δυνατόν να αποτυπωθούν στα διαθέσιμα "
    "κατά τον χρόνο σύνταξης της αναφοράς δεδομένα.",

    "Το Σύστημα παρακολουθεί αποκλειστικά τα φυσικά μεγέθη και τις "
    "θέσεις που καλύπτονται από τον εγκατεστημένο εξοπλισμό και, ως εκ "
    "τούτου, δεν είναι δυνατόν να ανιχνεύει κάθε πιθανή μορφή βλάβης ή "
    "αστοχίας της κατασκευής. Τα αποτελέσματά του εξαρτώνται επίσης από "
    "την ποιότητα και πληρότητα των διαθέσιμων δεδομένων, την ορθή "
    "λειτουργία και βαθμονόμηση των αισθητήρων, τη διαθεσιμότητα των "
    "υποσυστημάτων τροφοδοσίας, επικοινωνίας και αποθήκευσης και την "
    "εκάστοτε παραμετροποίηση των χρησιμοποιούμενων αλγορίθμων.",

    "Η αξιοπιστία και η πληρότητα των αποτελεσμάτων εξαρτώνται, μεταξύ "
    "άλλων, από την ποιότητα, πληρότητα, συνέχεια και "
    "αντιπροσωπευτικότητα των διαθέσιμων δεδομένων, την ορθή λειτουργία "
    "και βαθμονόμηση των αισθητήρων, τη διαθεσιμότητα και ορθή λειτουργία "
    "των υποσυστημάτων τροφοδοσίας, επικοινωνίας, μετάδοσης και "
    "αποθήκευσης δεδομένων και την εκάστοτε εφαρμοζόμενη παραμετροποίηση "
    "των χρησιμοποιούμενων αλγορίθμων. Τυχόν διακοπή, δυσλειτουργία, "
    "απώλεια δεδομένων ή άλλη τεχνική συνθήκη που επηρεάζει τα ανωτέρω "
    "δύναται αντιστοίχως να επηρεάσει τα παραγόμενα αποτελέσματα και "
    "πρέπει να λαμβάνεται υπόψη κατά την ερμηνεία τους.",

    "Κάθε συναγερμός, σημαντική μεταβολή ή άλλη ένδειξη που χρήζει "
    "διερεύνησης πρέπει να αξιολογείται από τον κατά περίπτωση αρμόδιο "
    "και κατάλληλα καταρτισμένο τεχνικό φορέα ή προσωπικό σύμφωνα με τις "
    "αρμοδιότητες και υποχρεώσεις που απορρέουν από το εφαρμοστέο "
    "νομοθετικό και συμβατικό πλαίσιο και, εφόσον κρίνεται αναγκαίο, να "
    "ακολουθείται από έλεγχο των πρωτογενών δεδομένων, έλεγχο της ορθής "
    "λειτουργίας των αισθητήρων, επιτόπια αυτοψία, πρόσθετους ελέγχους ή "
    "συνολική δομική αξιολόγηση. Οποιαδήποτε απόφαση σχετικά με την "
    "ασφάλεια της γέφυρας, τη συνέχιση ή τον περιορισμό της κυκλοφορίας, "
    "την ανάγκη επέμβασης ή τη λήψη άλλων μέτρων δεν πρέπει να "
    "λαμβάνεται αποκλειστικά βάσει ενός αυτοματοποιημένου δείκτη, μιας "
    "μέτρησης ή ενός συναγερμού του Συστήματος.",

    "Σε περίπτωση κατά την οποία μεταγενέστερα στοιχεία, επιθεωρήσεις, "
    "διερευνητικές εργασίες ή άλλες αξιόπιστες τεχνικές πληροφορίες "
    "καταδείξουν ότι ουσιώδη χαρακτηριστικά της πραγματικής κατασκευής "
    "διαφοροποιούνται από τα στοιχεία ή τις τεχνικές παραδοχές που "
    "χρησιμοποιήθηκαν για τον καθορισμό των ορίων παρακολούθησης, "
    "δύναται να απαιτηθεί η επανεξέταση των σχετικών ορίων και της "
    "παραμετροποίησης του Συστήματος, σύμφωνα με τις αρμοδιότητες και "
    "υποχρεώσεις που απορρέουν από το εφαρμοστέο συμβατικό πλαίσιο.",

    "Η λειτουργία του Συστήματος και η παρούσα τεχνική αξιολόγηση δεν "
    "υποκαθιστούν ούτε περιορίζουν τις κατά νόμο ή συμβατικά "
    "προβλεπόμενες αρμοδιότητες και υποχρεώσεις του κυρίου της γέφυρας, "
    "του φορέα λειτουργίας ή συντήρησης και των λοιπών αρμόδιων φορέων "
    "ως προς την επιθεώρηση, συντήρηση, αξιολόγηση της δομικής επάρκειας "
    "και λήψη των εκάστοτε αναγκαίων μέτρων προστασίας και ασφαλείας.",

    "Οι ανωτέρω επισημάνσεις αποτελούν αναπόσπαστο μέρος της παρούσας "
    "τεχνικής αναφοράς και προσδιορίζουν το τεχνικό και ερμηνευτικό "
    "πλαίσιο εντός του οποίου πρέπει να αξιολογούνται τα αποτελέσματα, "
    "οι δείκτες, οι ειδοποιήσεις, οι συναγερμοί και τα συμπεράσματά της. "
    "Δεν έχουν ως σκοπό ούτε δύνανται να ερμηνευθούν ως τροποποίηση του "
    "συμβατικού αντικειμένου ή των συμβατικών υποχρεώσεων των μερών, ως "
    "ανάληψη από τον Ανάδοχο υποχρεώσεων ή εγγυήσεων πέραν των ρητώς "
    "προβλεπομένων στο εφαρμοστέο συμβατικό πλαίσιο ή ως αποκλεισμός ή "
    "περιορισμός ευθύνης στον βαθμό κατά τον οποίο τέτοιος αποκλεισμός ή "
    "περιορισμός δεν επιτρέπεται από αναγκαστικού δικαίου διατάξεις ή "
    "από τους όρους της σχετικής σύμβασης.",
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

    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    _fix_column_widths(table, CONTRIBUTORS_COLUMN_WIDTHS_TWIPS)
    for cell, text in zip(table.rows[0].cells, CONTRIBUTORS_TABLE_HEADER):
        _cell(cell, text, bold=True, size=body_size, font_name=font_name)
    for i, (name, person, role) in enumerate(CONTRIBUTORS, start=1):
        cells = table.add_row().cells
        for cell, width in zip(cells, CONTRIBUTORS_COLUMN_WIDTHS_TWIPS):
            cell.width = Twips(width)
        _cell(cells[0], str(i), size=body_size, font_name=font_name)
        _cell(cells[1], name, size=body_size, font_name=font_name)
        _cell(cells[2], person, size=body_size, font_name=font_name)
        _cell(cells[3], role, size=body_size, font_name=font_name)

    if anchor is not None:
        # add_paragraph/add_table appended these at the end of the body;
        # move them, in order, to just before the anchor.
        for block in blocks:
            anchor._element.addprevious(block._element)
        anchor._element.addprevious(table._element)
        if page_break_anchor:
            anchor.paragraph_format.page_break_before = True

    return blocks + [table]


def _fix_column_widths(table, widths_twips) -> None:
    """Pin the column widths. Word ignores a cell width unless autofit is off
    and the width is set on every cell of the column, not just the first --
    and rows added later inherit nothing, so this runs again after each."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    if tblPr.find(qn("w:tblLayout")) is None:
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblPr.append(layout)
    for row in table.rows:
        for cell, width in zip(row.cells, widths_twips):
            cell.width = Twips(width)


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
