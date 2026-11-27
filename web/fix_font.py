"""Docker build step: stop Gillius ADF from joining ae/oe/AE/OE into one letter
("Doe" -> "Dœ"). The font forces this with its 'rlig' (required ligatures) rule,
which can't be switched off from LibreOffice, so rename it to an optional style
set (ss20) that nothing turns on."""
import glob
from fontTools.ttLib import TTFont

files = glob.glob("/usr/share/fonts/**/Gillius*.otf", recursive=True)
assert files, "Gillius ADF fonts not found"
for path in files:
    font = TTFont(path)
    for rec in font["GSUB"].table.FeatureList.FeatureRecord:
        if rec.FeatureTag == "rlig":
            rec.FeatureTag = "ss20"  # 'rlig' is last in the list, so it stays sorted
    font.save(path)
    print("fixed", path)
