cd ~/converter/test; rm -rf v; mkdir -p v/lo
(cd out; soffice --headless --convert-to pdf --outdir ../v/lo *.docx *.xlsx *.pptx >/dev/null 2>&1)
for f in report sales deck mail; do pdftoppm -r 60 -png out/$f.pdf v/ours-$f; [ -f in/lo/$f.pdf ] && pdftoppm -r 60 -png in/lo/$f.pdf v/ref-$f; done
