cd ~/converter; node test/run.mjs lo/ | grep -v '^ok' ; rm -rf /tmp/k; mkdir -p /tmp/k; for t in docx xlsx pptx; do soffice --headless --convert-to pdf --outdir /tmp/k/$t test/out/*.$t >/dev/null 2>&1; done
cd /tmp/k; for t in docx xlsx pptx; do for f in $t/*.pdf; do pdftoppm -r 55 -png -l 3 $f $t-$(basename $f .pdf); done; /tmp/recon/v/bin/python ~/converter/test/sheet.py $t.jpg $t-*.png; done
