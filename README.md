* RUN

```bash
./slovlex-parser \
 --from '2025-07-01' \
 --to '2025-10-23' \
 --max-pages 5 \
 --perPage 50 \
 -o output.csv \
 --docx-template template.docx \
 --docx output.docx \
 --insecure \
 'https://www.slov-lex.sk/pripomienky/legislativne-procesy/SK/LP/2025/486/pripomienky/zobraz/'
```

