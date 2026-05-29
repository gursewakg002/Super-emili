# Educazione Finanziaria e Lavoro — Educazione Civica

Presentazione professionale per esame di quinta superiore.

## File prodotti

| File | Descrizione |
|------|-------------|
| `Educazione_Finanziaria_Lavoro_Educazione_Civica.pptx` | Presentazione completa (12 slide, 16:9) |
| `preview_slides/slide_01.png … slide_12.png` | Anteprime PNG di ogni slide |
| `create_ppt.py` | Script Python per rigenerare il PPT |
| `generate_previews.py` | Script Python per rigenerare le anteprime |

---

## Come rigenerare il PPT

```bash
# Installa le dipendenze (solo la prima volta)
pip install python-pptx Pillow

# Rigenera il file .pptx
python3 create_ppt.py

# Rigenera le anteprime PNG
python3 generate_previews.py
```

---

## Librerie utilizzate

| Libreria | Versione testata | Uso |
|----------|-----------------|-----|
| `python-pptx` | 1.0.x | Creazione e manipolazione del file .pptx |
| `Pillow` | 10.x | Rendering anteprime PNG |
| `lxml` | (dipendenza di python-pptx) | Manipolazione XML interno |

---

## Struttura delle slide

| N. | Titolo |
|----|--------|
| 1  | Copertina |
| 2  | Perché questo tema è importante |
| 3  | Educazione civica come filo conduttore |
| 4  | Il lavoro nella Costituzione italiana |
| 5  | Diritti e doveri del lavoratore |
| 6  | Educazione finanziaria di base |
| 7  | Dal primo stipendio alla gestione del denaro |
| 8  | Rischi economici per i giovani |
| 9  | Collegamenti interdisciplinari |
| 10 | Il futuro del lavoro |
| 11 | Europa, giovani e lavoro |
| 12 | Conclusione — Conoscere per scegliere |

---

## Come modificare testi, colori e immagini

### Modificare i testi
Apri `create_ppt.py` e individua la funzione della slide corrispondente
(es. `slide_04` per la slide 4). I testi sono passati come stringhe Python
ai parametri `text` o `bullets` delle funzioni helper.

### Modificare i colori
Modifica le costanti nella sezione **Palette** in cima al file:

```python
C_DARK_BLUE  = RGBColor(0x0F, 0x1F, 0x3D)   # Blu scuro sfondo/bande
C_BEIGE      = RGBColor(0xF5, 0xEF, 0xE6)   # Beige card
C_GOLD       = RGBColor(0xC9, 0xA4, 0x5C)   # Oro accenti
C_GRAY       = RGBColor(0x33, 0x33, 0x33)   # Testo grigio
C_WARM_WHITE = RGBColor(0xFF, 0xFD, 0xF8)   # Bianco caldo sfondo
```

### Modificare i font
Cerca `font_name=` nelle funzioni helper e sostituisci
`"Calibri"` / `"Calibri Light"` con il font desiderato.
I font devono essere installati sul sistema.

### Aggiungere immagini
Usa la funzione `slide.shapes.add_picture(img_path, x, y, w, h)`
dopo aver posizionato l'immagine entro i margini della slide.

---

## Griglia di layout

- **Dimensioni slide**: 13.33" × 7.5" (16:9 standard)
- **Margini**: 0.65" sinistra/destra, 0.4" alto
- **Zona titolo**: 0" – 1.15"
- **Zona contenuto**: 1.70" – 6.55"
- **Footer**: 6.68" – 7.5"

---

*Educazione Civica — Quinta Superiore*
