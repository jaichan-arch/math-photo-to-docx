---
name: math-photo-to-docx
description: Convert a photo, screenshot or handwritten maths page (HEIC, JPG, PNG) into a Word .docx of native equations for BrailleSense 6.
---

# Maths photo or handwriting to BrailleSense-ready .docx

Use this when the user supplies a picture of maths (printed textbook page, worksheet, handwritten working, or a screenshot) and wants it as a Word file that a blind user can read and solve on BrailleSense 6. Output is a .docx with native Word equations (OMML), set out the way a professional braille transcriber sets out a maths test.

## Layout (from the transcriber's reference copy)

Follow this layout on every job. The generator applies the styling; the spec has to supply the structure.

- **Headings are real Word heading styles**, so the reader can jump between them: Heading 1 for the document title, Heading 2 for each section, Heading 3 for each question. Do not fake a heading with bold. If the page has no printed title or sections, leave those levels out rather than inventing them.
- **Marks go on the heading line**, never on a line of their own after the question: `Question 2 (1+1+1+2 = 5 marks)`, `Section 1 (8 marks)`. If the page prints marks beside each part instead, keep them at the end of that part's line.
- **Part labels are `a.`, `b.`, `c.`**, whatever the page uses (`(a)`, `a)`). Use the same form when a note mentions a part. Multiple-choice options are `A.`, `B.`, `C.`, one per line.
- **Maths stays on the same line as its label or wording**: `a. 2/7 + 4/7` or `b. The missing number in the calculation is: □ ÷ 100 = 4.253`. Never centre it. When a long expression follows an instruction (`a. Simplify:`), put it on a new line inside the same paragraph, left aligned.
- **Fractions and mixed numbers inside a sentence are native equations too**, not `4/7` typed as text.
- **Tables become a list**, one row per paragraph: the row name and a colon, a line break, then the values separated by semicolons.
- **Closing lines** such as "End of Test" are centred. Everything else is left aligned body text.

The generator script `math2docx.py` sits next to this file. Copy both into a scratch folder before starting.

## Content rules (apply to every job)

- **Remove answer lines.** Transcribe the questions and the working the user needs to read, but leave out blank answer lines, dotted answer lines and empty answer boxes. Do not add them back.
- **Never build a Word table.** Tables are hard to read on a braille device. Write `[Table listed below]`, then list the rows (see Layout), naming each value by its column heading. Keep every row and value. Show a cell the student fills in as `_`, for example `Score _`. For options printed in columns, say so in the note (`[Table: the two columns of options for parts a. and b. are listed below.]`) and list them under their part.
- **Grids and diagrams get a placeholder.** A tic-tac-toe style grid, number grid, graph or diagram cannot be listed usefully. Put a placeholder paragraph in its place that tells the braille user what was left out and how to get it, for example: `[Grid omitted: ask the sender to describe it, or see the original photo.]`
- **PDF uploads.** Do not try to read a PDF. Reply that the user should take a photo of each page and upload those instead, then stop and wait for the photos.

## Workflow

1. **Locate the file.** Copy the upload to a scratch folder. Never edit the original.
2. **Convert HEIC to JPG if needed.** Use pillow-heif:
   ```python
   # pip install pillow-heif   (if missing)
   from pillow_heif import register_heif_opener
   from PIL import Image, ImageOps
   register_heif_opener()
   im = ImageOps.exif_transpose(Image.open('photo.heic')).convert('RGB')
   im.save('photo.jpg', quality=92)
   ```
3. **Optimise handwriting or print for reading.** Use flat-field correction, which evens out uneven lighting and shadows better than a global contrast boost (a plain contrast boost blew out the paper in testing). Requires `numpy` and `pillow`:
   ```python
   from PIL import Image, ImageOps, ImageFilter
   import numpy as np
   im = ImageOps.exif_transpose(Image.open(src)).convert('L')
   im = im.resize((im.width*3, im.height*3), Image.LANCZOS)
   bg = im.filter(ImageFilter.GaussianBlur(60))
   a = np.asarray(im).astype(float); b = np.asarray(bg).astype(float) + 1
   out = Image.fromarray(np.clip(a / b * 235, 0, 255).astype('uint8'))
   out = out.filter(ImageFilter.UnsharpMask(radius=1.5, percent=120, threshold=3))
   out = ImageOps.autocontrast(out, cutoff=0.5)
   out.save('optimised.png', optimize=True)
   ```
   View the result to check it. Deliver it as a file if the user asked for the cleaned image.
4. **Transcribe by eye, one spec per photo.** View each optimised image and write one spec file per photo (syntax below), keeping the same order, labels and signs as the page. Skip answer lines, list tables row by row, and replace any grid or diagram with the placeholder from the content rules. Move marks up to the question heading. Mark each photo's start with a `% Page N of M` comment line.
5. **Flag what you cannot see, in the file.** Do not stop to ask first. Mark each uncertain item on its own line with `? ` (for example, a trailing `= 1` cut off at the frame edge, a digit or letter that could be read two ways, or unsure bracket structure). These show up as `[Check: ...]` lines in the .docx so the user can correct them in one pass. Name the open checks in your reply.
6. **Combine pages if there are several photos.** Concatenate the spec files in page order into one `spec.txt`. The generator ignores `%` comment lines and warns if a heading appears twice, which catches a page pasted in twice.
7. **Build and check the .docx.** Run `python3 math2docx.py spec.txt out.docx`. The build runs its own check and exits non-zero on failure. The check confirms:
   - the number of equations matches the spec,
   - fractions and superscripts are complete,
   - the text in each equation, in order, matches the spec,
   - heading levels match the spec, and no question heading appears twice in a section,
   - pandoc can open the file and read the fractions back (when pandoc is installed).
   If the check fails, fix the spec and rebuild. Do not deliver a failing file. Read any `note` lines too: they point out fractions typed as plain text, which should normally be changed to maths.
8. **Validate the package** if a validator is available (for example, the docx skill's `validate.py`). LibreOffice does not render these equations, so visual checks are not possible in most environments. Say so, and ask the user to open the file in Word and on BrailleSense 6.
9. **Deliver** the .docx to the user.

## Spec syntax (one block per line)

- `% text` : comment, never printed (use for `% Page N of M` markers)
- `# text` : document title (Heading 1)
- `## text` : section (Heading 2)
- `### text` : question with its marks (Heading 3), e.g. `### Question 2 (1+1 = 2 marks)`
- `(a) expr`, `a) expr` or `a. expr` : all print as `a. ` followed by the maths on the same line. The line is treated as maths only if it has a symbol such as `=`, `+`, `-`, `×`, `÷`, `^` or `[` and no words. Otherwise it is printed as text.
- `` `expr` `` : maths inside a sentence, heading or table row. Needed whenever a line mixes words and maths.
- `text // expr` : text, then a line break, then the equation left aligned in the same paragraph. For long expressions after an instruction.
- `= expr` : left-aligned equation on its own paragraph. Only for maths with no label or wording to sit beside.
- `| row name | values` : one table row, printed as `row name: `, a line break, then the values and a full stop
- `> text` : centred line, for "End of Test"
- `? text` : a check for the user, printed as `[Check: text]`
- `text` : plain paragraph (question wording, explanations, and grid placeholders such as `[Grid omitted: ...]`)
- Inside expressions: `[num|den]` is a fraction and nests, `x^2` or `x^{10}` is a superscript, `×` is multiplication, `÷` is division. Everything else is upright text.
- Write multiplication as `×` where the page shows it or where juxtaposition could be misread. State the choice to the user.

Example spec:
```
% Page 1 of 1
# Year 8 Algebra Test
Writing time: 50 minutes.
[Table listed below]
| Section 1 | Questions 1-2; Marks 8; Score _
| Section 2 | Questions 3-9; Marks 20; Score _
## Section 1 (8 marks)
### Question 1 (1+1+2 = 4 marks)
Consider the fraction `[4|7]`. Answer the following.
a. An equivalent fraction would be `[8|14]`
b. x^{10}-3=7
c. Simplify: // [2x|3]-[3x|4]-[x-1|6]
### Question 2 (4 marks)
= ([(3x+y)×40z|25y])×5x+([4y^3|x]×5z)=1
? Is the trailing "= 1" cut off by the frame edge?
[Grid omitted: ask the sender to describe it, or see the original photo.]
> End of Test
```

## Checks before delivering

- Every equation in the photo appears once, in order, with its label.
- No answer lines, dotted lines or empty boxes remain in the output.
- The layout matches the Layout section: heading levels, marks on the question heading, `a.` labels, maths beside its wording.
- Every table is listed row by row with nothing dropped, and every grid or diagram is replaced by a placeholder.
- Every uncertain item appears as a `[Check: ...]` line and is named in the reply.
- The generator check passed (equation count, text order, no duplicate headings, pandoc round-trip where available).
- Signs and brackets match the page.
- Give the user the .docx and, if relevant, the cleaned image. Name any assumptions in one or two lines.
