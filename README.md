# math-photo-to-docx

Turn a photo, screenshot or handwritten maths page into a Word (.docx) file of native, editable equations, laid out so a blind user can read and solve it on a BrailleSense 6.

The output uses real Word equations (OMML). The Claude version is laid out to match a reference copy edited by a professional braille transcriber; the ChatGPT version still uses the earlier, plainer layout.

## What's in this repo

| Folder | Version | Contents |
|---|---|---|
| `claude/` | Claude skill | `SKILL.md` (instructions) and `math2docx.py` (generator) |
| `chatgpt/maths-photo-to-docx/` | ChatGPT skill | `SKILL.md` (instructions), `scripts/math2docx.py` (generator), `agents/openai.yaml` (interface settings), `assets/icon.svg` |

## Claude version

### What you need

- Python 3.8 or newer. No extra packages are needed to build the .docx.
- For photo clean-up only: `pip install pillow-heif pillow numpy`
- Optional: [pandoc](https://pandoc.org), which enables an extra round-trip check.

### Layout

- Real Word headings: title, section, question. Marks sit on the question heading, for example `Question 2 (1+1+1+2 = 5 marks)`.
- Part labels are `a.`, `b.`, `c.`, with the maths on the same line. Nothing but the closing line is centred.
- Fractions inside sentences are native equations.
- Tables are listed row by row. Grids and diagrams get a placeholder.

### Using it

1. Put `SKILL.md` and `math2docx.py` where your Claude setup can load them (see the Claude skills documentation for your platform).
2. Upload a photo of each page. Photos work better than PDFs. Upload a PDF and the skill will ask you to send photos instead.
3. Claude transcribes the page into a plain-text spec and runs the generator:

   ```bash
   python3 math2docx.py spec.txt out.docx
   ```

4. The generator checks the file before it's delivered: equation count, fractions and superscripts complete, equation text in order, heading levels correct, no question heading repeated within a section, and a pandoc read-back if pandoc is installed.

### Running the generator on its own

If you already have a spec file, you can build the .docx without Claude:

```bash
python3 claude/math2docx.py spec.txt out.docx          # build and check
python3 claude/math2docx.py spec.txt out.docx --no-check  # build only
```

The spec format is described in `claude/SKILL.md`. A short example:

```
% Page 1 of 1
# Year 8 Algebra Test
## Section 1 (8 marks)
### Question 1 (1+1+2 = 4 marks)
Consider the fraction `[4|7]`. Answer the following.
a. An equivalent fraction would be `[8|14]`
b. x^{10}-3=7
c. Simplify: // [2x|3]-[3x|4]-[x-1|6]
? Is the trailing "= 1" cut off by the frame edge?
```

Specs written for the earlier version need small changes: use `##` and `###` for sections and questions, move marks onto the question heading, and put backticks around maths inside a sentence.

## ChatGPT version

The ChatGPT skill is in `chatgpt/maths-photo-to-docx/`. It follows the same workflow as the Claude version, with a few differences:

- It does not have the transcriber layout yet. Headings are bold text, labels stay as `(a)`, and tables are summarised in a placeholder.
- Its generator (`scripts/math2docx.py`) is a separate copy with its own spec format, so specs are not interchangeable with the Claude version. It also checks for empty fraction and superscript parts.
- It uses `□` for missing numbers in equations, and keeps simple fractions in prose as plain text (for example `4/7`).
- `agents/openai.yaml` holds the display name, icon and default prompt for the ChatGPT skill.

To use it, add the `maths-photo-to-docx` folder to your ChatGPT skill setup, then upload photos as you would for the Claude version. The generator is standard-library Python and runs the same way: `python3 scripts/math2docx.py spec.txt out.docx`.

## Limits and things to check

- **Transcription is by eye.** The AI reads the photo and writes the spec, so it can misread a digit or sign. Any uncertain item is marked `[Check: ...]` in the .docx so it can be fixed before the file goes to the user.
- **Not visually verified.** The checks confirm the file's structure and equation text, but LibreOffice does not render these equations, so nobody has seen the rendered page. Open the file in Word and on BrailleSense 6 before relying on it.
- **Grids and diagrams are not reproduced.** They are replaced with a placeholder explaining what was left out. No Word tables are built; the Claude version lists table rows as text.
- **Answer lines are removed** from the output.

## Privacy

Do not commit real student or personal photos, or the .docx files made from them. `.gitignore` excludes common image, PDF and Word output formats, but check `git status` before each commit.

## Licence

MIT. See [LICENSE](LICENSE).
