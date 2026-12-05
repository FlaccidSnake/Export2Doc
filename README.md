# Export to .docx

Exports the selected notes from the browser to a Word document. Tag hierarchy becomes heading hierarchy, and each note becomes a paragraph under its heading.

## Use-case
My study workflow has developed into creating a central document with all the material I want to import into Anki, writing the questions per factoid, then importing it all using Mass Add. This is the inverse tool to Mass Add, and fills the inverse role in my workflow; I found myself needing a centralised document so I can look at all the material I have ankified to see if it's comprehensive enough, and I didn't have this for any of my old notes. So now I'm going to find any holes in my knowledge in my old Anki cards, and this addon is going to help me do that.

## Use

1. Select notes in the browser, right-click, choose Export selected to .docx…
2. Pick a tag hierarchy, heading depth and ordering. The top heading level uses Word's Title style, then Heading 1-9 (up to 10 levels).
3. In the field table, skip fields (✕), tick the question fields (Q), drag to reorder, and optionally set a wrapper, delimiter and formatting per field.
4. Choose merged or split output and whether to remove line breaks, then export. (The default delimiter is in the add-on config.)

Defaults and saved note type settings are in Tools > Add-ons > Config.

## Notes

- Headings are Cambria bold and body text is Calibri 10. A custom question and answer font can be set in the add-on config.
- Image Occlusion notes are not supported and are excluded.
- Images are written as (filename.ext); audio is removed.
- To re-import, use the Mass Add add-on and paste the paragraphs (merged mode works best).

## Changelog
### V1.0.0
- Initial release
### v1.1.0
- UI is more intuitive and efficient
- Added output font choices
- Improved field formatting options
### v1.2.0
- Implemented "word bank mode" for cloze cards where the cloze-deleted items can be displayed in a bank after the main text in split mode, as well as or instead of the full paragraph repeated with the blanks filled
#### v1.2.1
- Removed some redundant buttons
