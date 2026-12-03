# Export to .docx

Exports the selected notes from the browser to a Word document. Tag hierarchy becomes heading hierarchy, and each note becomes a paragraph under its heading.

## Use-case
My study workflow has developed into creating a central document with all the material I want to import into Anki, writing the questions per factoid, then importing it all using Mass Add. This is the inverse tool to Mass Add, and fills the inverse role in my workflow; I found myself needing a centralised document so I can look at all the material I have ankified to see if it's comprehensive enough, and I didn't have this for any of my old notes. So now I'm going to find any holes in my knowledge in my old Anki cards, and this addon is going to help me do that.

## Use

1. Select notes in the browser, right-click, choose **Export selected to .docx…**
2. Pick a tag hierarchy, heading depth and ordering.
3. Choose fields to ignore, then which fields form the question (drag to reorder).
4. Choose merged or split output, the field delimiter and answer wrapper, then export.

Defaults and saved note type settings are in Tools > Add-ons > Config.

## Notes

- Image Occlusion notes are not supported and are excluded.
- Images are written as `(filename.ext)`; audio is removed.
- To re-import, use the Mass Add add-on and paste the paragraphs (merged mode works best).

## Changelog
### V1.0.0
- Initial release
