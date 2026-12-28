# Find notes in WebDemo

Open **Notes** from the document library to find shared Markdown and plain-text
files you can read. If you have permission to create files, **New note** creates
a Markdown or plain-text file in the same library and opens it in the existing
Notes viewer. The viewer's **Back to library** link returns to the library.

- **Title or text** looks for a case-insensitive literal substring in the file
  name, including its extension, or the latest saved text.
- **Tag** filters by an entire hashtag, ignoring case. Type `#project-alpha` in
  either kind of note, at the beginning of the text or after whitespace.
  Tags use 1–32 ASCII letters, digits, underscores or hyphens and start with
  a letter or digit. The first eight distinct tags on each result are clickable.
  The filter checks the whole eligible note, including tags after those eight.
- **Backlinks** on a result searches Markdown notes for inline links such as
  `[Project plan](/notes/12345678-1234-1234-1234-123456789abc)`. Use **Markdown
  link** on a target result to copy this syntax. Use a label of 1–120 characters
  on one line, with no square brackets, and the exact `/notes/` path with a
  hyphenated GUID. When WebDemo runs under a path prefix, the copy control uses
  `../notes/<guid>` so the pasted link stays under that prefix when opened
  from a note. Both forms count as backlinks. Absolute
  URLs, link titles, fragments, query strings, images and reference-style
  links are outside this syntax. Discovery checks the literal saved source,
  including text inside code blocks.

Each request checks up to 16 catalog entries in path order, with up to 256 KiB
of UTF-8 text per readable note. Use **Check more files** to continue, even when
the current page is empty. The page link expires after one hour. If it expires
or the files move while you page, start over to search from the first group.
Large notes and notes with invalid UTF-8 or NUL characters can still match by
file name. Download large notes from the document library.

The page checks access to each note before reading its text and checks again
before using the read. The target of a backlink search also requires read
access. It displays file names and tags as escaped text and builds links from
authorized resource IDs. Native OneNote sections stay in the document library.
The search runs on request and does not store a separate index.
