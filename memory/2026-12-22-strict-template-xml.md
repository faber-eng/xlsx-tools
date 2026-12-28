# Strict template XML and damaged entries

Date: 2026-12-21. Version 0.28.7. The Go port v0.18.2 has the same rules.

## Decision

- The template open (strict mode of `XmlScanner`) refuses what a namespace-aware XML 1.0 parser refuses. The fill then never copies such input into the output. The readers do not change.
- New refusals, all `BAD_XML`. A reference that is not one of the 5 named references or the number of a character that XML allows. This includes surrogate references, also as a pair. A `<` in an attribute value. `]]>` in text. `--` in a comment. A processing instruction target that is not an NCName, or `xml` in another case. An XML declaration that is not at offset 0 after an optional BOM, that is not valid, or that names an encoding other than UTF-8. A namespace declaration with `xmlns:p=""`, the prefix `xmlns`, `xml` bound to another URI, or another name bound to the `xml` or `xmlns` URI. Two attributes with the same expanded name. No white space between attributes. Name characters outside the name ranges of XML 1.0 Fifth Edition. Expat 2.6 uses the older tables and refuses some of these characters, for example U+3001, U+2070, U+FDF0 and U+10000. That difference is not a bug.
- The scanner decodes the references of a namespace URI before it compares the URI. This applies to the main namespace too.
- A numeric reference can have at most 6 hexadecimal or 7 decimal digits. XML allows more leading zeros. The corpus has none.
- The scanner removes a byte order mark that arrives in two reads. It starts at the first write that is not empty.

## Order of errors

- The first problem in byte order wins. Inside one attribute value and inside one text, a bad reference before a `<` or a `]]>` wins over it.
- Exception: the unbound prefix check and the expanded name check run at the end of the start tag. An error in an attribute value of the same tag wins over them.
- The check of an attribute name that is twice comes before the checks of its value.

## Damaged entries

- A damaged zip entry gives `BAD_ZIP`, whatever else is wrong in its data. After a content error, the consumer reads the rest of the entry (`preferDamage` in `entry-damage.ts`). A `BAD_ZIP` from the rest replaces the content error. Since 2026-12-28, a `LIMIT` error does not read the rest: a limit is there to stop the work. A damaged file that goes past a limit then gives `LIMIT` or `BAD_ZIP`, and the block size can decide which one.
- Any other end of the rest keeps the content error, also `LIMIT` from the declared size or the inflate budget.
- A damaged entry that no consumer read gives no error.
- When the caller stops (a break, `return()`, close), the rest is not read. The rest is also not read after errors that do not come from the content: `CLOSED`, `IO`, `BAD_ZIP`, `NOT_ZIP`, `ENCRYPTED`, `LIMIT`, and the template codes `MISSING_VALUE`, `AREA_ORDER` and `UNKNOWN_KEYS`.
- The consumers with the rule: `scanPart` (every part of the template open), the sheet rows of the reader and `scanEntry`. The fill reads only parts that the open read to their end, so the fill has no such case.
- A consumer of an entry uses `next()` and not `for await`. A `for await` loop calls `return()` when its body throws, and then the rest cannot be read.

## Evidence

- We ran expat (namespace mode) over the 7,005 readable XML parts of the 234 xlsx and xlsm corpus files. It refuses 4 parts: 2 corrupt files and 2 XML bombs. The open already refuses them.
- 6,847 parts start with a declaration (56 after a BOM). 6,733 say `UTF-8`, 111 say `utf-8`, 3 name no encoding. The other 158 parts start with an element or `<?mso-application?>`.
- The corpus has no long numeric reference, no surrogate reference, no `--` in a comment and no `xmlns:p=""`.
