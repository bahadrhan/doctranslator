# Word workflow verification

## Offline coverage

- 34 tests passed in unittest discovery, including the optional full DOCM run using a simulated translation client.
- 28 release checks passed. The test runner maps win32api and win32wnet to the installed pywin32 package.
- A hidden Tk window initialized with the default Word workflow and no glossary.
- The headless dry run selected five groups within a 215-character limit and made no translation requests.

## Live sample

The local German DOCM was sampled in British English and French. The initial 400-character sample per target revealed an ambiguous German verb after an inline icon. Translating that fragment in isolation incorrectly implied that continuous operation was discontinued. The revised workflow translated both halves together with an XML marker. The corrected English and French output describes continuous operation being selected or activated.

The corrected run selected 214 source characters per target including a marker. Its five groups covered a table, multiple runs, an inline graphic, a hyperlink, vertical formatting, field results and two headers. The nested text boxes held an identifier and date. Both were preserved. The two rounds together selected 1,228 source characters across both targets. No full document was sent for translation.

Each corrected output had 57 package parts. The main XML and two header parts changed. All 54 remaining parts matched the original byte for byte, including VBA, media and relationships.

## Microsoft Word check

Each file opened read-only with macros disabled. The following counts are from Microsoft Word on this computer.

| Metric | German source | English sample | French sample |
| --- | ---: | ---: | ---: |
| Pages | 219 | 219 | 219 |
| Paragraphs | 5,329 | 5,329 | 5,329 |
| Tables | 122 | 122 | 122 |
| Inline shapes | 636 | 636 | 636 |
| Floating shapes | 2 | 2 | 2 |
| Fields | 379 | 379 | 379 |

These checks cover the sampled documents. They do not establish full-document translation quality, pixel-level layout fidelity or macro behavior. Live samples and their JSON reports are local only under test_suite/samples/icons.
