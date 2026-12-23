# @coolms/sheet-editor-angular

The CoolMS spreadsheet editor for Angular: a grid over an immutable sheet-document model, with cell formats, merges,
column and row sizing, formulas, and several sheets to a workbook.

## Install

```bash
npm install @coolms/sheet-editor-angular @coolms/ui-angular @coolms/core-angular @coolms/ui-client
```

Angular (`@angular/core`, `common`, `cdk`), NGXS, RxJS, `@coolms/core-angular`, `@coolms/ui-angular` and
`@coolms/ui-client` are peers; the supported ranges are declared in `package.json`.

`@coolms/document-engine` is an optional peer, used only for the font catalogue the cell font picker reads.

## Use

Register it as the handler for spreadsheet MIME types, and the file surfaces open it without knowing what a
spreadsheet is:

```ts
import { SheetEditorDialogComponent, SHEET_DOCUMENT_MIME } from '@coolms/sheet-editor-angular';

FileEditorRegistry.register(SHEET_DOCUMENT_MIME, { component: SheetEditorDialogComponent });
```

The document model is public too: reading a sheet or building one does not need a dialog.

```ts
import {
    parseSheetDocument, serialiseSheetDocument,
    withStyle, withMerge, withNumberFormat,
    parseRef, parseRange, rangeBetween,
} from '@coolms/sheet-editor-angular';
```

The model is immutable. Every change is a `with*` function that returns a new document rather than editing one in
place, so undo, change detection and "what changed" come from the data instead of from bookkeeping in the component.

The package also holds the formula engine and its parser, the formula helper, filtering, conditional formatting,
number formats, defined names, find and replace, and clipboard handling.

## Building it

```bash
npm --prefix ../core-angular run build
npm --prefix ../ui-angular run build
npm run build
```

Peers are consumed as built output, never as sources: a peer's sources compiled in would fall outside this package's
`rootDir` and ship a second copy of that peer to anyone installing both.

## Tests

This package has no test runner of its own: in this repository typecheck, lint and build guard it. Its spec files run
in the admin suite of [coolms/theme-admin](https://github.com/coolms/theme-admin), which compiles this package from
source, so a change here is tested there.

## Status

A pre-release: the shape is still moving and it carries no compatibility promise.

## Licence

MIT.
