## SCRIPT5022: DataCloneError

IE10 does not properly support Transferables.  Recommendation: do not enable transferable by default for IE. (see https://github.com/SheetJS/js-xlsx/issues/247)

## IE: Object doesn't support property or method 'slice'

Be sure to include the shim before loading xlsx.js (see https://github.com/SheetJS/js-xlsx/issues/244)

## Gmail API: "TypeError: f.substr is not a function"

Google uses a different base64 encoding.  You need to convert it back with a regexp like

```js
XLSX.read(attachment.replace(/_/g, "/").replace(/-/g, "+"), {type:'base64'})
```

See [#625](https://github.com/SheetJS/js-xlsx/issues/625) for a longer discussion.

## Error: Cannot read property '0' of undefined
That may happen because `FileReader.readAsText` method used instead of `FileReader.readAsArrayBuffer`. See "Browser drag-and-drop" example there https://github.com/SheetJS/sheetjs#parsing-workbooks for proper approach. See [#1534](https://github.com/SheetJS/sheetjs/issues/1534) for a longer discussion.

## I see broken characters / Parsed text looks wrong / Looks as invalid encoding returned
See previous answer for "Cannot read property '0' of undefined", may be caused by that.