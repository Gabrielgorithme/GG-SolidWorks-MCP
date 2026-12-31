# Moving files, external references

## Move parts to another folder (keep names, keep references)
1. Save the real changes, make the zip backup and test it.
2. Collect the files to move: `swApp.GetDocumentDependencies2(top, True, True, False)` (flat list name, path, name, path...) plus `ListExternalFileReferences()[0]` of every open document (catches the parents of derived parts).
3. `swApp.CloseAllDocuments(True)`.
4. For every SolidWorks file in the project tree, record its direct dependencies on closed files: `GetDocumentDependencies2(f, False, True, False)`. This gives the map of files that reference a moved path.
5. `shutil.move` each file, then `swApp.ReplaceReferencedDocument(referencingFile, oldPath, newPath)` for each pair (use the referencing file's NEW path if it moved too). This also updates derived and in-context references.
6. Reopen the top assembly and check every component path, external reference path and status, feature and mate errors, and transforms.

Python's `shutil` and `os` are not stopped by the server's write guard: check the target folder yourself.

## Reading external references
`external_refs(doc)`, or `ext.ListExternalFileReferences()`: a 9-tuple (model paths, component paths, feature, type, **status [4]**, reference entity, ...). Status 0 broken, 1 locked, 3 in-context, 4 out-of-context, 5 dangling.

## Stale in-context references
`cast(doc.Extension,"IModelDocExtension").BreakAllExternalFileReferences2(False)` keeps the geometry identical (check the volume with `body.GetMassProperties(1.0)[3]` and `GetBodyBox()`). The references stay listed with status 0 and no longer update.

## Same file name
SolidWorks can't open two documents with the same file name, and it takes a reference from a document already open before the one beside the file. To work on a copy, rename it (`copy_to_scratch` does) and close the original first.

## Closing windows
`swApp.CloseDoc(title)` on a document an open assembly uses closes only its window. Never close a document with unsaved changes I didn't make: `close_doc(d)` refuses by default. A file from an older SolidWorks counts as unsaved from the start: `save_state(d)`.
