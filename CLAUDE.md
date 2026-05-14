# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a static, no-build client-side web application that renders Microsoft Outlook tasks as a Kanban board. It is designed to be set as the home page of an Outlook folder (right-click → Properties). There is no package manager, no build step, no test runner, and no server — development is purely editing HTML/JS files and opening them in a browser (or Outlook itself).

## Architecture

There are two independent implementations in the repo:

| File | Approach | Runtime |
|---|---|---|
| `index.html` | AngularJS 1.x + `window.external.OutlookApplication` | IE7 (Outlook 2010's embedded IE) |
| `today.html` | Pure ActiveX `<OBJECT>` tags with Outlook's `ViewCtlFolder` control | Internet Explorer with Outlook COM objects |

### `index.html` (AngularJS approach)

Script load order matters — dependencies must appear before consumers:

```
application.js          → declares & configures the 'todoApp' Angular module (SCE disabled for IE7)
services/todo.service.js   → 'todoService': reads tasks via window.external.OutlookApplication (MAPI)
services/logging.service.js → 'loggingService': appends error messages to $rootScope.logs
controllers/todo.controller.js → 'TodoCtrl': calls todoService.readAll($scope) on init
```

Data flow: `TodoCtrl.init()` → `todoService.readAll($scope)` → iterates Outlook MAPI `inbox.Items` (folder 13, up to 200 items, sorted by Importance descending) → splits items into `$scope.open` / `$scope.inProgress` / `$scope.done` by `item.Status` (0/1/2). If `window.external.OutlookApplication` is absent, sets `$scope.outsideOfOutlook = true` and hides the board.

Task object shape:
```js
{ text: item.Subject, status: item.Status, priority: item.Importance, notes: item.Notes }
```

Priority `2` renders a `!` prefix in the Open column. All lists support Angular `filter:search` from a single search input.

### `today.html` (ActiveX approach)

Uses IE-only `<OBJECT classid=CLSID:0006F063-...>` (`ViewCtlFolder`) elements that bind directly to named Outlook MAPI folders. Folders expected: `Tasks/Open`, `Tasks/InProgress`, `Tasks/Done`, `Tasks/WaitingFor`, `Tasks/SomeDayMaybe`, `To-Do List`, `Tasks` (backlog). No JavaScript logic — purely declarative HTML.

## Key Constraints

- **IE7 compatibility** is the hard ceiling for `index.html`. AngularJS is pinned below 1.3 (`lib/angular.min.js`). Do not introduce ES5+ syntax, `let`/`const`, arrow functions, or any feature not available in IE7.
- `application.js` disables AngularJS's SCE (`$sceProvider.enabled(false)`) specifically to support IE7 — do not remove this.
- All libraries (`jquery`, `angular`, `json3`) are vendored in `lib/`. Do not replace them with CDN links or npm packages.
- The item iteration loop in `todo.service.js` uses 1-based indexing (`i = 1`) because Outlook COM collections are 1-indexed.
- The hard cap of 200 items prevents hangs when iterating large mailboxes via COM.
