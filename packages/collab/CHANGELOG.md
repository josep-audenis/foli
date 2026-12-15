# @folijs/collab

## 0.3.2

### Patch Changes

- Updated dependencies [6e68876]
  - @folijs/core@1.12.0

## 0.3.1

### Patch Changes

- Updated dependencies [2e119e5]
- Updated dependencies [d6f6577]
- Updated dependencies [1df4638]
- Updated dependencies [1b13ebc]
- Updated dependencies [4f6d814]
- Updated dependencies [8ea1509]
- Updated dependencies [471e4f1]
- Updated dependencies [ff283c4]
- Updated dependencies [fdc2c83]
- Updated dependencies [08cb8d2]
- Updated dependencies [18c157f]
- Updated dependencies [74a6b51]
- Updated dependencies [e9ce92d]
- Updated dependencies [d05201d]
- Updated dependencies [3ef225a]
- Updated dependencies [78031d1]
- Updated dependencies [5ba1a83]
- Updated dependencies [6da5720]
- Updated dependencies [1ee1aa3]
- Updated dependencies [666b553]
- Updated dependencies [5a26777]
- Updated dependencies [b32c3ec]
- Updated dependencies [fbac863]
- Updated dependencies [641afd6]
- Updated dependencies [4c3330a]
- Updated dependencies [9e77e19]
- Updated dependencies [42245fc]
- Updated dependencies [0cd96bf]
- Updated dependencies [357aa28]
- Updated dependencies [d7ecc0c]
- Updated dependencies [1c4d077]
- Updated dependencies [296ce70]
- Updated dependencies [ff57a9f]
- Updated dependencies [01d1aac]
- Updated dependencies [991270c]
- Updated dependencies [82dde28]
- Updated dependencies [efe548d]
- Updated dependencies [e43ea23]
- Updated dependencies [24384ca]
- Updated dependencies [2e9a39d]
- Updated dependencies [425ce04]
- Updated dependencies [8c2c325]
- Updated dependencies [ad79292]
- Updated dependencies [a038f56]
- Updated dependencies [11a20ae]
- Updated dependencies [5c65ab7]
- Updated dependencies [1302172]
- Updated dependencies
- Updated dependencies [27bd28e]
- Updated dependencies [7ad9aaf]
- Updated dependencies [6d244b4]
- Updated dependencies [78a067b]
- Updated dependencies [bc067cd]
- Updated dependencies [6e42cbc]
- Updated dependencies [45ddc97]
- Updated dependencies [2d77c89]
- Updated dependencies [d824bad]
- Updated dependencies [82d4b97]
- Updated dependencies [eb551a8]
- Updated dependencies [68e5205]
- Updated dependencies [d80857e]
- Updated dependencies [fc760e0]
- Updated dependencies [bf8ae2b]
- Updated dependencies [121745b]
- Updated dependencies [2701935]
- Updated dependencies [a254f86]
- Updated dependencies [2922452]
- Updated dependencies [6945bc6]
  - @folijs/core@1.11.0

## 0.3.0

### Minor Changes

- 2896964: `authorize(clientID, steps, doc)` gets the authority's document, so a server can let a
  comment-only user's comments through and refuse the rest with `onlyCommentSteps(doc, steps)`.

### Patch Changes

- Updated dependencies [bfe5241]
- Updated dependencies [2896964]
  - @folijs/core@1.10.0

## 0.2.2

### Patch Changes

- @folijs/core@1.9.0

## 0.2.1

### Patch Changes

- Updated dependencies [cbfe172]
  - @folijs/core@1.8.1

## 0.2.0

### Minor Changes

- 89c9f08: `createHub(authority)` and `connect(editor, options)`: the messages between an authority and its clients, and the client loop (one batch in flight, every broadcast checked against the editor's version, catching up after a gap or a `stale` refusal, presence sent and shown), so an app only carries JSON messages over its own transport. A `snapshot` message carries the client id it is for, and `onSnapshot` gets it.

### Patch Changes

- Updated dependencies [27ff32e]
- Updated dependencies [04bf62f]
  - @folijs/core@1.8.0

## 0.1.1

### Patch Changes

- Updated dependencies [aaae3e0]
- Updated dependencies [d4b4d41]
  - @folijs/core@1.7.0

## 0.1.0

### Minor Changes

- e8f2152: `@folijs/collab`, the authority of a shared document (22.8, ADR-0012): `createAuthority({ document, version?, package?, limits?, authorize?, extensions? })` with `receive(message, clientID?)` (the client id the app's connection authenticated; a message claiming another, or `AUTHORITY`, is refused; accepted with what to broadcast, or refused: `stale`, `malformed`, `invalid`, `too-large`, `unauthorized`, changing nothing), `stepsSince(version)` (the steps since, or a snapshot once the log is compacted), `snapshot()` (version, document, package) and `log` (restored with `options.log`). It restores Word's table rules concurrent edits break, as steps under `AUTHORITY`. It validates every step by applying it with `@folijs/core`. No transport, no storage.

### Patch Changes

- Updated dependencies [70f9683]
- Updated dependencies [74c437a]
- Updated dependencies [42fae0f]
- Updated dependencies [fdd1ea8]
- Updated dependencies [fb9277f]
- Updated dependencies [eb3818a]
  - @folijs/core@1.6.0
