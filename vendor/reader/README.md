The shared reader, editor client and player files come from [eXeLearning #55 at d7d78d97f](https://github.com/ateeducacion/exelearning/tree/d7d78d97f03a555b5cc7aa2d1bc00a68ec42b091/public/app) (AGPL-3.0).
Copy `embedding/EmbeddingClient.js`, `embedding/package-reader.min.js`, the two runtime scripts and `verify.mjs` in `common/exe_external_media/dist/` together. Regenerate `SHA256SUMS` from that eXeLearning revision. CI checks all five files with `sha256sum --check SHA256SUMS`.

Use `make check-editor` with the matching static editor to verify the client, the reader and the media build. Legacy v4.0.6 supports native saving. Confirming revisions and isolating unsaved previews require the newer editor.
