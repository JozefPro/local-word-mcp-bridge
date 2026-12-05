# Local Word MCP Bridge

Pair a saved Microsoft Word document with Codex through a local Office.js add-in. Start with reading the current selection. Pair in write mode when you want Codex to edit text, work with native Word tables, insert or adjust pictures, or update supported Word fields.

## Requirements

- macOS with a current desktop version of Microsoft Word, or Word for the web with an account that permits add-in sideloading.
- Node.js 22.16 or later. The bridge uses built-in Node modules and loads Office.js from Microsoft's CDN.
- A local Codex installation. The setup below uses the Codex CLI to register an MCP server for the same local account.

Use a disposable `.docx` for the first pairing, especially when testing writes.

## Set up on macOS

Clone the project into a short path in your home folder. The bridge uses a Unix socket, for which macOS limits path length.

```sh
cd "$HOME"
git clone https://github.com/JozefPro/local-word-mcp-bridge.git
cd local-word-mcp-bridge
```

Generate your own 60-day TLS certificate and private key for `localhost`. Run this block once from the clone. The commands create local files with permissions restricted to your account.

```sh
(
  set -eu
  umask 077
  mkdir -p run
  mkdir tls
  /usr/bin/openssl req -x509 -newkey rsa:2048 -nodes -days 60 \
    -subj '/CN=localhost' \
    -addext 'subjectAltName=DNS:localhost' \
    -addext 'basicConstraints=critical,CA:FALSE' \
    -addext 'keyUsage=critical,digitalSignature,keyEncipherment' \
    -addext 'extendedKeyUsage=serverAuth' \
    -keyout tls/localhost-key.pem -out tls/localhost.pem
  /usr/bin/openssl x509 -in tls/localhost.pem -noout -subject -dates -fingerprint -sha256
)
```

The next command changes your macOS user certificate trust settings. It trusts this specific certificate for TLS to `localhost`. macOS may ask you to authorize the change with your Mac login. Keep `tls/localhost-key.pem` private.

```sh
/usr/bin/security add-trusted-cert -r trustRoot -p ssl -s localhost \
  -k "$HOME/Library/Keychains/login.keychain-db" "$PWD/tls/localhost.pem"
```

Start the bridge and leave this Terminal window open during use.

```sh
(umask 077; node bridge.mjs serve)
```

In a second Terminal window, register the server with Codex. If you already have an MCP entry named `local_word_web`, use a different name or review the existing entry first.

```sh
cd "$HOME/local-word-mcp-bridge"
codex mcp add local_word_web -- "$(command -v node)" "$PWD/bridge.mjs" mcp
codex mcp get local_word_web
node bridge.mjs status
```

The equivalent entry in `~/.codex/config.toml` is below. Use the actual absolute paths returned by `command -v node` and `pwd`. Start a new Codex session after registering the server. If the desktop app is already open and keeps showing its previous tool list, quit and reopen it.

```toml
[mcp_servers.local_word_web]
command = "/opt/homebrew/bin/node"
args = ["/absolute/path/to/local-word-mcp-bridge/bridge.mjs", "mcp"]
```

## Load the Word add-in

Version 1.5.0 ships one manifest, [manifest-write.xml](manifest-write.xml). Word shows it as **Bridge v1.5.0**. Its Word permission is `ReadWriteDocument`. The bridge grants document-wide access for a pairing only when you use `--allow-write`. A pairing without this flag exposes identity and the current selection.

**Word for Mac.** Copy the manifest into Word's development add-in folder, restart Word and open a saved document. Choose **Home → Add-ins → Developer Add-ins → Bridge v1.5.0**. When upgrading, move your older Local Word Bridge XML manifests out of the `wef` folder before copying this one. [Microsoft's Mac sideloading guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

```sh
word_wef="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
mkdir -p "$word_wef"
cp -n manifest-write.xml "$word_wef/local-word-bridge-v1.5.0.xml"
```

**Word for the web.** In your signed-in Microsoft session, open a saved document and choose **Home → Add-ins → More Settings → Upload My Add-in**. Upload `manifest-write.xml`. Availability depends on your account and document mode. [Microsoft's web sideloading guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)

## Pair a document

Start the local server and open the add-in in a saved `.docx`. Choose **Copy Terminal command**, paste into Terminal and press Return. The pane fills in the current document title and the command requests editing access. For selection-only access, run the command without `--allow-write`.

```sh
node bridge.mjs pair "Disposable Test" --allow-write
```

Paste the one-time code from Terminal into the pane and choose **Pair this document**. The code lasts five minutes. Leave the pane open while working. A pairing ends after 30 minutes, after the pane stops responding, or when you disconnect.

```sh
node bridge.mjs status
node bridge.mjs disconnect
```

## Edit documents with Codex

- Search by literal text. Results include zero-based paragraph addresses and a short excerpt around the match. Ask for `context_characters: 0` when you only need the addresses.
- Use `word_read_section` with `heading: "LD2"` and `end_heading: "LD3"` to identify a real heading, the next boundary, and a revision. `word_replace_section` accepts that revision and ordered heading, paragraph, and table blocks. It preserves the bounding heading paragraphs and returns actual table and hyperlink values after reading the range back.
- Use `word_list_tables` and `word_read_table` for the table address, grid, merged areas, caption, and a revision. Add `include_format: true` to see direct Word formatting properties. Table reads return a cell window to limit context.
- Use `word_insert_table` with headers, rows, optional caption, and either a Word style ID (such as `TableGrid`) or an existing `template_table_index`. Use `word_update_table` or `word_resize_table` with the revision from `word_read_table`. Cell text updates can also check `expected_text`. Use the top-left address for a merged cell. Row and column deletions must preserve merges or encompass each affected merge completely.
- Table formatting includes widths in points, repeating headers, alternating bands, a total-row style flag, and direct cell alignment, color and font. Template insertion copies Word style, grid widths when compatible, and direct formatting from the sample cells. Rich cell objects and irregular grids are protected against unsafe text or structure changes.
- Use `word_add_table_caption` to add an automatic sequence caption above an existing table, and `word_insert_link` for a clickable link to a source. `word_update_reference_tables` supports separate `tables` and `figures` modes. Use `kind: "both", sequence_label: "Lentelė"` to refresh contents and matching caption lists. This refresh works on existing automatic lists. Captions, list refresh, and floating picture controls require compatible desktop APIs.
- Insert PNG or JPEG with `node bridge.mjs stage-image "/absolute/path/image.png"` and the resulting ID, then use the returned image address to resize, crop or caption it. This keeps the image bytes out of the model's tool arguments.

When Word reports an unconfirmed write, read back the affected range before trying again. For section and table edits, check the returned revision and use it for the next operation. Test on a disposable document before editing shared work. [Word API requirement sets](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/word/word-api-requirement-sets)

## Regression checks

Open `tests/structure.html` in a current browser. It exercises Word XML parsing and generation, merged cells, formatting, hyperlinks, section boundaries and stale revisions with a simulated Office host.

## Data and access

The bridge serves HTTPS on `127.0.0.1:38473` and communicates with Codex over a local Unix socket. It uses Word's add-in permissions on the paired document. It has no Microsoft Graph integration and uses no Microsoft account credentials. Microsoft hosts Office.js, and normal Word and OneDrive traffic still goes through Microsoft.

Tool results can include the document title, host, a document fingerprint, and text you request. Codex receives those results as part of the task. Use the selection-only manifest or narrow read windows when you need less document content in context. Pairing codes, tokens, and staged image data are held in memory.

## Stop or remove

Disconnect in the pane or run `node bridge.mjs disconnect`. Press **Control-C** in the server's Terminal window to stop the bridge. Run `codex mcp remove local_word_web` to remove its Codex registration. On Mac, remove the copied XML manifest from the `wef` folder and restart Word.

To remove the macOS user trust setting for this certificate, run the following command while the old certificate file is still present.

```sh
/usr/bin/security remove-trusted-cert "$PWD/tls/localhost.pem"
```

To renew an expired certificate, remove trust for the old certificate, stop the bridge, move the old `tls` directory to a private location, then repeat generation and trust with the new certificate. The private key stays local.
