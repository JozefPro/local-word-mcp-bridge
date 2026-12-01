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

| Manifest | Word add-in | Scope |
| --- | --- | --- |
| [manifest.xml](manifest.xml) | Local Word Bridge | Document identity and current selection |
| [manifest-write.xml](manifest-write.xml) | Local Word Bridge (Write) | Document-wide operations with an explicit write pairing |

**Word for Mac.** Copy the manifest you want to use into Word's development add-in folder. Restart Word, open a saved document, and select **Home → Add-ins → Developer Add-ins**. [Microsoft's Mac sideloading guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

```sh
word_wef="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
mkdir -p "$word_wef"
cp -n manifest.xml "$word_wef/local-word-bridge-read.xml"
# Optional write add-in
cp -n manifest-write.xml "$word_wef/local-word-bridge-write.xml"
```

**Word for the web.** In your signed-in Microsoft session, open a saved document and choose **Home → Add-ins → More Settings → Upload My Add-in**. Upload one of the XML manifests. Some organizational accounts or document modes hide sideloading. [Microsoft's web sideloading guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)

## Pair a document

For a selection-only pairing, open the read add-in. From the project folder run this command with the actual saved document title.

```sh
node bridge.mjs pair "Disposable Test"
```

For editing, open the **(Write)** add-in in a saved, editable `.docx` and request write access.

```sh
node bridge.mjs pair "Disposable Test" --allow-write
```

Enter the same title and the one-time code in the pane, then choose **Pair this document**. The code lasts five minutes. Leave the pane open while working. A pairing ends after 30 minutes, after the pane stops responding, or when you disconnect.

Select a few words and ask Codex to verify the paired document and return only the character count of the selection. In write mode, ask it to insert a small table into your disposable document and read back just that table.

```sh
node bridge.mjs status
node bridge.mjs disconnect
```

## What Codex can do

- Verify the paired document and read selected text or just its character count.
- With write pairing, search and edit text, format paragraphs and update selected text.
- Create native Word tables, read a cell window, change cell contents and formatting, and add or delete rows and columns. Tables with nonuniform grids are listed as metadata.
- Insert PNG or JPEG images and apply the supported sizing, crop and placement controls. If the image is saved locally, `node bridge.mjs stage-image "/absolute/path/image.png"` returns an ID for `word_add_image`. Share just that ID with Codex.
- Add numbered figure captions and cross-references, and refresh existing automatic contents and figure lists. These field operations and floating pictures need compatible Word desktop APIs.

The table commands use WordApi 1.3. The current table implementation was tested through MCP with a simulated Word pane. Desktop editing and web selection reading were exercised on earlier bridge versions. Host and account settings can affect feature availability. [Word API requirement sets](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/word/word-api-requirement-sets)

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
