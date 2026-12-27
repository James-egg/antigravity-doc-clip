# Third-Party Notices

`antigravity-doc-clip` bundles the following open-source browser SDK inside `ui/vendor/app-with-deps.js` (and inlines it into `ui/dist/app.html` via `ui/build.py`) so that the MCP App UI runs as a self-contained single HTML document under Antigravity's `default-src 'none'` Content Security Policy without requiring Node.js at install time.

---

## `@modelcontextprotocol/ext-apps`

- **Version**: `2.2.0`
- **Source Tarball**: `https://registry.npmjs.org/@modelcontextprotocol/ext-apps/-/ext-apps-2.2.0.tgz`
- **Extracted File**: `package/dist/src/app-with-deps.js` → `ui/vendor/app-with-deps.js`
- **SHA-256 (`ui/vendor/app-with-deps.js`)**: `be6f5bafeff83ef89d8722df37714f462e87704cd9ed9ea01e9cb289ae40b3f2`
- **Repository**: `https://github.com/modelcontextprotocol/ext-apps`
- **Update Script**: `uv run --no-project python ui/update_vendor.py --version 2.2.0`
- **License**: MIT

```text
MIT License

Copyright (c) Model Context Protocol Contributors

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```
