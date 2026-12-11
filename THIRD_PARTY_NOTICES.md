# Third-party attribution

## Community behavior evaluated for 0.9.0

Focused search modes, author/year filtering and page-level retrieval were compared with
[gokmengokhan/endnote-mcp](https://github.com/gokmengokhan/endnote-mcp), v1.5.0,
commit `3285697ad8d327f01193f03fe9395b040479acc7` (AGPL-3.0-or-later).
DSH implements these behaviors independently in its existing registry and FTS index;
no source code or assets from that project are distributed in this bundle.
The citation-management skill from
[K-Dense-AI/scientific-agent-skills](https://github.com/K-Dense-AI/scientific-agent-skills),
commit `06ce43d059369d7e1d7c3dad9f9df57c120f9368` (MIT), was also executed as a comparison.
Its code is not bundled. Popularity and test limitations are recorded in the versioned
validation report; neither attribution implies endorsement.

## Existing native integration attribution

The native-job coordination and existing-layout style route selectively draw on
[felimet/endnote-for-word](https://github.com/felimet/endnote-for-word), version
1.6.0, commit `a7153dcbe084f9910264db765702c3d699e14781`.
The shared Windows mutex name enables same-session coordination. The style
adaptation changes only an existing native layout before the first CWYW macro.
Our persistent queue, interruption review and explicit library guards are separate
implementations. Upstream process-killing cleanup and layout-template creation are
not included. Attribution does not imply endorsement.

## Upstream MIT license

Copyright (c) 2026 Jia-Ming Zhou (Felimet)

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
