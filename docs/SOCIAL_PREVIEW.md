# Social preview

The image GitHub shows when a link to the repository is shared.

| File | Content |
| --- | --- |
| `social-preview.svg` | Source, in the look of the owner's VBA-PROBABILITY-DISTRIBUTIONS preview: dark background, green-to-blue glow, a large title and a `VBA { }` badge. It holds the About description, the start of `CountMatches` in the house style (from the wiki's Before-and-after page), the checker's real result on that module (`0 error(s)`), and bars falling from its 20 warnings before formatting to 0. It has no third-party logos. |
| `social-preview.png` | 1280 x 640 PNG rendered from the SVG; the file uploaded in Settings |

## Render

From the repository root, with Node:

```text
npx playwright screenshot --viewport-size "1280,640" docs/social-preview.svg docs/social-preview.png
```

Without Node, with Microsoft Edge in Windows PowerShell:

```powershell
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
& $edge --headless --disable-gpu --hide-scrollbars --window-size=1280,640 `
  --screenshot="$PWD\docs\social-preview.png" "$PWD\docs\social-preview.svg"
```

The committed PNG uses the Inter, Inter Display and JetBrains Mono fonts.
Where they are not installed, the SVG's fallback fonts apply and the image
differs slightly.

## Upload

Settings > General > Social preview > Edit > Upload an image, then pick
`docs/social-preview.png`. GitHub has no API for this setting.

Check the result by pasting the repository URL into a chat app or a
link-preview tool.

## When to update

Update the SVG, render the PNG again and upload it when any of these change:

- the About description;
- the `CountMatches` example on the wiki's Before-and-after page, or its
  checker counts (20 warnings before, 0 after).
