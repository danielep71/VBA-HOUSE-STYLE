# Social preview

The image GitHub shows when a link to the repository is shared.

| File | Content |
| --- | --- |
| `social-preview.svg` | Source. It holds the title, the About description as tagline, one real checker finding with the counts of the sample module from the wiki's Before-and-after page, and four characteristics. Its layout matches the preview images of the owner's other projects. |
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

The committed PNG uses the DejaVu fonts. Where they are not installed, the
SVG's fallback fonts apply and the image differs slightly.

## Upload

Settings > General > Social preview > Edit > Upload an image, then pick
`docs/social-preview.png`. GitHub has no API for this setting.

Check the result by pasting the repository URL into a chat app or a
link-preview tool.

## When to update

Update the SVG, render the PNG again and upload it when any of these change:

- the About description;
- the number of checker rules;
- the minimum Python version.
