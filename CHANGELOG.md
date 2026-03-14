# Changelog

## 2.1
- Improved position picker with preloaded PPT slide previews.
- Position dialog now loads several slide wireframe previews (default 6 slides).
- Users can pick coordinates based on selected preview page for better usability.
- Added macOS packaging scripts: `build_mac.sh` and `build_mac.command`.
- Added GitHub Actions workflow for macOS build artifacts.
- Kept 2.0 remove logic: delete by position, skip slide when no matching image exists.

## 2.0
- Added `remove` action to delete watermark/logo image assets by position.
- Removal does not require selecting watermark vs logo type.
- Added per-slide skip behavior: if no image matches the selected position on a slide, that slide is skipped.
- Reused position logic for remove action, including click-to-pick custom coordinates.
- Upgraded UI to support `add/remove` action switching.
- Updated EXE naming and packaging to v2.0.

## 1.1
- Added mode option: `watermark` or `logo`.
- `watermark` mode keeps image behind slide content.
- `logo` mode auto-scales image and places it above content.
- Added optional image background removal (`remove background`).
- Added click-to-pick coordinate dialog based on slide aspect ratio.
- Added versioning files and updated EXE build output name.

## 1.0
- Initial release: add watermark image to every slide background.
- Supported preset/custom position, opacity, and size controls.
- Included CLI, basic UI, and EXE packaging support.
