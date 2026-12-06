---
name: browser-verify
description: Verify orim rendering changes in real Chromium, especially scrollbar-sensitive layout and fit-to-width behavior
argument-hint: "[layout-or-scroll-scenario]"
allowed-tools:
  - read
  - grep
  - exec
---

# Browser verification

Use this for changes to DOM rendering, renderer CSS, pagination, zoom, scrolling, or resize behavior. happy-dom tests cannot verify real browser layout, and a page that merely loads is not verification.

## Required local gates

Run these before handoff:

```sh
pnpm exec vp check
pnpm run typecheck
pnpm exec vp test
```

When library or runtime output changes, also run:

```sh
pnpm exec vp run -r build && node scripts/size.mjs
```

`pnpm exec vp check` does not replace the workspace `pnpm run typecheck` script; CI runs both.

## Automated Chromium coverage

Put layout assertions in `*.browser.test.ts` files. The `browser` test project runs real Chromium; happy-dom tests are for parsing and logic that does not depend on layout.

```sh
pnpm exec vp test --project browser
pnpm exec vp test --project browser packages/core/src/docx/render/sample.browser.test.ts -t 'keeps a stable scale inside an outer scroller'
```

For asynchronous layout behavior, instrument the mechanism under test instead of relying on a final screenshot. Existing DOCX tests show how to count `ResizeObserver` callbacks and assert that callbacks settle. Assert both the final measurements and the absence of continued scale/resize transitions.

## When headed Chromium is mandatory

Headless Chromium can report zero-width scrollbars, while headed Chromium reports classic widths of about 15px. A headless pass is therefore not sufficient for changes that can interact with width-consuming scrollbars.

Run the browser project headed for changes affecting overflow, container width or height, zoom, pagination height, scroll containers, or `ResizeObserver` feedback loops:

```sh
pnpm exec vp test --project browser --browser.headless=false
pnpm exec vp test --project browser --browser.headless=false packages/core/src/docx/render/sample.browser.test.ts -t 'keeps a stable scale inside an outer scroller'
```

The `--browser.headless=false` spelling is significant. Do not treat a headless run as equivalent, and do not skip the normal headless run: CI remains headless.

## Demo end-to-end verification

Start the demo from the workspace root:

```sh
pnpm --filter @orim/demo exec vp dev --host 127.0.0.1 --port 5173 --strictPort
```

Open `http://127.0.0.1:5173/` in headed Chromium. The Word sample loads automatically. Do not use root `vp dev`; it does not serve the demo.

For a narrow-layout check, use a viewport around 592px wide and verify:

- default Fit width scales pages down with no horizontal overflow;
- portrait and landscape pages in the sample scale independently;
- the zoom control switches to 100% with scale exactly `1` and visible horizontal overflow, switches to 50% with scale exactly `0.5`, keeps `0.5` after resizing, and returns to responsive Fit width;
- tracked-changes modes and the comments toggle still render when the change affects pagination or measured width;
- the browser console has no errors.

Measure numbers instead of inferring success from pixels. Useful values are `window.innerWidth`, `viewer.clientWidth`, `viewer.scrollWidth`, `document.documentElement.clientWidth`, `document.documentElement.scrollWidth`, each `.orim-page-wrap` element's `--orim-fit-scale`, and console/page errors. Absolute scale values depend on viewport and scrollbar width; compare relationships and stability rather than copying values from an old PR.

With the demo server already running, this Playwright skeleton collects those values in headed Chromium:

```sh
node --input-type=module <<'EOF'
import { chromium } from "playwright";

const browser = await chromium.launch({ headless: false });
const page = await browser.newPage({ viewport: { width: 592, height: 900 } });
const errors = [];
page.on("console", (message) => {
  const url = message.location().url;
  if (message.type() === "error" && !url.endsWith("/favicon.ico")) errors.push(message.text());
});
page.on("pageerror", (error) => errors.push(error.message));

const settle = () =>
  page.evaluate(
    () =>
      new Promise((resolve) => {
        requestAnimationFrame(() => requestAnimationFrame(() => resolve()));
      }),
  );
const measure = () =>
  page.evaluate(() => {
    const viewer = document.querySelector(".viewer");
    const wrappers = Array.from(document.querySelectorAll(".orim-page-wrap"));
    return {
      innerWidth: window.innerWidth,
      viewerClientWidth: viewer?.clientWidth,
      viewerScrollWidth: viewer?.scrollWidth,
      documentClientWidth: document.documentElement.clientWidth,
      documentScrollWidth: document.documentElement.scrollWidth,
      scales: wrappers.map((wrapper) =>
        Number.parseFloat(wrapper.style.getPropertyValue("--orim-fit-scale")),
      ),
    };
  });

await page.goto("http://127.0.0.1:5173/");
await page.waitForSelector(".orim-page-wrap");
await settle();
console.log("fit width", await measure());

await page.selectOption(".zoom-select", "1");
await settle();
console.log("zoom 100%", await measure());

await page.selectOption(".zoom-select", "0.5");
await settle();
await page.setViewportSize({ width: 580, height: 900 });
await settle();
console.log("zoom 50% after resize", await measure());

await page.selectOption(".zoom-select", "fit-width");
await settle();
console.log("fit width again", await measure());
console.log("console/page errors", errors);
await browser.close();
EOF
```

Headed Chromium can request the demo's missing `/favicon.ico`; the skeleton filters that known 404 because it is demo noise, not renderer behavior. Count every other console or page error as a failure.

## Scroll-container scenarios

Scrollbar feedback bugs depend on the exact embedding shape. When a change affects fit-to-width or pagination, cover every applicable shape, not only the demo page:

- a direct fixed-height embed such as 420×310px with `overflow-y: auto`;
- an outer 420×560px `overflow-y: auto` panel containing a `width: 100%` viewer, including expansion after the outer height increases;
- a borderline `max-height` embed where the vertical scrollbar appears or disappears as scale changes;
- page/viewport scrolling without a nested scroller;
- comment visibility or tracked-changes mode changes that repaginate and alter measured width.

Use synthetic short documents for borderline cases; the sample document is too long to hit those thresholds. The existing DOCX browser tests contain small document builders and `ResizeObserver` instrumentation that can be copied or extended. Prefer adding permanent regression coverage there before doing a one-off manual probe.

## Evidence to report

Report the exact commands, pass/fail results, browser mode (headless or headed), and the numeric measurements that demonstrate the behavior. Preserve screenshots or recordings when they show a visible before/after difference, but do not substitute them for measurements. State plainly when Firefox or Safari was not checked.
