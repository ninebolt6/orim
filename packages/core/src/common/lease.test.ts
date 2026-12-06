import { describe, expect, it, vi } from "vite-plus/test";
import { acquireContainerLease } from "./lease";

describe("container render leases", () => {
  it("cancels the previous holder when a new holder acquires the container", () => {
    const container = document.createElement("div");
    const foreign = document.createElement("span");
    const previousRoot = document.createElement("div");
    container.append(foreign);
    const cancelPrevious = vi.fn(() => previousRoot.remove());
    const previous = acquireContainerLease(container, cancelPrevious);
    container.append(previousRoot);

    const current = acquireContainerLease(container, () => {});

    expect(cancelPrevious).toHaveBeenCalledOnce();
    expect(previous.active).toBe(false);
    expect(current.active).toBe(true);
    expect(Array.from(container.children)).toEqual([foreign]);
  });

  it("keeps newer content when a stale holder cancels and makes cancellation idempotent", () => {
    const container = document.createElement("div");
    const previousRoot = document.createElement("div");
    const currentRoot = document.createElement("div");
    const cancelPrevious = vi.fn(() => previousRoot.remove());
    const cancelCurrent = vi.fn(() => currentRoot.remove());
    const previous = acquireContainerLease(container, cancelPrevious);
    container.append(previousRoot);
    const current = acquireContainerLease(container, cancelCurrent);
    container.append(currentRoot);

    previous.cancel();
    expect(container.firstChild).toBe(currentRoot);
    current.cancel();
    current.cancel();

    expect(container.childElementCount).toBe(0);
    expect(cancelPrevious).toHaveBeenCalledOnce();
    expect(cancelCurrent).toHaveBeenCalledOnce();
    expect(previous.active).toBe(false);
    expect(current.active).toBe(false);
  });
});
