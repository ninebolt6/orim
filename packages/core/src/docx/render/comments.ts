import type { DocxComment } from "../model";
import type { Page } from "./paginate";

const renderCommentText = (comment: DocxComment): string => {
  return comment.paragraphs
    .map((block) =>
      block.type === "paragraph"
        ? block.runs.map((run) => (run.type === "text" ? run.text : "")).join("")
        : "",
    )
    .join("\n");
};

const renderCommentAuthor = (comment: DocxComment): string => {
  if (!comment.date || !Number.isFinite(new Date(comment.date).getTime())) return comment.author;
  return `${comment.author} · ${new Date(comment.date).toLocaleString(undefined, {
    dateStyle: "medium",
    timeStyle: "short",
  })}`;
};

export const addComments = (
  pages: readonly Page[],
  comments: readonly DocxComment[],
  anchors: ReadonlyMap<string, readonly HTMLElement[]>,
  scope: HTMLElement,
): (() => void) => {
  const balloons = new Map<string, HTMLElement[]>();
  const byId = new Map(comments.map((comment) => [comment.id, comment]));
  for (const page of pages) {
    const lane = page.wrapper.querySelector<HTMLElement>(".orim-page-comments");
    if (!lane) continue;
    const ordered = new Map<string, number>();
    for (const [id, elements] of anchors) {
      for (const anchor of elements) {
        if (!page.content.contains(anchor)) continue;
        const top = anchor.getBoundingClientRect().top - page.page.getBoundingClientRect().top;
        if (!ordered.has(id)) ordered.set(id, top);
      }
    }
    let nextTop = 0;
    for (const [id, top] of [...ordered].sort((a, b) => a[1] - b[1])) {
      const comment = byId.get(id);
      if (!comment || comment.parentId) continue;
      const balloon = document.createElement("div");
      balloon.className = "orim-comment";
      balloon.dataset.comment = id;
      const commentBalloons = balloons.get(id) ?? [];
      commentBalloons.push(balloon);
      balloons.set(id, commentBalloons);
      balloon.style.top = `${Math.max(top, nextTop)}px`;
      if (comment.done) balloon.classList.add("orim-comment--done");
      const author = document.createElement("div");
      author.className = "orim-comment-author";
      author.textContent = renderCommentAuthor(comment);
      balloon.append(author);
      const text = document.createElement("div");
      text.className = "orim-comment-text";
      text.textContent = renderCommentText(comment);
      balloon.append(text);
      const replies = comments.filter((reply) => reply.parentId === comment.id);
      if (replies.length) {
        const replyBox = document.createElement("div");
        replyBox.className = "orim-comment-replies";
        for (const reply of replies) {
          const replyEl = document.createElement("div");
          replyEl.className = `orim-comment${reply.done ? " orim-comment--done" : ""}`;
          const replyAuthor = document.createElement("div");
          replyAuthor.className = "orim-comment-author";
          replyAuthor.textContent = renderCommentAuthor(reply);
          const replyText = document.createElement("div");
          replyText.textContent = renderCommentText(reply);
          replyEl.append(replyAuthor, replyText);
          replyBox.append(replyEl);
        }
        balloon.append(replyBox);
      }
      lane.append(balloon);
      nextTop = Number.parseFloat(balloon.style.top) + balloon.offsetHeight + 8;
    }
  }

  const hovered = new Set<string>();
  const isPinned = (id: string) =>
    (balloons.get(id) ?? []).some((balloon) => balloon.classList.contains("orim-comment-pinned"));
  const commentIds = (element: HTMLElement): readonly string[] => {
    if (element.dataset.comment) return [element.dataset.comment];
    return element.dataset.c?.split(/\s+/).filter(Boolean) ?? [];
  };
  const refreshAnchor = (anchor: HTMLElement) => {
    const ids = commentIds(anchor);
    const pinned = ids.some(isPinned);
    anchor.classList.toggle("orim-comment-pinned", pinned);
    anchor.classList.toggle("orim-comment-active", pinned || ids.some((id) => hovered.has(id)));
  };
  const syncHighlight = (id: string) => {
    for (const anchor of anchors.get(id) ?? []) refreshAnchor(anchor);
    const active = hovered.has(id) || isPinned(id);
    for (const balloon of balloons.get(id) ?? [])
      balloon.classList.toggle("orim-comment-active", active);
  };
  const highlight = (id: string, active: boolean) => {
    if (active) hovered.add(id);
    else hovered.delete(id);
    syncHighlight(id);
  };
  const togglePinned = (id: string) => {
    const pinned = !isPinned(id);
    for (const balloon of balloons.get(id) ?? [])
      balloon.classList.toggle("orim-comment-pinned", pinned);
    syncHighlight(id);
  };
  const targetFor = (event: Event): HTMLElement | undefined => {
    if (!(event.target instanceof Element)) return undefined;
    return (
      event.target.closest<HTMLElement>(
        ".orim-comment[data-comment],.orim-comment-anchor[data-c]",
      ) ?? undefined
    );
  };
  const onMouseOver = (event: MouseEvent) => {
    const target = targetFor(event);
    if (target && !(event.relatedTarget instanceof Node && target.contains(event.relatedTarget)))
      for (const id of commentIds(target)) highlight(id, true);
  };
  const onMouseOut = (event: MouseEvent) => {
    const target = targetFor(event);
    if (target && !(event.relatedTarget instanceof Node && target.contains(event.relatedTarget)))
      for (const id of commentIds(target)) highlight(id, false);
  };
  const onClick = (event: MouseEvent) => {
    const target = targetFor(event);
    if (target) for (const id of commentIds(target)) togglePinned(id);
  };
  scope.addEventListener("mouseover", onMouseOver);
  scope.addEventListener("mouseout", onMouseOut);
  scope.addEventListener("click", onClick);
  return () => {
    scope.removeEventListener("mouseover", onMouseOver);
    scope.removeEventListener("mouseout", onMouseOut);
    scope.removeEventListener("click", onClick);
  };
};
