export const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export const attr = (
  element: Element | undefined,
  name: string,
  namespace: string | null = null,
): string | undefined => {
  if (!element) return undefined;
  const namespaced = element.getAttributeNS(namespace, name);
  if (namespaced !== null) return namespaced;
  const unprefixed = element.getAttributeNode(name);
  return unprefixed && unprefixed.namespaceURI === null ? unprefixed.value : undefined;
};

/** Parses an `xsd:boolean` attribute value (`1`/`true`/`0`/`false`). */
export const xmlBoolean = (value: string | undefined): boolean | undefined =>
  value === undefined ? undefined : value === "1" || value === "true";

export const children = (parent: ParentNode): Element[] => {
  return Array.from(parent.childNodes).filter((node): node is Element => node.nodeType === 1);
};

export const elements = (parent: ParentNode | undefined, name: string): Element[] => {
  if (!parent) return [];
  return children(parent).filter((element) => element.localName === name);
};

export const descendants = (parent: ParentNode, name: string): Element[] => {
  const node = parent as Node;
  const ownerDocument = node.nodeType === 9 ? (node as Document) : node.ownerDocument;
  const walker = ownerDocument?.createTreeWalker(node, NodeFilter.SHOW_ELEMENT);
  const result: Element[] = [];
  if (!walker) return result;
  for (let current = walker.nextNode(); current; current = walker.nextNode()) {
    const element = current as Element;
    if (element.localName === name) result.push(element);
  }
  return result;
};

export const first = (parent: ParentNode | undefined, name: string): Element | undefined => {
  return elements(parent, name)[0];
};

export const textValue = (element: Element | undefined): string => {
  return element?.textContent ?? "";
};
