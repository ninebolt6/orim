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
  const result: Element[] = [];
  const stack: Element[] = [];
  const pushChildren = (node: ParentNode): void => {
    const childElements = children(node);
    for (let index = childElements.length - 1; index >= 0; index--)
      stack.push(childElements[index]!);
  };
  pushChildren(parent);
  while (stack.length) {
    const element = stack.pop()!;
    if (element.localName === name) result.push(element);
    pushChildren(element);
  }
  return result;
};

export const first = (parent: ParentNode | undefined, name: string): Element | undefined => {
  return elements(parent, name)[0];
};

export const textValue = (element: Element | undefined): string => {
  return element?.textContent ?? "";
};
