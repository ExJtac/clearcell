import { officeRelationshipNamespace, scanXml, strictOfficeRelationshipNamespace } from './xlsx-package';

const relationNamespaces = new Set([officeRelationshipNamespace, strictOfficeRelationshipNamespace]);
export type XmlElement = { name: string; namespace: string; attributes: Record<string, string>; text: string; children: XmlElement[]; relationship?: string; embeddedRelationship?: string };

export function elements(xml: string, rootChildren?: ReadonlySet<string>): XmlElement | undefined {
  let root: XmlElement | undefined;
  const stack: (XmlElement | undefined)[] = [];
  scanXml(xml, ({ tag, depth }) => {
    if (depth === 1 && rootChildren && !rootChildren.has(tag.local) || depth > 1 && !stack.at(-1)) {
      stack.push(undefined);
      return;
    }
    const attributes = Object.fromEntries(Object.values(tag.attributes).filter(attr => !attr.uri).map(attr => [attr.local, attr.value]));
    const relationship = Object.values(tag.attributes).find(attr => attr.local === 'id' && relationNamespaces.has(attr.uri))?.value;
    const embeddedRelationship = Object.values(tag.attributes).find(attr => attr.local === 'embed' && relationNamespaces.has(attr.uri))?.value;
    const node = { name: tag.local, namespace: tag.uri, attributes, text: '', children: [], relationship, embeddedRelationship };
    if (!stack.length) root = node;
    else stack.at(-1)!.children.push(node);
    stack.push(node);
  }, () => { stack.pop(); }, (_entry, text) => { const node = stack.at(-1); if (node) node.text += text; });
  return root;
}

export const sub = (node: XmlElement | undefined, name: string) =>
  node?.children.find(child => child.name === name && child.namespace === node.namespace);
export const children = (node: XmlElement, name: string) => node.children.filter(item => item.name === name && item.namespace === node.namespace);
export const code = (node: XmlElement | undefined, name: string) => sub(node, name)?.attributes.val;
export const descendants = (node: XmlElement, names: Set<string>, name: string): XmlElement[] => {
  const matches: XmlElement[] = [];
  const pending = [node];
  while (pending.length) {
    const current = pending.pop()!;
    if (current.name === name && names.has(current.namespace)) matches.push(current);
    for (let index = current.children.length - 1; index >= 0; index--) pending.push(current.children[index]);
  }
  return matches;
};
