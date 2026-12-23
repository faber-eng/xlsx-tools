import { decodeReferences } from './strict-xml'

/** A small XML tree for the tests. It does not use the reader of the library, so an error there cannot hide an error in the writer. */
export class XmlElement {
    readonly children: XmlElement[] = []
    private readonly content: (string | XmlElement)[] = []

    constructor(readonly name: string, private readonly attributes: Map<string, string>) {}

    add(item: string | XmlElement): void {
        this.content.push(item)
        if (typeof item !== 'string') this.children.push(item)
    }

    attribute(name: string): string | undefined {
        return this.attributes.get(name)
    }

    /** Throws when there is more than one, so that an element that the writer repeats does not go unseen. */
    child(name: string): XmlElement | undefined {
        const found = this.childrenNamed(name)
        if (found.length > 1) throw new Error(`<${this.name}> has ${found.length} <${name}> elements`)
        return found[0]
    }

    childrenNamed(name: string): XmlElement[] {
        return this.children.filter(child => child.name === name)
    }

    descendants(name: string): XmlElement[] {
        const found: XmlElement[] = []
        for (const child of this.children) {
            if (child.name === name) found.push(child)
            found.push(...child.descendants(name))
        }
        return found
    }

    get text(): string {
        let text = ''
        for (const item of this.content) text += typeof item === 'string' ? item : item.text
        return text
    }
}

function decoded(text: string): string {
    const result = decodeReferences(text)
    if (result === undefined) throw new Error(`The XML text has a bad reference: ${text.slice(0, 80)}`)
    return result
}

/** Returns the root element. It throws for a tag that does not match and for text that is not XML. */
export function parseXmlTree(xml: string): XmlElement {
    const holder = new XmlElement('', new Map())
    const stack = [holder]
    const token = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<\/([^\s>]+)\s*>|<([^\s/>!?]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/y
    while (token.lastIndex < xml.length) {
        const start = token.lastIndex
        const match = token.exec(xml)
        if (match === null) throw new Error(`The XML is not valid at character ${start}`)
        const [, cdata, endName, startName, attributeText, selfClosing, text] = match
        const parent = stack[stack.length - 1]
        if (stack.length === 1 && (cdata !== undefined || (text !== undefined && text.trim() !== ''))) throw new Error('The XML has text outside the root element')
        if (cdata !== undefined) parent.add(cdata)
        else if (text !== undefined) parent.add(decoded(text))
        else if (endName !== undefined) {
            if (stack.length === 1 || parent.name !== endName) throw new Error(`The end tag </${endName}> does not match <${parent.name}>`)
            stack.pop()
        } else if (startName !== undefined) {
            const attributes = new Map<string, string>()
            for (const [, name, double, single] of attributeText.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
                if (attributes.has(name)) throw new Error(`<${startName}> has the attribute ${name} two times`)
                attributes.set(name, decoded(double ?? single))
            }
            const element = new XmlElement(startName, attributes)
            parent.add(element)
            if (selfClosing === '') stack.push(element)
        }
    }
    if (stack.length !== 1 || holder.children.length !== 1) throw new Error('The XML does not have one closed root element')
    return holder.children[0]
}
