# General use

You basically have two options, with a lot of flexibility between them;

- Transform an XML document directly to DOCX format
- Use components to compose a DOCX file in another way

## Transform an XML document directly to DOCX format

The simplest example of this is as follows:

```ts
/** @jsx Docx.jsx */
import Docx, { Paragraph, Text } from 'https://deno.land/x/docxml/mod.ts';

await Docx.fromNothing()
    .withXmlRule('self::node()', ({ traverse }) => traverse('./*'))
    .withXmlRule('self::text()', ({ node }) => <Text>{node.nodeValue}</Text>)
    .withXmlRule('self::p', ({ traverse }) => <Paragraph>{traverse()}</Paragraph>)
    .withXmlRule('self::strong', ({ traverse }) => <Text isBold>{traverse()}</Text>)
    .withXml(
        `<html>
            <body>
                <p>This is a very simply <strong>XML transformation</strong>.</p>
            </body>
        </html>`,
        {},
    )
    .toFile('example-2.docx');
```

In the code example above the following happened:

- We specified a JSX pragma using the `/** @jsx Docx.jsx */` comment, so that we could use JSX in the rest of the code. It points to the `.jsx` static property of the `Docx` class, so your transpiler will know where to look. 
- We created an empty DOCX document using `Docx.fromNothing()` and proceeded to configure it immediately with a few chaining methods
- We specified the "template" for several XML nodes and elements using the `.withXmlRule` method. Using this we mapped a default behavior for "any node", we told the system to always return the text of any text nodes, and mapped `<p>` and `<strong>` XML elements to the `<Paragraph>` and `<Text>` `docxml` components. This is quite similar to how XSLT templates work.
- We loaded some XML using the `.withXml` method. It's hardcoded here but could obviously come from anywhere.
- We wrote to a file on disk using the `.toFile` method. `example-2.docx` can now be opened using MS Word, LibreOffice, or another text processor.

### XPath
`.withXmlRule` uses XPath 3.1 to select XML elements and to traverse further down the XML tree. For example, use the following selectors to select content meeting various conditions:

- **`self::p`**<br />Any `<p>` element
- **`self::a[@title]`**<br />Any `<a>` element that has a `title` attribute
- **`self::section[@type="chapter"]`**<br />Any `<section>` element where the `type` attribute is set to `chapter`
- **`self::figure[child::img and not(descendant::fn)]`**<br />Any `<figure>` element that directly contains `<img>` and not contains `<fn>` anywhere

### Template context
Every template used for an element (the callback argument to `.withXmlRule`) is given some helper context to make rendering child content or doing XML lookups easier.

For example, you may sometimes want to _skip_ XML content from a section that is meant for a different audience. Using XPath you can tell the system to "render all child elements, except any element with the `audience="advanced"` attribute:

```ts
docx.withXmlRule('self::section', ({ traverse }) => (
    <Section>{traverse('./*[not(@audience="advanced")]')}</Section>
));
```

The entire list of context that is passed into your template function is as follows:

```ts
({ traverse, node, document }) => (…)
```

- **`traverse(xPathQuery?: string) => RuleResult`**<br />A function with which you can select and render the next part of the document wherever you like.
- **`node: Node`**<br />The XML node that matched the XPath selector for this rule. Often you are dealing with elements, but rendering rules can apply to text nodes, document nodes, XML comments, processing instructions and so on too!
- **`document: OfficeDocument`**<br />The instance of the OOXML document that is being worked on. This instance correlates with `word/document.xml` (in the eventual OOXML archive), and via the relationships of it you can reach helper classes to deal with (custom) styles, comments, change tracking and more.

