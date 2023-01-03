## List numbering

Like OOXML, list numbering is a property on each paragraph that represents a list item. Unlike HTML, there is no tag or component for the list itself.

To use numbering, first ensure that there is a numbering style, and then reference it from a paragraph;

```tsx
/** @jsx Docx.jsx */
import Docx, { Paragraph, Text } from 'docxml';

const docx = Docx.fromNothing();

const numbering = docx.document.numbering.add({
  type: 'hybridMultilevel',
  levels: [
     { alignment: 'left', format: 'lowerLetter', start: 1, text: '(%1)' },
     { alignment: 'left', format: 'decimal', start: 1, text: '%1.' },
     // More of these objects for each list level
  ],
});

docx.document.set(
  <Paragraph listItem={{ numbering, depth: 0 }}>
    <Text>This is a list item on the first level</Text>
  </Paragraph>
);

await docx.toFile('list-item.docx')
```

To reset numbering across lists you must create a whole new abstract numbering, and a new numbering instance, and then reference that from your new list. Counterintuitive as it is, this is what MS Word does too. Reusing abstract numbering across distinct lists is an improvement that `docxml` could make in the future.

## Sections

Sections can be used to determine page size and a few other things. Unlike the actual OOXML structure itself, in `docxml` sections are components that wrap the section contents. Their use is entirely optional.

```tsx
/** @jsx Docx.jsx */
import Docx, { cm, Paragraph, Section, Text } from 'docxml';

await Docx
  .fromJsx(
    <Section pageWidth={cm(20)} pageHeight={cm(20)}>
      <Paragraph>
        <Text>This is a square page</Text>
      </Paragraph>
    </Section>,
  )
  .toFile('sections.docx');
```