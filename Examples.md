# List numbering

Like OOXML, list numbering is a property on each paragraph that represents a list item. Unlike HTML, there is no tag or component for the list itself.

To use numbering, first ensure that there is a numbering style, and then reference it from a paragraph;

```tsx
const docx = Docx.fromNothing();

const numbering = docx.document.numbering.add({
  type: 'hybridMultilevel',
  levels: [
     { alignment: 'left', format: 'lowerLetter', start: 1, text: '(%1)' },
     { alignment: 'left', format: 'decimal', start: 1, text: '%1.' },
     // More of these objects for each list level
  ],
});

api.document.set(
  <Paragraph listItem={{ numbering, depth: 0 }}>
    <Text>This is a list item on the first level</Text>
  </Paragraph>
);
```

In the above code example `docx.document.numbering.add()` was used to create a new abstract numbering style and immediately reference it from a concrete numbering style. This action could be split up in order to reuse the abstract numbering definition;

```ts
// …

const abstract = docx.document.numbering.addAbstract({
  type: 'hybridMultilevel',
  levels: [
     { alignment: 'left', format: 'lowerLetter', start: 1, text: '(%1)' },
     { alignment: 'left', format: 'decimal', start: 1, text: '%1.' },
     // More of these objects for each list level
  ],
});

const numbering = docx.document.numbering.add(abstract);

//…
```