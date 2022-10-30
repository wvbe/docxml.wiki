The OOXML standard uses a confusing selection of units of lengths; points, half points, eight points, twentieths-of-points, and English metric units. You may also want to use centimeters or inches.

To make things easier, just about every `docxml` API that is concerned with a size accepts an object of type `UniversalSize`. All you have to do is use the functions provided for entering a size in the unit of your preference:


- [`cm(amount: number): UniversalSize`](https://deno.land/x/docxml/mod.ts?s=cm)<br />Converts centimeters to any of the other units of length.
- [`emu(amount: number): UniversalSize`](https://deno.land/x/docxml/mod.ts?s=emu)<br />Converts English metric units to any of the other units of length.
- [`hpt(amount: number): UniversalSize`](https://deno.land/x/docxml/mod.ts?s=hpt)<br />Converts half-points to any of the other units of length.
- [`inch(amount: number): UniversalSize`](https://deno.land/x/docxml/mod.ts?s=inch)<br />Converts inches to any of the other units of length.
- [`pt(amount: number): UniversalSize`](https://deno.land/x/docxml/mod.ts?s=pt)<br />Converts points to any of the other units of length.
- [`twip(amount: number): UniversalSize`](https://deno.land/x/docxml/mod.ts?s=twip)<br />Converts twentieth-points to any of the other units of length.

Any of these functions returns a `UniversalSize` object which contains the information for downstream to use the unit expected for that particular bit of OOXML;

```ts
const one_inch = inch(1);
// one_inch = { pt: 72, emu: 914400, hpt: 144, opt: 576, twip: 1440, inch: 1, cm: 2.54 }
```

For example:

```ts
<Paragraph indent={{ left: cm(1) }} />
```