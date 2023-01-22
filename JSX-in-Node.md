Run the following commands:

```sh
npm install docxml
npm install -D @babel/cli @babel/core @babel/plugin-syntax-jsx @babel/plugin-transform-react-jsx
```

Create file `.babelrc`:
```json
{
	"plugins": [
		"@babel/plugin-syntax-jsx",
		["@babel/plugin-transform-react-jsx", { "pragma": "jsx" }]
	]
}
```

Create a JavaScript file using `docxml`, call it `index.js` or whatever:

```jsx
const { default: Docx, jsx, Paragraph } = require('docxml');

Docx.fromJsx(
	<Paragraph>Hello world!</Paragraph>,
)
	.toFile('out.docx')
	.then(() => console.log('Done'));
```

And then either build (and run):

```sh
npx babel index.js --out-dir lib
node lib/index.js
```

Or run directly:

```sh
npx @babel/node index.js
```

You will now have a file `out.docx` with the content per your `index.js`.