// Render react-icons glyphs to white PNGs for SIBC icon lists.
// usage: node icons.js out_dir Name1 Name2 ...   (names from react-icons/fa6, e.g. FaGlobe)
const React = require('react');
const ReactDOMServer = require('react-dom/server');
const sharp = require('sharp');
const path = require('path');
const packs = [require('react-icons/fa6'), require('react-icons/fa'), require('react-icons/md')];
const [outDir, ...names] = process.argv.slice(2);
(async () => {
  for (const name of names) {
    const Icon = packs.map(p => p[name]).find(Boolean);
    if (!Icon) { console.error('missing icon ' + name); continue; }
    const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Icon, { color: '#FFFFFF', size: 256 }));
    await sharp(Buffer.from(svg)).resize(256, 256, { fit: 'contain', background: { r: 0, g: 0, b: 0, alpha: 0 } })
      .png().toFile(path.join(outDir, name + '.png'));
    console.log('ok ' + name);
  }
})();
