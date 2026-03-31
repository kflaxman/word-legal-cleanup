const fs = require('fs');

function createPlaceholderPng(size, filename) {
  // Minimal valid PNG (solid blue square)
  const pngData = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64'
  );

  fs.writeFileSync(filename, pngData);
  console.log(`Created ${filename}`);
}

// Create assets directory if it doesn't exist
if (!fs.existsSync('assets')) {
  fs.mkdirSync('assets');
}

createPlaceholderPng(16, 'assets/icon-16.png');
createPlaceholderPng(32, 'assets/icon-32.png');
createPlaceholderPng(80, 'assets/icon-80.png');

console.log('Done! Icons created in assets folder.');
