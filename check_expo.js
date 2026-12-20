const https = require('https');
https.get('https://raw.githubusercontent.com/expo/expo/sdk-58/packages/expo/bundledNativeModules.json', (res) => {
  let data = '';
  res.on('data', chunk => data += chunk);
  res.on('end', () => console.log(data));
}).on('error', err => console.error(err.message));