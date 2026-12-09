const express = require('express');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

// Every page, the css/ and the images/ folders live in public/
app.use(express.static(path.join(__dirname, 'public'), { extensions: ['html'] }));

app.listen(PORT, () => console.log('Website running on http://localhost:' + PORT));
