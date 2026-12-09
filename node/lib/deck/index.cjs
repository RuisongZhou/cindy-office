'use strict';
// The presentation editor behind the sidebar (see store.cjs for how changes are kept).

const slides = require('./slides.cjs');
const requests = require('./requests.cjs');

module.exports = { ...slides, ...requests };
