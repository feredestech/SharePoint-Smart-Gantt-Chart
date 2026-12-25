'use strict';

const gulp = require('gulp');
const build = require('@microsoft/sp-build-web');
build.initialize(gulp);

// In SPFx 1.20+, the classic local serve was renamed to 'serve-deprecated'.
// Re-expose it as 'serve' so the familiar command keeps working.
gulp.task('serve', gulp.series('serve-deprecated'));
