'use strict';

const builtins = require('browserify/lib/builtins'); // eslint-disable-line import/no-extraneous-dependencies

// what only a server does. For an .xls, lib/xls/index.js says that a browser cannot read it
const SERVER = ['./lib/xls/!(index|xml).js', './lib/engine/native.js', './lib/xlsx/incomplete.js'];
// what only dist/exceljs.formats.min.js has. In the others, lib/utils/other-format.js says it
const FORMATS = ['./lib/xlsb/*.js', './lib/ods/*.js'];

const BROWSERIFY = {
  // enable source map for browserify
  debug: true,
  standalone: 'ExcelJS',
  builtins: Object.assign({}, builtins, {
    buffer: require.resolve('./scripts/browser-buffer'),
    crypto: require.resolve('./scripts/browser-crypto'),
    stream: require.resolve('./scripts/browser-stream'),
    util: require.resolve('./scripts/browser-util'),
    zlib: require.resolve('./scripts/browser-zlib'),
    _process: require.resolve('./scripts/browser-process'),
  }),
};

module.exports = function(grunt) {
  grunt.loadNpmTasks('grunt-babel');
  grunt.loadNpmTasks('grunt-browserify');
  grunt.loadNpmTasks('grunt-terser');
  grunt.loadNpmTasks('grunt-contrib-jasmine');
  grunt.loadNpmTasks('grunt-contrib-copy');
  grunt.loadNpmTasks('grunt-exorcise');

  grunt.initConfig({
    babel: {
      options: {
        sourceMap: true,
        compact: false,
      },
      dist: {
        files: [
          {
            expand: true,
            src: ['./lib/**/*.js', './spec/browser/*.js'],
            dest: './build/',
          },
        ],
      },
    },
    browserify: {
      options: {
        ignore: [...SERVER, ...FORMATS],
        transform: [
          [
            'babelify',
            {
              // enable babel transpile for node_modules
              global: true,
              presets: [['@babel/preset-env', {targets: {chrome: '66', edge: '79', firefox: '60', safari: '12'}}]],
            },
          ],
        ],
        browserifyOptions: BROWSERIFY,
      },
      bare: {
        // keep the original source for source maps
        src: ['./lib/exceljs.bare.js'],
        dest: './dist/exceljs.bare.js',
      },
      bundle: {
        // keep the original source for source maps
        src: ['./lib/exceljs.browser.js'],
        dest: './dist/exceljs.js',
      },
      formats: {
        options: {ignore: SERVER, browserifyOptions: {...BROWSERIFY, debug: false}},
        src: ['./lib/exceljs.browser.js'],
        dest: './build/exceljs.formats.js',
      },
      spec: {
        options: {
          transform: null,
          browserifyOptions: null,
        },
        src: ['./build/spec/browser/exceljs.spec.js'],
        dest: './build/web/exceljs.spec.js',
      },
    },

    terser: {
      options: {
        ecma: 2017,
        output: {
          preamble: '/*! ExcelJS <%= grunt.template.today("dd-mm-yyyy") %> */\n',
          ascii_only: true,
        },
      },
      dist: {
        options: {
          // Keep the original source maps from browserify
          // See also https://www.npmjs.com/package/terser#source-map-options
          sourceMap: {
            content: 'inline',
            url: 'exceljs.min.js.map',
          },
        },
        files: {
          './dist/exceljs.min.js': ['./dist/exceljs.js'],
        },
      },
      formats: {
        files: {
          './dist/exceljs.formats.min.js': ['./build/exceljs.formats.js'],
        },
      },
      bare: {
        options: {
          // Keep the original source maps from browserify
          // See also https://www.npmjs.com/package/terser#source-map-options
          sourceMap: {
            content: 'inline',
            url: 'exceljs.bare.min.js.map',
          },
        },
        files: {
          './dist/exceljs.bare.min.js': ['./dist/exceljs.bare.js'],
        },
      },
    },

    // Move source maps to a separate file
    exorcise: {
      bundle: {
        options: {},
        files: {
          './dist/exceljs.js.map': ['./dist/exceljs.js'],
          './dist/exceljs.bare.js.map': ['./dist/exceljs.bare.js'],
        },
      },
    },

    copy: {
      dist: {
        files: [
          {expand: true, src: ['**'], cwd: './build/lib', dest: './dist/es5'},
          {src: './build/lib/exceljs.nodejs.js', dest: './dist/es5/index.js'},
          {src: './LICENSE', dest: './dist/LICENSE'},
          {src: './scripts/formats.d.ts', dest: './dist/exceljs.formats.min.d.ts'},
        ],
      },
    },

    jasmine: {
      options: {
        version: '3.8.0',
        noSandbox: true,
      },
      dev: {
        src: ['./dist/exceljs.js'],
        options: {
          specs: './build/web/exceljs.spec.js',
        },
      },
    },
  });

  grunt.registerTask('build', ['babel:dist', 'browserify', 'terser', 'exorcise', 'copy']);
  grunt.registerTask('ug', ['terser']);
};
