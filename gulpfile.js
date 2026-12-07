'use strict';

const fs = require('fs');
const path = require('path');
const build = require('@microsoft/sp-build-web');

build.addSuppression(`Warning - [sass] The local CSS class 'ms-Grid' is not camelCase and will not be type-safe.`);

const SOURCE_PREFIX = 'aab-';
const packageSolutionConfigPath = path.join(__dirname, 'config', 'package-solution.json');
let packageSolutionBackup;

function restorePackageSolutionConfig() {
  if (typeof packageSolutionBackup === 'string') {
    fs.writeFileSync(packageSolutionConfigPath, packageSolutionBackup);
    packageSolutionBackup = undefined;
  }
}

process.on('exit', restorePackageSolutionConfig);

var getYargs = build.rig.getYargs;
build.rig.getYargs = function () {
  return getYargs.call(this).option('prefix', {
    alias: 'brand',
    describe: 'Prefijo de marca para los nombres del app catalog (p. ej. "lantik"). Sustituye "aab-" en el paquete.',
    type: 'string'
  });
};

var getTasks = build.rig.getTasks;
build.rig.getTasks = function () {
  var result = getTasks.call(build.rig);

  result.set('serve', result.get('serve-deprecated'));

  var args = build.rig.args || {};
  var prefix = args.prefix || args.brand || (Array.isArray(args._) ? args._[1] : undefined);
  var packageSolutionTask = result.get('package-solution');

  if (prefix && packageSolutionTask && typeof packageSolutionTask.executable === 'object') {
    var originalExecutable = packageSolutionTask.executable;

    result.set('package-solution', Object.assign({}, packageSolutionTask, {
      executable: Object.assign({}, originalExecutable, {
        execute: async function (buildConfig) {
          packageSolutionBackup = fs.readFileSync(packageSolutionConfigPath, 'utf8');
          var brandedConfig = packageSolutionBackup.split(SOURCE_PREFIX).join(prefix + '-');
          fs.writeFileSync(packageSolutionConfigPath, brandedConfig);
          console.log('[package-solution] Prefijo aplicado: "' + SOURCE_PREFIX + '" -> "' + prefix + '-"');
          try {
            await originalExecutable.execute(buildConfig);
          } finally {
            restorePackageSolutionConfig();
          }
        }
      })
    }));
  }

  return result;
};

build.initialize(require('gulp'));
