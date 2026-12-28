/* Made from docx-preview's own (upstream/rollup.config.mjs): one file, for the viewer to load with a script tag */
import typescript from '@rollup/plugin-typescript';
import terser from '@rollup/plugin-terser';

export default {
	input: 'src/docx-preview.ts',
	external: ['jszip'],
	output: {
		banner: `/*
 * @license
 * OmniDoc's .docx engine, a modified version of docx-preview 0.4.1. Its source is in docx-engine/.
 * docx-preview <https://github.com/VolodymyrBaydalka/docxjs>
 * Released under Apache License 2.0  <https://github.com/VolodymyrBaydalka/docxjs/blob/master/LICENSE>
 * Copyright Volodymyr Baydalka
 */`,
		name: 'docx',
		file: '../omnidoc-core/src/main/assets/omnidoc/viewer/lib/docx-engine.min.js',
		format: 'umd',
		globals: { jszip: 'JSZip' },
		plugins: [terser()]
	},
	plugins: [typescript({ include: ['src/**/*.ts'], sourceMap: false })]
};
