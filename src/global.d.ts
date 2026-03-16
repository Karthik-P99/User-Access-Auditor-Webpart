// Global ambient declaration for CSS/SCSS modules.
// SPFx normally generates per-file .d.ts files in temp/sass-ts via heft.
// This fallback allows TypeScript to accept *.scss imports when those
// generated files are absent (e.g. first run, clean workspace).
declare module '*.scss' {
  const styles: { readonly [className: string]: string };
  export default styles;
}
