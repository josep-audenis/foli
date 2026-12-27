/**
 * The try page's fonts: the free ones Foli shows in place of Word's (48.4), served by the site
 * itself. The browser gets one only when a document needs it and the machine lacks the original.
 */
import { loadSubstituteFonts } from "@folijs/view";

const files = import.meta.glob<string>(
  "../../../node_modules/@fontsource/{roboto,carlito,caladea,arimo,tinos,cousine,gelasio}/files/*-{latin,latin-ext,greek,cyrillic}-{400,700}-{normal,italic}.woff2",
  { eager: true, query: "?url", import: "default" },
);

loadSubstituteFonts((file) => files[`../../../node_modules/${file}`]);
