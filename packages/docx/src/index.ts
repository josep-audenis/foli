export { type ExportOptions, exportDocx } from "./export/index.js";
export {
  type EmbedImagesOptions,
  embedImages,
  type KeptImages,
  type PackageImages,
  packageImages,
  type SkippedImage,
  uploadImages,
} from "./images.js";
export { type DocxImport, type ImportReport, importDocx, importPackage } from "./import/index.js";
export { packageTheme } from "./import/theme.js";
export {
  DocxError,
  DocxPackage,
  type DocxPart,
  type NewPart,
  type ReadPackageOptions,
  type Relationship,
  readPackage,
} from "./package.js";
export {
  type ParseXmlOptions,
  parseXml,
  type XmlAttribute,
  type XmlDocument,
  type XmlElement,
  XmlError,
  type XmlName,
  type XmlNode,
  type XmlOther,
  type XmlText,
} from "./xml.js";
export { ZipError, type ZipLimits } from "./zip.js";
