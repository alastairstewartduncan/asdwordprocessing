declare module "mammoth/mammoth.browser.js" {
  const mammoth: {
    convertToHtml(
      input: { arrayBuffer: ArrayBuffer },
      options?: { styleMap?: string[]; includeDefaultStyleMap?: boolean },
    ): Promise<{ value: string; messages: { type: string; message: string }[] }>;
  };
  export default mammoth;
}


declare module "*.css";
