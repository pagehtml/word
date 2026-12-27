// mammoth from its sources (our patch reads the file with fflate). In node it takes the file as
// `buffer`; a bundler that follows its "browser" field takes `arrayBuffer`. We give both.
declare module 'mammoth/lib/index.js' {
  interface Message { type: string; message: string }
  interface Result { value: string; messages: Message[] }
  const mammoth: {
    convertToHtml(input: { arrayBuffer: ArrayBuffer; buffer: ArrayBuffer }, options?: { styleMap?: string[] }): Promise<Result>;
  };
  export default mammoth;
}
