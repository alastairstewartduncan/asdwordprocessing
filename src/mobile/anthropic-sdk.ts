// The Anthropic SDK as the phone build uses it: calls go through Android (see native-fetch.ts),
// so the SDK's guard against running in a web page doesn't apply.
import { Anthropic as Base } from "@anthropic-ai/sdk/client";
import { nativeFetch } from "./native-fetch";

type Options = NonNullable<ConstructorParameters<typeof Base>[0]>;

export default class Anthropic extends Base {
  constructor(opts: Options = {}) {
    super({ ...opts, dangerouslyAllowBrowser: true, fetch: nativeFetch as Options["fetch"] });
  }
}
