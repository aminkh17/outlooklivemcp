import { accountFor, type AccountConfig, type Config } from "./config.js";
import { Graph } from "./graph.js";

export type ToolContext = {
  config: Config;
  account(accountId?: string): AccountConfig;
  graph(accountId?: string): Graph;
};

export function createContext(config: Config): ToolContext {
  return {
    config,
    account: (accountId) => accountFor(config, accountId),
    graph: (accountId) => new Graph(config, accountFor(config, accountId)),
  };
}
