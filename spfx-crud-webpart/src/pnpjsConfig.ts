import { WebPartContext } from "@microsoft/sp-webpart-base";
import { spfi, SPFI, SPFx as spSPFx } from "@pnp/sp";
import { graphfi, GraphFI, SPFx as graphSPFx } from "@pnp/graph";

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/batching";

import "@pnp/graph/users";

let _sp: SPFI | null = null;
let _graph: GraphFI | null = null;

export const getSP = (context?: WebPartContext): SPFI => {
  if (context && _sp === null) {
    _sp = spfi().using(spSPFx(context));
  }
  if (_sp === null) {
      throw new Error("SPFI not initialized");
  }
  return _sp;
};

export const getGraph = (context?: WebPartContext): GraphFI => {
  if (context && _graph === null) {
    _graph = graphfi().using(graphSPFx(context));
  }
  if (_graph === null) {
      throw new Error("GraphFI not initialized");
  }
  return _graph;
};
