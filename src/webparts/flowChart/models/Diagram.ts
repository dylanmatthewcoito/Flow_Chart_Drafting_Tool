import type { Edge, Node } from '@xyflow/react';

export type FlowShape = 'startEnd' | 'process' | 'decision' | 'data' | 'text';

export interface IFlowNodeData extends Record<string, unknown> {
  label: string;
  shape: FlowShape;
  fillColor: string;
  url?: string;
}

export type IFlowNode = Node<IFlowNodeData>;
export type IFlowEdge = Edge;

export interface IDiagramSnapshot {
  id: string;
  createdAt: string;
  createdBy: string;
  summary: string;
  nodes: IFlowNode[];
  edges: IFlowEdge[];
}

export interface IDiagramDocument {
  schemaVersion: 1;
  diagramId: string;
  branchId: string;
  parentBranchId?: string;
  title: string;
  branchName: string;
  updatedAt: string;
  updatedBy: string;
  nodes: IFlowNode[];
  edges: IFlowEdge[];
  snapshots: IDiagramSnapshot[];
}

export interface IDiagramSummary {
  diagramId: string;
  branchId: string;
  title: string;
  branchName: string;
  updatedAt: string;
  updatedBy: string;
  fileName: string;
}

export interface IDiagramLock {
  diagramId: string;
  branchId: string;
  user: string;
  displayName: string;
  acquiredAt: string;
}

export function createId(): string {
  return crypto.randomUUID();
}

export function createSnapshot(
  nodes: IFlowNode[],
  edges: IFlowEdge[],
  createdBy: string,
  summary: string
): IDiagramSnapshot {
  return {
    id: createId(),
    createdAt: new Date().toISOString(),
    createdBy,
    summary,
    nodes: JSON.parse(JSON.stringify(nodes)) as IFlowNode[],
    edges: JSON.parse(JSON.stringify(edges)) as IFlowEdge[]
  };
}

export function isDiagramDocument(value: unknown): value is IDiagramDocument {
  if (!value || typeof value !== 'object') {
    return false;
  }

  const document = value as Partial<IDiagramDocument>;
  return document.schemaVersion === 1 &&
    typeof document.diagramId === 'string' &&
    typeof document.branchId === 'string' &&
    (document.parentBranchId === undefined || typeof document.parentBranchId === 'string') &&
    typeof document.title === 'string' &&
    typeof document.branchName === 'string' &&
    typeof document.updatedAt === 'string' &&
    typeof document.updatedBy === 'string' &&
    Array.isArray(document.nodes) &&
    document.nodes.every(isFlowNode) &&
    Array.isArray(document.edges) &&
    document.edges.every(isFlowEdge) &&
    Array.isArray(document.snapshots) &&
    document.snapshots.every(isDiagramSnapshot);
}

function isDiagramSnapshot(value: unknown): value is IDiagramSnapshot {
  if (!value || typeof value !== 'object') {
    return false;
  }
  const snapshot = value as Partial<IDiagramSnapshot>;
  return typeof snapshot.id === 'string' &&
    typeof snapshot.createdAt === 'string' &&
    typeof snapshot.createdBy === 'string' &&
    typeof snapshot.summary === 'string' &&
    Array.isArray(snapshot.nodes) &&
    snapshot.nodes.every(isFlowNode) &&
    Array.isArray(snapshot.edges) &&
    snapshot.edges.every(isFlowEdge);
}

function isFlowEdge(value: unknown): value is IFlowEdge {
  if (!value || typeof value !== 'object') {
    return false;
  }
  const edge = value as Partial<IFlowEdge>;
  return typeof edge.id === 'string' &&
    typeof edge.source === 'string' &&
    typeof edge.target === 'string';
}

function isFlowNode(value: unknown): value is IFlowNode {
  if (!value || typeof value !== 'object') {
    return false;
  }
  const node = value as Partial<IFlowNode>;
  const data = node.data as Partial<IFlowNodeData> | undefined;
  const position = node.position;
  return typeof node.id === 'string' &&
    position !== undefined &&
    Number.isFinite(position.x) &&
    Number.isFinite(position.y) &&
    Boolean(data && typeof data.label === 'string' &&
      typeof data.fillColor === 'string' &&
      /^#[0-9a-f]{6}$/i.test(data.fillColor) &&
      (data.url === undefined || typeof data.url === 'string') &&
      ['startEnd', 'process', 'decision', 'data', 'text'].indexOf(data.shape || '') !== -1);
}
