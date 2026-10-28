import * as React from 'react';
import {
  addEdge,
  Background,
  BackgroundVariant,
  Controls,
  Handle,
  MiniMap,
  MarkerType,
  Position,
  ReactFlow,
  ReactFlowProvider,
  useEdgesState,
  useNodesState,
  useReactFlow,
  type Connection,
  type NodeProps
} from '@xyflow/react';
import { toPng } from 'html-to-image';
import { jsPDF } from 'jspdf';
import '@xyflow/react/dist/style.css';
import styles from './FlowChartEditor.module.scss';
import {
  createId,
  createSnapshot,
  IDiagramDocument,
  IDiagramSummary,
  IFlowEdge,
  IFlowNode,
  IFlowNodeData,
  FlowShape
} from '../models/Diagram';
import {
  DiagramLockError,
  SharePointDiagramStore
} from '../services/SharePointDiagramStore';

interface IFlowChartEditorProps {
  store: SharePointDiagramStore;
  userDisplayName: string;
}

interface IRadialMenu {
  x: number;
  y: number;
}

interface IRightDrag {
  pointerId: number;
  nodeId: string;
  startX: number;
  startY: number;
}

const shapeLabels: Record<FlowShape, string> = {
  startEnd: 'Start / End',
  process: 'Process',
  decision: 'Decision',
  data: 'Data',
  text: 'Text box'
};

function FlowchartNode({ data, selected }: NodeProps<IFlowNode>): React.ReactElement {
  const shapeClass = styles[data.shape];
  const safeUrl = safeLink(data.url);
  const label = safeUrl
    ? <a href={safeUrl} target="_blank" rel="noreferrer">{data.label}</a>
    : data.label;

  return (
    <div
      className={`${styles.flowNode} ${shapeClass} ${selected ? styles.selectedNode : ''}`}
      style={{ backgroundColor: data.shape === 'text' ? 'transparent' : data.fillColor }}
    >
      <Handle type="target" position={Position.Top} />
      {label}
      <Handle type="source" position={Position.Bottom} />
      <Handle type="source" position={Position.Left} id="left" />
      <Handle type="source" position={Position.Right} id="right" />
    </div>
  );
}

const nodeTypes = { flowchart: FlowchartNode };
const defaultNodeColor = '#e8f1fb';

function EditorSurface(props: IFlowChartEditorProps): React.ReactElement {
  const [nodes, setNodes, onNodesChange] = useNodesState<IFlowNode>([]);
  const [edges, setEdges, onEdgesChange] = useEdgesState<IFlowEdge>([]);
  const [documents, setDocuments] = React.useState<IDiagramSummary[]>([]);
  const [document, setDocument] = React.useState<IDiagramDocument>();
  const [selectedNodeId, setSelectedNodeId] = React.useState<string>();
  const [selectedEdgeId, setSelectedEdgeId] = React.useState<string>();
  const [lockedBy, setLockedBy] = React.useState<string>();
  const [editing, setEditing] = React.useState(false);
  const [dirty, setDirty] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [notice, setNotice] = React.useState<string>();
  const [search, setSearch] = React.useState('');
  const [radialMenu, setRadialMenu] = React.useState<IRadialMenu>();
  const [historyIndex, setHistoryIndex] = React.useState<number>(-1);
  const [rightDrag, setRightDrag] = React.useState<IRightDrag>();
  const canvasRef = React.useRef<HTMLDivElement>(null);
  const importRef = React.useRef<HTMLInputElement>(null);
  const { fitView, screenToFlowPosition, setCenter, setViewport, getViewport } = useReactFlow();
  const runAsync = (action: () => Promise<unknown>): void => {
    action().catch(reason => setError(errorMessage(reason)));
  };

  const refreshDocuments = React.useCallback(async (): Promise<void> => {
    const items = await props.store.list();
    setDocuments(items);
  }, [props.store]);

  React.useEffect(() => {
    refreshDocuments().catch(reason => setError(errorMessage(reason)));
  }, [refreshDocuments]);

  const selectedNode = nodes.find(node => node.id === selectedNodeId);
  const selectedEdge = edges.find(edge => edge.id === selectedEdgeId);
  const matchingNodes = search.trim()
    ? nodes.filter(node => node.data.label.toLocaleLowerCase().indexOf(search.trim().toLocaleLowerCase()) !== -1)
    : [];
  const history = document?.snapshots || [];

  const changeNode = React.useCallback((id: string, patch: Partial<IFlowNodeData>): void => {
    setDirty(true);
    setNodes(current => current.map(node => node.id === id
      ? { ...node, data: { ...node.data, ...patch } }
      : node));
  }, [setNodes]);

  const addNode = React.useCallback((shape: FlowShape, position?: { x: number; y: number }): void => {
    if (!editing) {
      setNotice('Start editing this branch before changing the diagram.');
      return;
    }

    const center = position || screenToFlowPosition({
      x: (canvasRef.current?.getBoundingClientRect().left || 0) + (canvasRef.current?.clientWidth || 800) / 2,
      y: (canvasRef.current?.getBoundingClientRect().top || 0) + (canvasRef.current?.clientHeight || 500) / 2
    });
    const id = createId();
    setDirty(true);
    setNodes(current => current.concat({
      id,
      type: 'flowchart',
      position: center,
      data: { label: shapeLabels[shape], shape, fillColor: defaultNodeColor }
    }));
    if (selectedNodeId) {
      const autoEdge: IFlowEdge = {
        id: createId(),
        source: selectedNodeId,
        target: id,
        type: 'smoothstep',
        style: { stroke: '#526171', strokeWidth: 2 }
      };
      setEdges(current => current.concat(autoEdge));
    }
    setSelectedNodeId(id);
    setSelectedEdgeId(undefined);
  }, [editing, screenToFlowPosition, selectedNodeId, setEdges, setNodes]);

  const createDiagram = async (): Promise<void> => {
    const title = window.prompt('Name this flowchart:');
    if (!title?.trim()) {
      return;
    }

    const diagramId = createId();
    const branchId = createId();
    let lockAcquired = false;
    let documentSaved = false;
    setBusy(true);
    setError(undefined);
    try {
      await props.store.acquireLock(diagramId, branchId);
      lockAcquired = true;
      const newDocument: IDiagramDocument = {
        schemaVersion: 1,
        diagramId,
        branchId,
        title: title.trim(),
        branchName: 'Main',
        updatedAt: new Date().toISOString(),
        updatedBy: props.userDisplayName,
        nodes: [],
        edges: [],
        snapshots: []
      };
      await props.store.save(newDocument);
      documentSaved = true;
      setDocument(newDocument);
      setNodes([]);
      setEdges([]);
      setEditing(true);
      setDirty(false);
      setLockedBy(undefined);
      setHistoryIndex(-1);
      await refreshDocuments();
      setNotice('New flowchart created. Add shapes, then save your first revision.');
    } catch (reason) {
      let message = errorMessage(reason);
      if (lockAcquired && !documentSaved) {
        try {
          await props.store.releaseLock(diagramId, branchId);
        } catch (cleanupReason) {
          message += ` Lock cleanup also failed: ${errorMessage(cleanupReason)}`;
        }
      }
      setError(message);
    } finally {
      setBusy(false);
    }
  };

  const openDocument = async (item: IDiagramSummary): Promise<void> => {
    setBusy(true);
    setError(undefined);
    setNotice(undefined);
    try {
      const loaded = await props.store.load(item.fileName);
      const lock = await props.store.readLock(loaded.diagramId, loaded.branchId);
      setDocument(loaded);
      setNodes(loaded.nodes);
      setEdges(loaded.edges);
      setEditing(false);
      setDirty(false);
      setLockedBy(lock?.displayName || lock?.user);
      setHistoryIndex(loaded.snapshots.length - 1);
      setSelectedNodeId(undefined);
      setSelectedEdgeId(undefined);
    } catch (reason) {
      setError(errorMessage(reason));
    } finally {
      setBusy(false);
    }
  };

  const startEditing = async (): Promise<void> => {
    if (!document) {
      return;
    }

    setBusy(true);
    setError(undefined);
    try {
      await props.store.acquireLock(document.diagramId, document.branchId);
      setEditing(true);
      setLockedBy(undefined);
      setNotice('You have exclusive editing access to this branch.');
    } catch (reason) {
      setError(errorMessage(reason));
      if (reason instanceof DiagramLockError) {
        setLockedBy(reason.lock?.displayName || reason.lock?.user || 'another user');
      }
    } finally {
      setBusy(false);
    }
  };

  const saveRevision = async (
    summary?: string,
    revisionNodes: IFlowNode[] = nodes,
    revisionEdges: IFlowEdge[] = edges
  ): Promise<void> => {
    if (!document || !editing) {
      setNotice('Start editing this branch before saving.');
      return;
    }

    setBusy(true);
    setError(undefined);
    try {
      const revisionSummary = summary || `Saved revision ${document.snapshots.length + 1}`;
      const snapshot = createSnapshot(revisionNodes, revisionEdges, props.userDisplayName, revisionSummary);
      const saved: IDiagramDocument = {
        ...document,
        updatedAt: snapshot.createdAt,
        updatedBy: props.userDisplayName,
        nodes: snapshot.nodes,
        edges: snapshot.edges,
        snapshots: document.snapshots.concat(snapshot)
      };
      await props.store.save(saved);
      setDocument(saved);
      setNodes(saved.nodes);
      setEdges(saved.edges);
      setHistoryIndex(saved.snapshots.length - 1);
      setDirty(false);
      await refreshDocuments();
      setNotice(`Saved ${revisionSummary.toLocaleLowerCase()}.`);
    } catch (reason) {
      setError(errorMessage(reason));
    } finally {
      setBusy(false);
    }
  };

  const finishEditing = async (): Promise<void> => {
    if (!document || !editing) {
      return;
    }

    const confirmation = dirty
      ? 'Discard unsaved changes and release the exclusive branch lock?'
      : 'Finish editing and release the exclusive branch lock?';
    if (window.confirm(confirmation)) {
      setBusy(true);
      setError(undefined);
      try {
        await props.store.releaseLock(document.diagramId, document.branchId);
        setEditing(false);
        if (dirty) {
          setNodes(document.nodes);
          setEdges(document.edges);
          setNotice('Unsaved changes were discarded. Other users can now take over this branch.');
        } else {
          setNotice('Editing finished. Other users can now take over this branch.');
        }
        setDirty(false);
      } catch (reason) {
        setError(errorMessage(reason));
      } finally {
        setBusy(false);
      }
    }
  };

  const createBranch = async (): Promise<void> => {
    if (!document || !editing) {
      setNotice('Start editing before creating a branch.');
      return;
    }

    const branchName = window.prompt('Name the new branch:');
    if (!branchName?.trim()) {
      return;
    }

    const branchId = createId();
    let branchLockAcquired = false;
    let branchSaved = false;
    setBusy(true);
    setError(undefined);
    try {
      await props.store.acquireLock(document.diagramId, branchId);
      branchLockAcquired = true;
      const firstSnapshot = createSnapshot(
        nodes,
        edges,
        props.userDisplayName,
        `Created from ${document.branchName}`
      );
      const branch: IDiagramDocument = {
        ...document,
        branchId,
        parentBranchId: document.branchId,
        branchName: branchName.trim(),
        updatedAt: firstSnapshot.createdAt,
        updatedBy: props.userDisplayName,
        nodes: firstSnapshot.nodes,
        edges: firstSnapshot.edges,
        snapshots: [firstSnapshot]
      };
      await props.store.save(branch);
      branchSaved = true;
      setDocument(branch);
      setNodes(branch.nodes);
      setEdges(branch.edges);
      setEditing(true);
      setHistoryIndex(0);
      setDirty(false);
      await props.store.releaseLock(document.diagramId, document.branchId);
      await refreshDocuments();
      setNotice(`Created branch "${branch.branchName}".`);
    } catch (reason) {
      let message = errorMessage(reason);
      if (branchLockAcquired && !branchSaved) {
        try {
          await props.store.releaseLock(document.diagramId, branchId);
        } catch (cleanupReason) {
          message += ` New-branch lock cleanup also failed: ${errorMessage(cleanupReason)}`;
        }
      }
      setError(message);
    } finally {
      setBusy(false);
    }
  };

  const restoreRevision = async (): Promise<void> => {
    if (!document || !editing || historyIndex < 0 || !history[historyIndex]) {
      return;
    }

    const snapshot = history[historyIndex];
    await saveRevision(`Restored from revision ${historyIndex + 1}`, snapshot.nodes, snapshot.edges);
  };

  const exportPdf = async (): Promise<void> => {
    if (!canvasRef.current || nodes.length === 0) {
      setNotice('Add at least one shape before exporting a PDF.');
      return;
    }

    setBusy(true);
    setError(undefined);
    try {
      await fitView({ padding: 0.12, duration: 0 });
      await new Promise(resolve => window.setTimeout(resolve, 200));
      const viewport = canvasRef.current.querySelector('.react-flow__viewport');
      if (!(viewport instanceof HTMLElement)) {
        throw new Error('The diagram canvas is not ready for export.');
      }

      const image = await toPng(viewport, {
        backgroundColor: '#ffffff',
        pixelRatio: 2,
        cacheBust: true
      });
      const pdf = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a3' });
      const pageWidth = pdf.internal.pageSize.getWidth() - 24;
      const pageHeight = pdf.internal.pageSize.getHeight() - 34;
      const imageSize = pdf.getImageProperties(image);
      const scale = Math.min(pageWidth / imageSize.width, pageHeight / imageSize.height);
      const width = imageSize.width * scale;
      const height = imageSize.height * scale;
      pdf.setFontSize(13);
      pdf.text(document?.title || 'Flowchart draft', 12, 12);
      pdf.setFontSize(8);
      pdf.text(`Internal Use Only | Exported ${new Date().toLocaleString()}`, 12, 18);
      pdf.addImage(image, 'PNG', (pdf.internal.pageSize.getWidth() - width) / 2, 24, width, height);
      pdf.save(`${safeFileName(document?.title || 'flowchart')}.pdf`);
    } catch (reason) {
      setError(`PDF export failed: ${errorMessage(reason)}`);
    } finally {
      setBusy(false);
    }
  };

  const exportJson = (): void => {
    if (!document) {
      return;
    }

    const content = new Blob([JSON.stringify({ ...document, nodes, edges }, null, 2)], {
      type: 'application/json'
    });
    downloadBlob(content, `${safeFileName(document.title)}-${safeFileName(document.branchName)}.flow.json`);
  };

  const importJson = async (event: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file) {
      return;
    }

    setBusy(true);
    setError(undefined);
    const diagramId = createId();
    const branchId = createId();
    let lockAcquired = false;
    let documentSaved = false;
    try {
      const imported: unknown = JSON.parse(await file.text());
      if (!isImportedDiagram(imported)) {
        throw new Error('The selected file is not a supported flowchart document.');
      }

      await props.store.acquireLock(diagramId, branchId);
      lockAcquired = true;
      const snapshot = createSnapshot(
        imported.nodes,
        imported.edges,
        props.userDisplayName,
        'Imported from a JSON file'
      );
      const saved: IDiagramDocument = {
        schemaVersion: 1,
        diagramId,
        branchId,
        title: imported.title || file.name.replace(/\.flow\.json$/i, ''),
        branchName: 'Main',
        updatedAt: snapshot.createdAt,
        updatedBy: props.userDisplayName,
        nodes: snapshot.nodes,
        edges: snapshot.edges,
        snapshots: [snapshot]
      };
      await props.store.save(saved);
      documentSaved = true;
      setDocument(saved);
      setNodes(saved.nodes);
      setEdges(saved.edges);
      setEditing(true);
      setLockedBy(undefined);
      setHistoryIndex(0);
      setDirty(false);
      setSelectedNodeId(undefined);
      setSelectedEdgeId(undefined);
      await refreshDocuments();
      setNotice('Imported diagram and saved it as a new SharePoint flowchart.');
    } catch (reason) {
      let message = errorMessage(reason);
      if (lockAcquired && !documentSaved) {
        try {
          await props.store.releaseLock(diagramId, branchId);
        } catch (cleanupReason) {
          message += ` Lock cleanup also failed: ${errorMessage(cleanupReason)}`;
        }
      }
      setError(message);
    } finally {
      setBusy(false);
    }
  };

  const duplicateAt = (nodeId: string, clientX: number, clientY: number): void => {
    if (!editing) {
      setNotice('Start editing before duplicating shapes.');
      return;
    }
    const original = nodes.find(node => node.id === nodeId);
    if (!original) {
      return;
    }
    const position = screenToFlowPosition({ x: clientX, y: clientY });
    const duplicate: IFlowNode = {
      ...original,
      id: createId(),
      position: { x: position.x - 70, y: position.y - 30 },
      selected: false,
      data: { ...original.data, label: `${original.data.label} copy` }
    };
    setNodes(current => current.concat(duplicate));
    setDirty(true);
    setSelectedNodeId(duplicate.id);
  };

  const onPointerDownCapture = (event: React.PointerEvent<HTMLDivElement>): void => {
    if (event.button !== 2) {
      return;
    }
    const nodeElement = (event.target as HTMLElement).closest<HTMLElement>('.react-flow__node');
    const nodeId = nodeElement?.dataset.id;
    if (!nodeId) {
      return;
    }
    setRightDrag({
      pointerId: event.pointerId,
      nodeId,
      startX: event.clientX,
      startY: event.clientY
    });
    event.currentTarget.setPointerCapture(event.pointerId);
  };

  const onPointerUpCapture = (event: React.PointerEvent<HTMLDivElement>): void => {
    if (!rightDrag || rightDrag.pointerId !== event.pointerId) {
      return;
    }
    const movement = Math.hypot(event.clientX - rightDrag.startX, event.clientY - rightDrag.startY);
    if (movement > 12) {
      duplicateAt(rightDrag.nodeId, event.clientX, event.clientY);
    }
    setRightDrag(undefined);
  };

  const onKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    if (event.target instanceof HTMLElement &&
      ['INPUT', 'TEXTAREA', 'SELECT', 'BUTTON'].indexOf(event.target.tagName) !== -1) {
      return;
    }

    if (event.key === 'Delete' || event.key === 'Backspace') {
      if (selectedNodeId && editing) {
        event.preventDefault();
        setNodes(current => current.filter(node => node.id !== selectedNodeId));
        setEdges(current => current.filter(edge => edge.source !== selectedNodeId && edge.target !== selectedNodeId));
        setDirty(true);
        setSelectedNodeId(undefined);
      } else if (selectedEdgeId && editing) {
        event.preventDefault();
        setEdges(current => current.filter(edge => edge.id !== selectedEdgeId));
        setDirty(true);
        setSelectedEdgeId(undefined);
      }
      return;
    }

    const directions: Record<string, { x: number; y: number }> = {
      ArrowLeft: { x: 80, y: 0 },
      ArrowRight: { x: -80, y: 0 },
      ArrowUp: { x: 0, y: 80 },
      ArrowDown: { x: 0, y: -80 }
    };
    const direction = directions[event.key];
    if (direction && canvasRef.current?.contains(event.target as Node)) {
      event.preventDefault();
      const viewport = getViewport();
      runAsync(() => setViewport({ ...viewport, x: viewport.x + direction.x, y: viewport.y + direction.y }));
    }
  };

  const cycleEdgeStyle = (edgeId: string | undefined = selectedEdgeId): void => {
    if (!edgeId || !editing) {
      return;
    }
    const options = [
      { strokeDasharray: undefined, strokeWidth: 2, arrow: false },
      { strokeDasharray: '6 4', strokeWidth: 2, arrow: false },
      { strokeDasharray: undefined, strokeWidth: 2, arrow: true },
      { strokeDasharray: undefined, strokeWidth: 4, arrow: true }
    ];
    const edge = edges.find(item => item.id === edgeId);
    const currentIndex = options.findIndex(option =>
      (option.strokeDasharray || '') === (edge?.style?.strokeDasharray || '') &&
      option.strokeWidth === (edge?.style?.strokeWidth || 2) &&
      option.arrow === Boolean(edge?.markerEnd)
    );
    const next = options[(currentIndex + 1) % options.length];
    setEdges(current => current.map(item => item.id === edgeId
      ? {
        ...item,
        style: { ...item.style, strokeDasharray: next.strokeDasharray, strokeWidth: next.strokeWidth },
        markerEnd: next.arrow ? { type: MarkerType.ArrowClosed } : undefined
      }
      : item));
    setDirty(true);
  };

  const onConnect = React.useCallback((connection: Connection): void => {
    if (!editing) {
      return;
    }
    setEdges(current => addEdge({
      ...connection,
      type: 'smoothstep',
      style: { stroke: '#526171', strokeWidth: 2 }
    }, current));
    setDirty(true);
  }, [editing, setEdges]);

  const openRadialMenu = (event: React.MouseEvent<HTMLDivElement>): void => {
    const target = event.target as HTMLElement;
    if (!target.closest('.react-flow__pane')) {
      return;
    }
    const bounds = canvasRef.current?.getBoundingClientRect();
    if (bounds) {
      setRadialMenu({ x: event.clientX - bounds.left, y: event.clientY - bounds.top });
    }
  };

  const jumpToNode = (node: IFlowNode): void => {
    setSelectedNodeId(node.id);
    runAsync(() => setCenter(node.position.x + (node.width || 140) / 2, node.position.y + (node.height || 60) / 2, {
      zoom: 1.25,
      duration: 300
    }));
  };

  const radialFlowPosition = (): { x: number; y: number } => {
    const bounds = canvasRef.current?.getBoundingClientRect();
    return screenToFlowPosition({
      x: (bounds?.left || 0) + (radialMenu?.x || 0),
      y: (bounds?.top || 0) + (radialMenu?.y || 0)
    });
  };

  const importSummary = (item: IDiagramSummary): string =>
    `${item.title} — ${item.branchName} (${new Date(item.updatedAt).toLocaleDateString()})`;

  return (
    <div className={styles.app} onKeyDown={onKeyDown}>
      <header className={styles.header}>
        <div className={styles.brand}>
          <div className={styles.logo}>F</div>
          <div>
            <h1>Flow Chart Drafting Tool</h1>
            <span>INTERNAL USE ONLY · DRAFT / SANDBOX</span>
          </div>
        </div>
        <div className={styles.actions}>
          <button type="button" className={styles.secondaryButton} onClick={() => runAsync(createDiagram)} disabled={busy || editing}>
            New flowchart
          </button>
          <button type="button" className={styles.secondaryButton} onClick={() => importRef.current?.click()} disabled={busy || editing}>
            Import JSON
          </button>
          <input ref={importRef} type="file" accept=".json,.flow.json,application/json" hidden disabled={busy || editing} onChange={event => runAsync(() => importJson(event))} />
          {editing ? (
            <>
              <button type="button" className={styles.primaryButton} onClick={() => runAsync(saveRevision)} disabled={busy}>
                {busy ? 'Working…' : 'Save revision'}
              </button>
              <button type="button" className={styles.secondaryButton} onClick={() => runAsync(createBranch)} disabled={busy}>
                New branch
              </button>
              <button type="button" className={styles.secondaryButton} onClick={() => runAsync(finishEditing)} disabled={busy}>
                Finish editing
              </button>
            </>
          ) : document ? (
            <button type="button" className={styles.primaryButton} onClick={() => runAsync(startEditing)} disabled={busy || !!lockedBy}>
              {lockedBy ? `Editing by ${lockedBy}` : 'Start editing'}
            </button>
          ) : null}
          <button type="button" className={styles.secondaryButton} onClick={() => runAsync(exportPdf)} disabled={busy || !document}>
            Download PDF
          </button>
          <button type="button" className={styles.secondaryButton} onClick={exportJson} disabled={!document}>
            Download JSON
          </button>
        </div>
      </header>

      <div className={styles.documentBar}>
        <label>
          Open from SharePoint
          <select
            value={document ? `${document.diagramId}--${document.branchId}.flow.json` : ''}
            disabled={busy || editing}
            onChange={event => {
              const selected = documents.find(item => item.fileName === event.target.value);
              if (selected) {
                runAsync(() => openDocument(selected));
              }
            }}
          >
            <option value="">Select a flowchart branch…</option>
            {documents.map(item => (
              <option key={item.fileName} value={item.fileName}>{importSummary(item)}</option>
            ))}
          </select>
        </label>
        <div className={styles.documentTitle}>
          <strong>{document?.title || 'Untitled flowchart'}</strong>
          {document &&           <span>{document.branchName} · {editing ? `Editing as ${props.userDisplayName}${dirty ? ' · Unsaved changes' : ''}` : 'Read only'}</span>}
        </div>
        <label className={styles.search}>
          <span>Find in diagram</span>
          <input value={search} onChange={event => setSearch(event.target.value)} placeholder="Search node text…" />
        </label>
      </div>

      {(error || notice) && (
        <div className={error ? styles.errorBanner : styles.noticeBanner} role={error ? 'alert' : 'status'}>
          <span>{error || notice}</span>
          <button type="button" onClick={() => { setError(undefined); setNotice(undefined); }} aria-label="Dismiss message">×</button>
        </div>
      )}

      <div className={styles.workspace}>
        <aside className={styles.palette}>
          <h2>Shapes</h2>
          <p>Click to add to canvas</p>
          {(Object.keys(shapeLabels) as FlowShape[]).map(shape => (
            <button key={shape} type="button" onClick={() => addNode(shape)} disabled={!editing}>
              <span className={`${styles.shapePreview} ${styles[shape]}`} />
              {shapeLabels[shape]}
            </button>
          ))}
          {matchingNodes.length > 0 && (
            <section className={styles.searchResults}>
              <h3>Matches ({matchingNodes.length})</h3>
              {matchingNodes.map(node => (
                <button key={node.id} type="button" onClick={() => jumpToNode(node)}>
                  {node.data.label}
                </button>
              ))}
            </section>
          )}
        </aside>

        <main
          className={styles.canvas}
          ref={canvasRef}
          tabIndex={0}
          onContextMenu={event => event.preventDefault()}
          onPointerDownCapture={onPointerDownCapture}
          onPointerUpCapture={onPointerUpCapture}
          onDoubleClick={openRadialMenu}
        >
          <ReactFlow<IFlowNode, IFlowEdge>
            nodes={nodes}
            edges={edges}
            nodeTypes={nodeTypes}
            onNodesChange={changes => {
              onNodesChange(changes);
              if (editing && changes.some(change => change.type !== 'select' && change.type !== 'dimensions')) {
                setDirty(true);
              }
            }}
            onEdgesChange={changes => {
              onEdgesChange(changes);
              if (editing && changes.some(change => change.type !== 'select')) {
                setDirty(true);
              }
            }}
            onConnect={onConnect}
            onNodeClick={(_, node) => { setSelectedNodeId(node.id); setSelectedEdgeId(undefined); }}
            onNodeDoubleClick={(_, node) => {
              if (editing) {
                const label = window.prompt('Edit shape text:', node.data.label);
                if (label !== null) {
                  changeNode(node.id, { label });
                }
              }
            }}
            onEdgeClick={(_, edge) => {
              setSelectedEdgeId(edge.id);
              setSelectedNodeId(undefined);
              cycleEdgeStyle(edge.id);
            }}
            onPaneClick={() => { setSelectedNodeId(undefined); setSelectedEdgeId(undefined); setRadialMenu(undefined); }}
            nodesDraggable={editing}
            nodesConnectable={editing}
            elementsSelectable
            snapToGrid
            snapGrid={[20, 20]}
            fitView
            fitViewOptions={{ padding: 0.2 }}
            minZoom={0.15}
            maxZoom={2.5}
            zoomOnScroll
            zoomOnPinch
            panOnDrag={[0]}
            deleteKeyCode={null}
            selectionOnDrag={false}
          >
            <Background variant={BackgroundVariant.Dots} gap={20} size={1} color="#cbd5e1" />
            <Controls />
            <MiniMap nodeColor={node => (node.data as IFlowNodeData).fillColor} />
          </ReactFlow>

          {radialMenu && (
            <div
              className={styles.radialMenu}
              style={{ left: radialMenu.x, top: radialMenu.y }}
              role="menu"
              onDoubleClick={event => event.stopPropagation()}
            >
              {([
                { label: 'Process', action: () => addNode('process', radialFlowPosition()) },
                { label: 'Decision', action: () => addNode('decision', radialFlowPosition()) },
                { label: 'Text', action: () => addNode('text', radialFlowPosition()) },
                { label: 'Start / End', action: () => addNode('startEnd', radialFlowPosition()) },
                {
                  label: 'Color',
                  action: () => {
                    if (selectedNodeId) {
                      const colors = ['#e8f1fb', '#e3f4e8', '#fff1d6', '#fce4e4', '#eee7fa'];
                      const currentIndex = colors.indexOf(selectedNode?.data.fillColor || defaultNodeColor);
                      changeNode(selectedNodeId, { fillColor: colors[(currentIndex + 1) % colors.length] });
                    }
                  }
                },
                {
                  label: 'Delete',
                  action: () => {
                    if (selectedNodeId && editing) {
                      setNodes(current => current.filter(node => node.id !== selectedNodeId));
                      setEdges(current => current.filter(edge => edge.source !== selectedNodeId && edge.target !== selectedNodeId));
                      setDirty(true);
                    }
                    setRadialMenu(undefined);
                  }
                }
              ] as Array<{ label: string; action: () => void }>).map((item, index, options) => {
                const angle = (index / options.length) * Math.PI * 2 - Math.PI / 2;
                return (
                  <button
                    key={item.label}
                    type="button"
                    role="menuitem"
                    style={{ left: `${Math.cos(angle) * 78}px`, top: `${Math.sin(angle) * 78}px` }}
                    onClick={() => { item.action(); setRadialMenu(undefined); }}
                    disabled={!editing}
                  >
                    {item.label}
                  </button>
                );
              })}
            </div>
          )}
        </main>

        <aside className={styles.inspector}>
          <h2>{selectedNode ? 'Shape details' : selectedEdge ? 'Connector style' : 'Diagram details'}</h2>
          {selectedNode ? (
            <>
              <label>
                Text
                <textarea value={selectedNode.data.label} onChange={event => changeNode(selectedNode.id, { label: event.target.value })} disabled={!editing} />
              </label>
              <label>
                Shape
                <select
                  value={selectedNode.data.shape}
                  disabled={!editing}
                  onChange={event => changeNode(selectedNode.id, { shape: event.target.value as FlowShape })}
                >
                  {(Object.keys(shapeLabels) as FlowShape[]).map(shape => <option key={shape} value={shape}>{shapeLabels[shape]}</option>)}
                </select>
              </label>
              <label>
                Fill color
                <input type="color" value={selectedNode.data.fillColor} onChange={event => changeNode(selectedNode.id, { fillColor: event.target.value })} disabled={!editing} />
              </label>
              <label>
                Link URL
                <input
                  type="url"
                  value={selectedNode.data.url || ''}
                  placeholder="https://…"
                  onChange={event => changeNode(selectedNode.id, { url: event.target.value })}
                  disabled={!editing}
                />
              </label>
              <button
                type="button"
                className={styles.dangerButton}
                disabled={!editing}
                onClick={() => {
                  setNodes(current => current.filter(node => node.id !== selectedNode.id));
                  setEdges(current => current.filter(edge => edge.source !== selectedNode.id && edge.target !== selectedNode.id));
                  setDirty(true);
                  setSelectedNodeId(undefined);
                }}
              >
                Delete shape
              </button>
            </>
          ) : selectedEdge ? (
            <>
              <p>Click the connector to cycle through line styles.</p>
              <button type="button" className={styles.secondaryButton} disabled={!editing} onClick={() => cycleEdgeStyle()}>
                Change line style
              </button>
              <button type="button" className={styles.dangerButton} disabled={!editing} onClick={() => {
                setEdges(current => current.filter(edge => edge.id !== selectedEdge.id));
                setDirty(true);
              }}>
                Delete connector
              </button>
            </>
          ) : (
            <p>Select a shape or connector to edit its properties. Right-drag a shape to duplicate it.</p>
          )}
          {document && (
            <section className={styles.history}>
              <h3>Revision history</h3>
              {history.length ? (
                <>
                  <label>
                    <span>Revision {historyIndex + 1} of {history.length}</span>
                    <input
                      type="range"
                      min={0}
                      max={history.length - 1}
                      value={Math.max(0, historyIndex)}
                      onChange={event => {
                        const index = Number(event.target.value);
                        const snapshot = history[index];
                        setHistoryIndex(index);
                        setDirty(index !== history.length - 1);
                        if (snapshot) {
                          setNodes(snapshot.nodes);
                          setEdges(snapshot.edges);
                        }
                      }}
                    />
                  </label>
                  <div className={styles.revisionInfo}>
                    <strong>{history[historyIndex]?.summary}</strong>
                    <span>{history[historyIndex] && new Date(history[historyIndex].createdAt).toLocaleString()}</span>
                    <span>{history[historyIndex]?.createdBy}</span>
                  </div>
                  <button type="button" className={styles.secondaryButton} disabled={!editing} onClick={() => runAsync(restoreRevision)}>
                    Restore as new revision
                  </button>
                  <ol className={styles.revisionList}>
                    {history.map((snapshot, index) => (
                      <li key={snapshot.id}>
                        <button type="button" className={index === historyIndex ? styles.activeRevision : ''} onClick={() => {
                          setHistoryIndex(index);
                          setDirty(index !== history.length - 1);
                          setNodes(snapshot.nodes);
                          setEdges(snapshot.edges);
                        }}>
                          R{index + 1} · {snapshot.summary}
                        </button>
                      </li>
                    ))}
                  </ol>
                </>
              ) : (
                <p>No saved revisions yet.</p>
              )}
            </section>
          )}
        </aside>
      </div>
    </div>
  );
}

export default function FlowChartEditor(props: IFlowChartEditorProps): React.ReactElement {
  return (
    <ReactFlowProvider>
      <EditorSurface {...props} />
    </ReactFlowProvider>
  );
}

function errorMessage(reason: unknown): string {
  return reason instanceof Error ? reason.message : String(reason);
}

function safeFileName(value: string): string {
  return value.trim().split('').map(character => {
    const code = character.charCodeAt(0);
    return code < 32 || '<>:"/\\|?*'.indexOf(character) !== -1 ? '-' : character;
  }).join('').replace(/\s+/g, '-').slice(0, 100) || 'flowchart';
}

function safeLink(value: string | undefined): string | undefined {
  if (!value) {
    return undefined;
  }
  try {
    const url = new URL(value);
    return url.protocol === 'https:' && !url.username && !url.password ? url.href : undefined;
  } catch {
    return undefined;
  }
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function isImportedDiagram(value: unknown): value is Pick<IDiagramDocument, 'title' | 'nodes' | 'edges'> {
  return Boolean(value && typeof value === 'object' &&
    typeof (value as IDiagramDocument).title === 'string' &&
    Array.isArray((value as IDiagramDocument).nodes) &&
    (value as IDiagramDocument).nodes.every(node =>
      Boolean(node && typeof node.id === 'string' &&
        typeof node.position?.x === 'number' &&
        typeof node.position?.y === 'number' &&
        typeof node.data?.label === 'string' &&
        typeof node.data?.fillColor === 'string' &&
        /^#[0-9a-f]{6}$/i.test(node.data.fillColor) &&
        ['startEnd', 'process', 'decision', 'data', 'text'].indexOf(node.data.shape) !== -1)) &&
    Array.isArray((value as IDiagramDocument).edges) &&
    (value as IDiagramDocument).edges.every(edge =>
      Boolean(edge && typeof edge.id === 'string' &&
        typeof edge.source === 'string' &&
        typeof edge.target === 'string')));
}
