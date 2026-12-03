export interface HistoryAction {
  label: string;
  undo(): void;
  redo(): void;
}

export class History {
  private undoStack: HistoryAction[] = [];
  private redoStack: HistoryAction[] = [];
  private limit: number;

  constructor(limit = 500) {
    this.limit = limit;
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  get undoLength(): number {
    return this.undoStack.length;
  }

  get redoLength(): number {
    return this.redoStack.length;
  }

  /** 调用方已经执行了动作，这里只入栈并清空 redo */
  push(action: HistoryAction): void {
    this.undoStack.push(action);
    this.redoStack = [];
    while (this.undoStack.length > this.limit) this.undoStack.shift();
  }

  undo(): HistoryAction | null {
    const action = this.undoStack.pop();
    if (!action) return null;
    action.undo();
    this.redoStack.push(action);
    return action;
  }

  redo(): HistoryAction | null {
    const action = this.redoStack.pop();
    if (!action) return null;
    action.redo();
    this.undoStack.push(action);
    return action;
  }

  clear(): void {
    this.undoStack = [];
    this.redoStack = [];
  }
}