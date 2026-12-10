import { describe, expect, it } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';
import { isWorkspaceData } from './storage';

describe('workspace import validation', () => {
  it('accepts a complete workspace fixture', () => {
    expect(isWorkspaceData(freshDemoWorkspace())).toBe(true);
  });

  it('rejects an incomplete monthly realization array', () => {
    const workspace = freshDemoWorkspace();
    const firstActivity = workspace.activities[0];
    if (!firstActivity) throw new Error('Demo activity fixture is missing.');
    firstActivity.monthlyRealization.atk = [100, 200];

    expect(isWorkspaceData(workspace)).toBe(false);
  });

  it('rejects negative financial values', () => {
    const workspace = freshDemoWorkspace();
    const firstActivity = workspace.activities[0];
    const firstItem = firstActivity?.items[0];
    if (!firstItem) throw new Error('Demo budget item fixture is missing.');
    firstItem.unitPrice = -1;

    expect(isWorkspaceData(workspace)).toBe(false);
  });
});
