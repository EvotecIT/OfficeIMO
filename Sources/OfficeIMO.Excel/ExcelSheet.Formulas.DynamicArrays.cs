namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        private sealed class DynamicArrayPlan {
            internal FixedArrayOwner Owner = null!;
            internal FormulaArrayValue? Array;
            internal int Top, Left, Bottom, Right;
            internal int ErrorSubtype;
            internal int ErrorColumns, ErrorRows;
        }

        private bool TryGetDynamicArrayPlan(ExcelFormulaCell cell, out DynamicArrayPlan plan) {
            plan = null!;
            return _formulaEvaluationCache != null && cell.Reference is string reference
                && ArrayCalculationContexts.GetOrCreateValue(_formulaEvaluationCache).DynamicPlans.TryGetValue(
                    GetFormulaEvaluationCacheKey(reference), out plan!);
        }

        private void PlanDynamicArrayOwners() {
            var context = GetFixedArraySheetIndex();
            if (context.DynamicOwnersPlanned) return;
            context.PlanningDynamicOwners = true;
            FormulaEvaluationGuardState guard = _formulaEvaluationGuardState!;
            // A chain that unwinds while an owner is planned must not mark the formula that asked for the plan as blocked:
            // reading the spill afterwards tells that formula whether its owner could be calculated.
            var frames = _formulaEvaluationDepthFrames;
            var boundary = FormulaEvaluationDepthFrame.Rent();
            frames?.Push(boundary);
            var previousEvaluation = guard.BeginIndependentEvaluation();
            try {
                IReadOnlyList<FixedArrayOwner> pending = context.DynamicOwners;
                while (pending.Count != 0) {
                    var deferred = new List<FixedArrayOwner>();
                    foreach (FixedArrayOwner owner in pending) {
                        context.DynamicOwnerProbePending = false;
                        if (!TryEvaluateFormulaCellValue(owner.Cell, out _) && context.DynamicOwnerProbePending) deferred.Add(owner);
                    }
                    if (deferred.Count == pending.Count) {
                        context.DeferredDynamicOwners = deferred;
                        break;
                    }
                    pending = deferred;
                }
                context.DynamicOwnersPlanned = true;
            } finally {
                guard.EndIndependentEvaluation(previousEvaluation);
                if (frames != null) {
                    frames.Pop();
                    if (frames.Count > 0) frames.Peek().IncludeChild(boundary.MaximumChildDepth);
                }
                FormulaEvaluationDepthFrame.Return(boundary);
                context.PlanningDynamicOwners = false;
                context.DynamicOwnerProbePending = false;
            }
        }

        private bool TryPlanDynamicArray(FixedArrayOwner owner, FormulaArrayValue array,
            out FormulaArgumentValue result) {
            result = default;
            if (array.Length > MaxFormulaArrayCells) return false;
            var context = ArrayCalculationContexts.GetOrCreateValue(_formulaEvaluationCache!);
            var index = GetFixedArraySheetIndex();
            TryCaptureOriginalDynamicSpillCaches();
            int top = owner.Top, left = owner.Left;
            long bottom = (long)top + array.Rows - 1, right = (long)left + array.Columns - 1;
            var plan = new DynamicArrayPlan {
                Owner = owner, Top = top, Left = left,
                Bottom = bottom <= ExcelA1.MaxRows ? (int)bottom : top,
                Right = right <= ExcelA1.MaxColumns ? (int)right : left,
                ErrorColumns = right <= ExcelA1.MaxColumns ? array.Columns - 1 : 0,
                ErrorRows = bottom <= ExcelA1.MaxRows ? array.Rows - 1 : 0
            };
            if (bottom > ExcelA1.MaxRows || right > ExcelA1.MaxColumns) {
                plan.ErrorSubtype = 3;
            } else {
                var target = (top, left, plan.Bottom, plan.Right);
                if (EnumerateMergedRanges()
                    .Any(merge => TryFixedArrayBounds(merge,
                        out int mr1, out int mc1, out int mr2, out int mc2)
                        && RangesOverlapInclusive(target, (mr1, mc1, mr2, mc2)))) {
                    plan.ErrorSubtype = 6;
                } else if (EnumerateTableRanges().Any(tableRange =>
                    TryFixedArrayBounds(tableRange,
                        out int tr1, out int tc1, out int tr2, out int tc2)
                    && RangesOverlapInclusive(target, (tr1, tc1, tr2, tc2)))) {
                    plan.ErrorSubtype = 1;
                } else if (index.Owners.Any(fixedOwner => RangesOverlapInclusive(target,
                    (fixedOwner.Top, fixedOwner.Left, fixedOwner.Bottom, fixedOwner.Right)))) {
                    plan.ErrorSubtype = 1;
                } else {
                    for (int row = top; row <= plan.Bottom && plan.ErrorSubtype == 0; row++)
                        for (int column = left; column <= plan.Right; column++) {
                            if (row == top && column == left) continue;
                            long key = DynamicCellKey(row, column);
                            if (index.DynamicCells.ContainsKey(key)
                                || index.Cells.TryGetValue(key, out ExcelFormulaCell cell)
                                && IsDynamicSpillObstacle(owner, cell, row, column,
                                    array.Values[(row - top) * array.Columns + column - left])) {
                                plan.ErrorSubtype = 1;
                                break;
                            }
                        }
                }
                if (plan.ErrorSubtype == 0) {
                    for (int row = owner.Top; row <= owner.Bottom && plan.ErrorSubtype == 0; row++)
                        for (int column = owner.Left; column <= owner.Right; column++) {
                            if (row == owner.Top && column == owner.Left
                                || row <= plan.Bottom && column <= plan.Right) continue;
                            long key = DynamicCellKey(row, column);
                            if (index.Cells.TryGetValue(key, out ExcelFormulaCell oldCell)
                                && !IsOwnedDynamicSpillCachedCell(oldCell, key)) {
                                plan.ErrorSubtype = 1;
                                break;
                            }
                        }
                }
            }
            context.DynamicPlans[GetFormulaEvaluationCacheKey(owner.Cell.Reference!)] = plan;
            if (plan.ErrorSubtype != 0) {
                result = FormulaArgumentValue.Error("#SPILL!");
                RetireOldDynamicChildren(plan);
                return true;
            }
            plan.Array = array;
            context.Results[GetFormulaEvaluationCacheKey(owner.Cell.Reference!)] = array;
            for (int row = top; row <= plan.Bottom; row++)
                for (int column = left; column <= plan.Right; column++)
                    if (row != top || column != left) {
                        index.DynamicCells[DynamicCellKey(row, column)] =
                            array.Values[(row - top) * array.Columns + column - left];
                        index.DynamicRetiredCells.Remove(DynamicCellKey(row, column));
                    }
            index.IncludeInExtent(plan.Bottom, plan.Right);
            RetireOldDynamicChildren(plan);
            result = array.First;
            return true;
        }

        private void RetireOldDynamicChildren(DynamicArrayPlan plan) {
            FixedArrayOwner owner = plan.Owner;
            FixedArraySheetIndex index = GetFixedArraySheetIndex();
            for (int row = owner.Top; row <= owner.Bottom; row++)
                for (int column = owner.Left; column <= owner.Right; column++) {
                    if (row == owner.Top && column == owner.Left) continue;
                    if (plan.Array != null && row <= plan.Bottom && column <= plan.Right) continue;
                    long key = DynamicCellKey(row, column);
                    // This owner's new range was skipped, so any planned value here belongs to another spill.
                    if (index.DynamicCells.ContainsKey(key)) continue;
                    if (index.Cells.TryGetValue(key, out ExcelFormulaCell oldCell)
                        && !IsOwnedDynamicSpillCachedCell(oldCell, key)) continue;
                    index.DynamicRetiredCells.Add(key);
                }
        }

        private bool TryResolveDynamicArrayChild(FixedArraySheetIndex context, int row, int column, out FormulaArgumentValue result) {
            result = default;
            long key = DynamicCellKey(row, column);
            if (_formulaCalculationContext?.IterationPreview != null) {
                if (context.DynamicCells.TryGetValue(key, out result)) return true;
                if (context.DynamicRetiredCells.Contains(key)) return true;
            }
            if (_formulaCalculationContext?.CircularSweepInputs != null || _formulaCalculationContext?.IterationPreview != null) {
                // A spill child is not a scalar dependency in the circular group's graph.
                // Leave planning to the ordinary calculation pass.
                bool occupied = context.Cells.TryGetValue(key, out ExcelFormulaCell stored) && stored.HasContent;
                if (context.DynamicCells.ContainsKey(key) || context.DynamicRetiredCells.Contains(key)
                    || context.DynamicOwners.Any(owner => row >= owner.Top && column >= owner.Left
                        && (row <= owner.Bottom && column <= owner.Right
                            || !occupied && !TryGetDynamicArrayPlan(owner.Cell, out _)
                                && CanDynamicOwnerReachCell(owner, row, column)))) {
                    BlockCurrentFormulaByDependencyGuard();
                    result = FormulaArgumentValue.UnresolvedFormula();
                    return true;
                }
                return false;
            }
            if (context.DynamicCells.TryGetValue(key, out result)) return true;
            // Occupied cells outside the original spill bounds can only block
            // an expanding spill. Reading one must not evaluate unrelated owners.
            FixedArrayOwner? originalOwner = null;
            if (context.Cells.TryGetValue(key, out ExcelFormulaCell existing) && existing.HasContent) {
                foreach (FixedArrayOwner owner in context.DynamicOwners) {
                    if (row < owner.Top || row > owner.Bottom || column < owner.Left || column > owner.Right) continue;
                    originalOwner = owner;
                    break;
                }
                if (originalOwner == null) return false;
            }
            if (!context.DynamicOwnersPlanned && !context.PlanningDynamicOwners) {
                bool ownerAlreadyEvaluating = false;
                foreach (FixedArrayOwner owner in context.DynamicOwners) {
                    if (_formulaEvaluationStack?.Contains(GetFormulaEvaluationCacheKey(owner.Cell.Reference!)) != true) continue;
                    ownerAlreadyEvaluating = true;
                    break;
                }
                if (!ownerAlreadyEvaluating) PlanDynamicArrayOwners();
            }
            bool pendingPrecedent = false;
            if (!context.DynamicOwnersPlanned) {
                for (int i = context.DynamicOwners.Count - 1; i >= 0; i--) {
                    FixedArrayOwner owner = context.DynamicOwners[i];
                    if (!CanDynamicOwnerReachCell(owner, row, column)) continue;
                    string anchor = owner.Cell.Reference!;
                    if (_formulaEvaluationStack?.Contains(GetFormulaEvaluationCacheKey(anchor)) == true) {
                        // A probe that cannot establish ownership must wait. A known
                        // precedent can still use an ordinary blank beyond a caller's old spill.
                        pendingPrecedent |= (context.DynamicOwnerProbeDepth != 0 || row <= owner.Bottom && column <= owner.Right)
                            && !string.Equals(anchor, _formulaEvaluationCellReference, StringComparison.OrdinalIgnoreCase);
                        continue;
                    }
                    if (TryProbeDynamicArrayChild(context, owner, key, out result, out bool probePending)) return true;
                    pendingPrecedent |= probePending;
                }
            }
            if (context.DynamicCells.TryGetValue(key, out result)) return true;
            if (context.DynamicRetiredCells.Contains(key)) return true;
            if (originalOwner != null && !TryGetDynamicArrayPlan(originalOwner.Cell, out _)) {
                TryCaptureOriginalDynamicSpillCaches(context);
                if (!IsOwnedDynamicSpillCachedCell(existing, key)) return false;
                result = FormulaArgumentValue.UnresolvedFormula();
                return true;
            }
            if (pendingPrecedent || context.DeferredDynamicOwners?.Any(owner =>
                owner != originalOwner && !TryGetDynamicArrayPlan(owner.Cell, out _) && CanDynamicOwnerReachCell(owner, row, column)
                && !string.Equals(owner.Cell.Reference, _formulaEvaluationCellReference, StringComparison.OrdinalIgnoreCase)) == true) {
                context.DynamicOwnerProbePending = true;
                result = FormulaArgumentValue.UnresolvedFormula();
                return true;
            }
            return false;
        }

        private static bool CanDynamicOwnerReachCell(FixedArrayOwner owner, int row, int column) {
            int rows = row - owner.Top + 1, columns = column - owner.Left + 1;
            return rows > 0 && columns > 0 && (long)rows * columns <= MaxFormulaArrayCells
                && (!owner.KnownRows.HasValue || rows <= owner.KnownRows)
                && (!owner.KnownColumns.HasValue || columns <= owner.KnownColumns);
        }

        private bool TryProbeDynamicArrayChild(FixedArraySheetIndex index, FixedArrayOwner owner, long key,
            out FormulaArgumentValue result, out bool pending) {
            // A blank can belong to any earlier owner. Failure to evaluate an
            // unrelated owner does not make the reader circular or unresolved.
            var frames = _formulaEvaluationDepthFrames!;
            var guard = _formulaEvaluationGuardState!;
            var boundary = FormulaEvaluationDepthFrame.Rent();
            bool previouslyBlocked = guard.DependencyGuardBlocked;
            bool previouslyPending = index.DynamicOwnerProbePending;
            index.DynamicOwnerProbePending = false;
            frames.Push(boundary);
            index.DynamicOwnerProbeDepth++;
            bool found = false;
            var previousEvaluation = guard.BeginIndependentEvaluation();
            try {
                TryEvaluateFormulaCellValue(owner.Cell, out _);
                found = index.DynamicCells.TryGetValue(key, out result);
                pending = !found && index.DynamicOwnerProbePending && !TryGetDynamicArrayPlan(owner.Cell, out _);
                return found;
            } finally {
                guard.EndIndependentEvaluation(previousEvaluation);
                index.DynamicOwnerProbeDepth--;
                frames.Pop();
                guard.DependencyGuardBlocked = previouslyBlocked;
                index.DynamicOwnerProbePending = previouslyPending;
                if (found && frames.Count > 0) frames.Peek().IncludeChild(boundary.MaximumChildDepth);
                FormulaEvaluationDepthFrame.Return(boundary);
            }
        }
    }
}
