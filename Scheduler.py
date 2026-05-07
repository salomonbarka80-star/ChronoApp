from ortools.sat.python import cp_model
import itertools
import sys

def schedule(intern_names, num_activities, task_info, work_dates, activities, debug=False):
    """
    Preallocates durations per-intern by round-robin across their unfilled tasks
    (each gets >=1 day and all available days used), then schedules dates with
    the same constraints as before (capacities, minimize overlaps, prefilled-last).

    NOTE: Tasks that have an originally-filled duration (orig_duration_filled[t] == True)
    are NOT counted toward activity capacity constraints.
    """
    try:
        I = len(intern_names)
        D = len(work_dates)
        T = len(task_info)

        # sanity
        if sum(num_activities) != T:
            raise ValueError(f"sum(num_activities) ({sum(num_activities)}) != number of tasks T ({T})")

        # build activity name -> capacity map (activity name assumed at act[0], capacity at last elem)
        label_to_capacity = {}
        for act in activities:
            if not act:
                continue
            name = act[0]
            try:
                cap = int(act[-1])
            except Exception as e:
                raise ValueError(f"Activity {act!r} must have an integer capacity at the last element.") from e
            label_to_capacity[name] = cap

        # map tasks -> intern
        task_to_intern = []
        for i, cnt in enumerate(num_activities):
            task_to_intern.extend([i] * cnt)
        if len(task_to_intern) != T:
            raise ValueError("Internal mapping error")

        # parse originally-filled durations (field[2]) and pre-fixed dates (field[5])
        orig_duration_val = [None] * T
        orig_duration_filled = [False] * T
        for t in range(T):
            raw = task_info[t][2]
            if raw is None or raw == "":
                continue
            try:
                v = int(str(raw).strip())
            except Exception as e:
                raise ValueError(f"Task {t} has invalid duration {raw!r}") from e
            if v <= 0:
                raise ValueError(f"Task {t} duration must be >=1")
            orig_duration_val[t] = v
            orig_duration_filled[t] = True

        # pre-normalize fixed dates
        pre_fixed = {}
        for t in range(T):
            raw = task_info[t][5]
            if not raw:
                continue
            if isinstance(raw, (list, tuple)):
                dates = list(raw)
            else:
                dates = [p.strip() for p in str(raw).split(",") if p.strip()]
            if not dates:
                continue
            # if original duration provided, check match
            if orig_duration_filled[t] and len(dates) != orig_duration_val[t]:
                raise ValueError(f"Task {t} duration={orig_duration_val[t]} but fixed dates={dates}")
            for d in dates:
                if d not in work_dates:
                    raise ValueError(f"Fixed date {d!r} for task {t} not in work_dates")
            pre_fixed[t] = dates

        # ensure at most one originally-filled-duration task per intern (per your prior rule)
        intern_orig_filled = [[] for _ in range(I)]
        for t, i in enumerate(task_to_intern):
            if orig_duration_filled[t]:
                intern_orig_filled[i].append(t)
        for i in range(I):
            if len(intern_orig_filled[i]) > 1:
                raise ValueError(f"Intern {intern_names[i]!r} has >1 pre-filled-duration tasks: {intern_orig_filled[i]}")

        # quick checks fixed lengths fit
        for t in range(T):
            fixed_len = None
            if orig_duration_filled[t]:
                fixed_len = orig_duration_val[t]
            elif t in pre_fixed:
                fixed_len = len(pre_fixed[t])
            if fixed_len is not None and fixed_len > D:
                raise ValueError(f"Task {t} fixed length {fixed_len} > total days {D}")

        # group tasks by label and validate activity exists in activities
        label_to_tasks = {}
        for t in range(T):
            lbl = task_info[t][1]
            label_to_tasks.setdefault(lbl, []).append(t)
            if lbl not in label_to_capacity:
                raise ValueError(f"Activity label {lbl!r} from task_info not found in activities list.")

        # -------------------------
        # ROUND-ROBIN PREALLOCATION
        # -------------------------
        final_durations = [None] * T

        # compute days already used per intern by fixed tasks (orig filled and pre_fixed)
        used_days_per_intern = [0] * I
        for t, i in enumerate(task_to_intern):
            if orig_duration_filled[t]:
                used_days_per_intern[i] += orig_duration_val[t]
                final_durations[t] = orig_duration_val[t]
            elif t in pre_fixed:
                L = len(pre_fixed[t])
                used_days_per_intern[i] += L
                final_durations[t] = L

        # available days per intern
        avail_per_intern = [D - used for used in used_days_per_intern]
        for i, a in enumerate(avail_per_intern):
            if a < 0:
                raise ValueError(f"Intern {intern_names[i]!r} has more fixed days ({used_days_per_intern[i]}) than total days D={D}")

        # gather unfilled tasks per intern
        unfilled_tasks_per_intern = [[] for _ in range(I)]
        for t, i in enumerate(task_to_intern):
            if final_durations[t] is None:
                unfilled_tasks_per_intern[i].append(t)

        # round-robin allocate per intern, ensure each unfilled gets >=1
        for i in range(I):
            tasks_list = unfilled_tasks_per_intern[i]
            num_tasks = len(tasks_list)
            available = avail_per_intern[i]
            if num_tasks == 0:
                continue
            if available < num_tasks:
                # impossible to give each at least 1 day
                raise RuntimeError(
                    f"Intern {intern_names[i]!r} has {num_tasks} unfilled activities but only {available} free days; "
                    "cannot assign >=1 day to each."
                )
            # start with 1 day each to ensure min=1
            for t in tasks_list:
                final_durations[t] = 1
            available -= num_tasks
            # round-robin distribute remaining 'available' days one by one across tasks_list
            idx_rr = 0
            while available > 0:
                t = tasks_list[idx_rr % num_tasks]
                final_durations[t] += 1
                available -= 1
                idx_rr += 1
            # double-check sum for this intern uses up all days
            total_assigned = sum(final_durations[t] for t in tasks_list) + used_days_per_intern[i]
            if total_assigned != D:
                # if not using up exactly D (because some days may be occupied by other interns and capacity may block),
                # we still keep the assigned durations that use up all intern-available days.
                pass

        # At this point final_durations[t] is set for all t and sums per intern equal used + assigned = D
        # (unless tasks_list empty), which satisfies "use up all available days per intern".

        # -------------------------
        # BUILD CP-SAT MODEL (dates only; durations fixed)
        # -------------------------
        model = cp_model.CpModel()

        # Start/end variables
        s = []
        e = []
        for t in range(T):
            L = final_durations[t]
            if L is None:
                # safety: shouldn't happen
                raise RuntimeError(f"Internal error: duration for task {t} not set")
            max_start = D - L
            if max_start < 0:
                raise ValueError(f"Task {t} duration {L} doesn't fit into D={D}")
            s.append(model.NewIntVar(0, max_start, f"s[{t}]"))
            e.append(model.NewIntVar(0, D, f"e[{t}]"))
            model.Add(e[t] == s[t] + L)

        # apply pre-fixed starts
        for t, dates in pre_fixed.items():
            model.Add(s[t] == work_dates.index(dates[0]))

        # 7) Hard: no-overlap per intern (single-task-per-day)
        intern_intervals = [[] for _ in range(I)]
        for t, i in enumerate(task_to_intern):
            L = final_durations[t]
            iv = model.NewIntervalVar(s[t], L, e[t], f"int_{i}_{t}")
            intern_intervals[i].append(iv)
        for ivs in intern_intervals:
            if ivs:
                model.AddNoOverlap(ivs)

        # ensure originally-filled-duration task stays last for its intern (only those that were originally filled)
        intern_tasks = [[] for _ in range(I)]
        for t, i in enumerate(task_to_intern):
            intern_tasks[i].append(t)
        for i in range(I):
            if intern_orig_filled[i]:
                last_t = intern_orig_filled[i][0]
                for t_other in intern_tasks[i]:
                    if t_other == last_t:
                        continue
                    model.Add(s[last_t] >= e[t_other])

        # 8) Soft: overlaps per activity across different interns (penalize)
        overlap_vars = []
        for lbl, tasks in label_to_tasks.items():
            if len(tasks) < 2:
                continue
            for t1, t2 in itertools.combinations(tasks, 2):
                if task_to_intern[t1] == task_to_intern[t2]:
                    continue
                o = model.NewBoolVar(f"ov_{lbl}{t1}{t2}")
                overlap_vars.append(o)
                b1 = model.NewBoolVar(f"ord1_{lbl}{t1}{t2}")
                b2 = model.NewBoolVar(f"ord2_{lbl}{t1}{t2}")
                model.Add(s[t1] >= e[t2]).OnlyEnforceIf(b1)
                model.Add(s[t1] <  e[t2]).OnlyEnforceIf(b1.Not())
                model.Add(s[t2] >= e[t1]).OnlyEnforceIf(b2)
                model.Add(s[t2] <  e[t1]).OnlyEnforceIf(b2.Not())
                model.AddBoolOr([b1, b2]).OnlyEnforceIf(o.Not())
                model.AddBoolAnd([b1.Not(), b2.Not()]).OnlyEnforceIf(o)

        # in_day booleans for capacity
        in_day = [[None for _ in range(D)] for _ in range(T)]
        for t in range(T):
            L = final_durations[t]
            for j in range(D):
                p = model.NewBoolVar(f"in_t{t}_d{j}")
                in_day[t][j] = p
                # reify s[t] <= j  and e[t] >= j+1
                r1 = model.NewBoolVar(f"s_le_{t}_{j}")
                model.Add(s[t] <= j).OnlyEnforceIf(r1)
                model.Add(s[t] >= j + 1).OnlyEnforceIf(r1.Not())
                r2 = model.NewBoolVar(f"e_gt_{t}_{j}")
                model.Add(e[t] >= j + 1).OnlyEnforceIf(r2)
                model.Add(e[t] <= j).OnlyEnforceIf(r2.Not())
                model.AddBoolAnd([r1, r2]).OnlyEnforceIf(p)
                model.AddBoolOr([r1.Not(), r2.Not()]).OnlyEnforceIf(p.Not())

        # enforce pre_fixed in_day values
        for t, dates in pre_fixed.items():
            true_indices = {work_dates.index(d) for d in dates}
            for j in range(D):
                model.Add(in_day[t][j] == (1 if j in true_indices else 0))

        # -------------------------
        # CAPACITY CONSTRAINTS (MODIFIED)
        # -------------------------
        # IMPORTANT: Only count tasks that were NOT originally filled (orig_duration_filled[t] == False)
        # towards the activity capacity. Tasks with an originally-filled duration are ignored for capacity.
        for lbl, tasks in label_to_tasks.items():
            cap = label_to_capacity[lbl]
            # only flexible tasks (those without an originally-filled duration) participate in capacity checks
            flexible_tasks = [t for t in tasks if not orig_duration_filled[t]]
            for j in range(D):
                if flexible_tasks:
                    model.Add(sum(in_day[t][j] for t in flexible_tasks) <= cap)
                else:
                    # no flexible tasks for this label; nothing to constrain
                    pass

        # Objective: minimize overlaps (primary) then minimize makespan
        if overlap_vars:
            max_end = model.NewIntVar(0, D, "max_end")
            model.AddMaxEquality(max_end, e)
            model.Minimize(sum(overlap_vars) * (D + 1) + max_end)
        else:
            max_end = model.NewIntVar(0, D, "max_end")
            model.AddMaxEquality(max_end, e)
            model.Minimize(max_end)

        # Solve
        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = 30
        solver.parameters.num_search_workers = 8
        res = solver.Solve(model)
        if res not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            if debug:
                print("Solver status:", res, file=sys.stderr)
            raise RuntimeError("No feasible schedule found")

        # Build output: fill field[2] with final_durations and field[5] with assigned dates
        scheduled = []
        for t in range(T):
            row = list(task_info[t])
            row[2] = final_durations[t]
            # assigned dates:
            start = solver.Value(s[t])
            assigned = work_dates[start: start + final_durations[t]]
            if len(assigned) != final_durations[t]:
                raise RuntimeError(f"Assigned dates mismatch for task {t}: expected {final_durations[t]}, got {len(assigned)}")
            row[5] = assigned
            scheduled.append(row)

    except Exception as exc:
        if debug:
            print("Exception in schedule():", type(exc), exc, file=sys.stderr)
        scheduled = []

    return scheduled