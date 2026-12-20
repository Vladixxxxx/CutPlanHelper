"""Reconcile stable Treeview rows without resetting selection or scrolling."""


def sync_tree(tree, rows, cache):
    """Rows are (iid, parent, text, values, tags, initially_open).

    Only changed values are sent to Tk. Moves happen only after a structural
    change, and obsolete parents are removed after surviving children are moved.
    The caller owns the cache; there is no filesystem access or retained UI state.
    """
    wanted, orders = {}, {}
    for iid, parent, text, values, tags, opened in rows:
        if iid in wanted:
            raise ValueError('Duplicate table row: ' + iid)
        values = tuple('' if value is None else str(value) for value in values)
        record = (parent, str(text or ''), values, tuple(tags))
        wanted[iid] = record
        orders.setdefault(parent, []).append(iid)
        previous = cache.get(iid)
        if previous is None and not tree.exists(iid):
            tree.insert(parent, 'end', iid=iid, text=record[1], values=values,
                        tags=record[3], open=bool(opened))
        elif previous != record:
            tree.item(iid, text=record[1], values=values, tags=record[3])

    obsolete = set(cache).difference(wanted)
    # Remove obsolete leaves before ordering; surviving moves leave their former
    # parent before it is deleted. Deleting one obsolete row needs no sibling moves.
    for iid in obsolete:
        if cache[iid][0] and tree.exists(iid):
            tree.delete(iid)
    for parent, desired in orders.items():
        current = list(tree.get_children(parent))
        for position, iid in enumerate(desired):
            if position < len(current) and current[position] == iid:
                continue
            tree.move(iid, parent, position)
            if iid in current:
                current.remove(iid)
            current.insert(position, iid)
    for iid in obsolete:
        if not cache[iid][0] and tree.exists(iid):
            tree.delete(iid)
    cache.clear()
    cache.update(wanted)
    return len(wanted)
