// Apply a local step immediately, or return a restore to run with the queue
// active so both buttons can accept the next step. A restore reports success
// after its acknowledgement has installed the revision and the reverse proof.
// The first direction can also wait for an authoring edit to add a history entry.
export function createHistoryQueue(apply, updateButtons) {
    const directions = [];
    let restoring = false;

    async function drain(restore) {
        try {
            while (restore && await restore()) {
                restore = undefined;
                while (directions.length && !restore) restore = apply(directions.shift());
            }
        } finally {
            // Directions depend on the awaited edit or restore.
            directions.length = 0;
            restoring = false;
            updateButtons();
        }
    }

    return {
        get restoring() { return restoring; },
        enqueue(direction, waitForEntry) {
            if (restoring) {
                directions.push(direction);
                return;
            }
            if (waitForEntry) directions.push(direction);
            const restore = waitForEntry ?? apply(direction);
            if (restore) {
                restoring = true;
                void drain(restore);
            }
        },
    };
}
