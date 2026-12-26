// Apply a local step immediately, or return a restore to run with the queue
// active so both buttons can accept the next step. A restore reports success
// after its acknowledgement has installed the revision and the reverse proof.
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
            // A failed restore can invalidate the rest of the history chain.
            directions.length = 0;
            restoring = false;
            updateButtons();
        }
    }

    return {
        get restoring() { return restoring; },
        enqueue(direction) {
            if (restoring) {
                directions.push(direction);
                return;
            }
            const restore = apply(direction);
            if (restore) {
                restoring = true;
                void drain(restore);
            }
        },
    };
}
