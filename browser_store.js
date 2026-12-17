// Only ciphertext is passed to IndexedDB. Each check and write is a single transaction.
export default function ({ data, setTriggerValue, parentElement }) {
    if (!data || !data.id) return;
    const root = parentElement.querySelector("span");
    if (root.dataset.job === data.id) return;
    root.dataset.job = data.id;
    let done = false;
    const respond = (status, payload = null) => {
        if (done || root.dataset.job !== data.id) return;
        done = true;
        setTriggerValue("reply", {id: data.id, status, payload});
    };
    try {
        const open = indexedDB.open("clinico-org-v1", 1);
        open.onupgradeneeded = () => open.result.createObjectStore("roster");
        open.onblocked = open.onerror = () => respond("unavailable");
        open.onsuccess = () => {
            const db = open.result;
            if (done) { db.close(); return; }
            const write = data.op === "write";
            let status = "ok", payload = null;
            const tx = db.transaction("roster", write ? "readwrite" : "readonly");
            const store = tx.objectStore("roster");
            const read = store.get("latest");
            read.onsuccess = () => {
                const old = read.result ?? null;
                if (!write) payload = old;
                else if (old === data.previous) store.put(data.next, "latest");
                else if (old !== data.next) status = "conflict";
            };
            tx.oncomplete = () => {db.close(); respond(status, payload);};
            tx.onabort = () => {db.close(); respond("unavailable");};
        };
    } catch (_) {
        respond("unavailable");
    }
}
