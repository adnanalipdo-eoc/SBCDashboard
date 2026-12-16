(function(global){
  const databaseName = "sbc-dashboard";
  const storeName = "activities";
  let databasePromise;

  function openDatabase(){
    if (!databasePromise){
      databasePromise = new Promise((resolve, reject) => {
        let request;
        try {
          request = global.indexedDB.open(databaseName, 1);
        } catch (error){
          reject(new Error(`Activity storage is unavailable: ${error.message}`));
          return;
        }
        request.onupgradeneeded = () => {
          const database = request.result;
          if (!database.objectStoreNames.contains(storeName)){
            database.createObjectStore(storeName, { keyPath: "id" });
          }
        };
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(new Error(`Could not open activity storage: ${request.error?.message || "unknown error"}`));
        request.onblocked = () => reject(new Error("Activity storage is blocked by another open dashboard tab. Close that tab and try again."));
      }).catch(error => {
        databasePromise = null;
        throw error;
      });
    }
    return databasePromise;
  }

  async function getAll(){
    const database = await openDatabase();
    return new Promise((resolve, reject) => {
      const transaction = database.transaction(storeName, "readonly");
      const request = transaction.objectStore(storeName).getAll();
      request.onsuccess = () => resolve(request.result || []);
      request.onerror = () => reject(new Error(`Could not read activities: ${request.error?.message || "unknown error"}`));
      transaction.onerror = () => reject(new Error(`Could not read activities: ${transaction.error?.message || "unknown error"}`));
    });
  }

  async function save(activity){
    const database = await openDatabase();
    return new Promise((resolve, reject) => {
      const transaction = database.transaction(storeName, "readwrite");
      transaction.objectStore(storeName).put(activity);
      transaction.oncomplete = () => resolve(activity);
      transaction.onerror = () => reject(new Error(`Could not save activity: ${transaction.error?.message || "unknown error"}`));
      transaction.onabort = () => reject(new Error(`Could not save activity: ${transaction.error?.message || "transaction aborted"}`));
    });
  }

  async function remove(id){
    const database = await openDatabase();
    return new Promise((resolve, reject) => {
      const transaction = database.transaction(storeName, "readwrite");
      transaction.objectStore(storeName).delete(id);
      transaction.oncomplete = () => resolve();
      transaction.onerror = () => reject(new Error(`Could not delete activity: ${transaction.error?.message || "unknown error"}`));
      transaction.onabort = () => reject(new Error(`Could not delete activity: ${transaction.error?.message || "transaction aborted"}`));
    });
  }

  global.SBCActivities = { getAll, save, remove };
})(window);
