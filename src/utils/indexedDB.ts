export interface KpiSnapshotMeta {
  id: string;
  date: string;
  monthYear: string;
  fileName: string;
  paletteMonoPercentage: number;
  cartonMonoPercentage: number;
  paletteWithoutPtsPercentage: number;
  cartonWithoutPtsPercentage: number;
  validPalettesCount: number;
  validCartonsCount: number;
  paletteWithoutPtsCount?: number;
  totalPalettes?: number;
  cartonWithoutPtsCount?: number;
  totalBoxes?: number;
  paletteTypes: any[];
  cartonTypes: any[];
  timestamp?: number;
}

const DB_NAME = 'VeepeePtsDb';
const DB_VERSION = 1;
const STORE_META = 'history_meta';
const STORE_DETAILS = 'history_details';

export function openIndexedDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onerror = () => reject(request.error);
    request.onsuccess = () => resolve(request.result);
    request.onupgradeneeded = (event) => {
      const db = (event.target as IDBOpenDBRequest).result;
      if (!db.objectStoreNames.contains(STORE_META)) {
        db.createObjectStore(STORE_META, { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains(STORE_DETAILS)) {
        db.createObjectStore(STORE_DETAILS, { keyPath: 'id' });
      }
    };
  });
}

export async function saveSnapshotToIndexedDB(snapshot: any): Promise<void> {
  const db = await openIndexedDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction([STORE_META, STORE_DETAILS], 'readwrite');
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);

    const metaStore = tx.objectStore(STORE_META);
    const detailsStore = tx.objectStore(STORE_DETAILS);

    const { allPalettes, multiPtsBoxes, cartonRecords, cartonMultiDetailRecords, ...meta } = snapshot;

    metaStore.put(meta);
    detailsStore.put({
      id: snapshot.id,
      allPalettes: allPalettes || [],
      multiPtsBoxes: multiPtsBoxes || [],
      cartonRecords: cartonRecords || [],
      cartonMultiDetailRecords: cartonMultiDetailRecords || []
    });
  });
}

export async function loadAllSnapshotsFromIndexedDB(): Promise<any[]> {
  const db = await openIndexedDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction([STORE_META, STORE_DETAILS], 'readonly');
    const metaStore = tx.objectStore(STORE_META);
    const detailsStore = tx.objectStore(STORE_DETAILS);

    const metaRequest = metaStore.getAll();
    metaRequest.onerror = () => reject(metaRequest.error);
    metaRequest.onsuccess = () => {
      const metas = metaRequest.result || [];
      const snapshots: any[] = [];
      let loadedCount = 0;

      if (metas.length === 0) {
        resolve([]);
        return;
      }

      metas.forEach(meta => {
        const detailReq = detailsStore.get(meta.id);
        detailReq.onsuccess = () => {
          const details = detailReq.result || {};
          snapshots.push({
            ...meta,
            allPalettes: details.allPalettes || [],
            multiPtsBoxes: details.multiPtsBoxes || [],
            cartonRecords: details.cartonRecords || [],
            cartonMultiDetailRecords: details.cartonMultiDetailRecords || []
          });
          loadedCount++;
          if (loadedCount === metas.length) {
            resolve(snapshots);
          }
        };
        detailReq.onerror = () => {
          snapshots.push({ ...meta, allPalettes: [], multiPtsBoxes: [] });
          loadedCount++;
          if (loadedCount === metas.length) {
            resolve(snapshots);
          }
        };
      });
    };
  });
}

export async function deleteSnapshotFromIndexedDB(id: string): Promise<void> {
  const db = await openIndexedDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction([STORE_META, STORE_DETAILS], 'readwrite');
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);

    tx.objectStore(STORE_META).delete(id);
    tx.objectStore(STORE_DETAILS).delete(id);
  });
}
