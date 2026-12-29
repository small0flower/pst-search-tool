using System;
using System.Collections.Generic;
using System.IO;
using PstSearchTool.Data;
using PstSearchTool.Models;
using PstSearchTool.Outlook;

namespace PstSearchTool.Indexing
{
    /// <summary>
    /// 協調 Outlook 讀取與 SQLite 寫入。
    /// 增量策略：若資料夾的郵件數與上次相同、且 PST 檔大小/修改時間未變 → 略過；
    /// 否則完整重建該資料夾索引（含其子資料夾路徑由呼叫端展開）。
    /// 取消時：已完成資料夾已提交，目前資料夾的未完成部分回滾，下次重跑即可補齊。
    /// </summary>
    internal class Indexer
    {
        private readonly IndexStore _db;

        public Indexer(IndexStore db) { _db = db; }

        public event Action<string, string> StatusChanged;        // (folderPath, message)
        public event Action<string, long, long> FolderProgress;   // (folderPath, done, totalInFolder)

        public long Run(StoreInfo store, List<FolderInfo> folders, bool forceRebuild, Func<bool> isCancelled)
        {
            long total = 0;
            foreach (var fi in folders)
            {
                if (isCancelled()) break;
                StatusChanged?.Invoke(fi.Path, "開始");
                FolderSnapshot snap = _db.GetSnapshot(store.StoreId, fi.Path);
                if (!forceRebuild && snap != null)
                {
                    long currentCount = OutlookService.CountFolderItems(store.StoreId, fi.Path);
                    if (ShouldSkip(store, snap, currentCount))
                    {
                        StatusChanged?.Invoke(fi.Path, "未變更，略過");
                        continue;
                    }
                }
                _db.DeleteFolder(store.StoreId, fi.Path);
                _db.BeginTransaction();
                long folderTotal = 0;
                long enumerated = 0;
                bool cancelled = false;
                try
                {
                    enumerated = OutlookService.ReadFolderItems(store.StoreId, fi.Path, fi.Kind,
                        doc =>
                        {
                            if (doc == null) return;
                            doc.StoreId = store.StoreId;
                            doc.StoreName = store.DisplayName;
                            doc.PstPath = store.FilePath;
                            doc.SearchText = BuildSearchText(doc);
                            _db.InsertMessage(doc);
                            folderTotal++;
                            total++;
                        },
                        () => isCancelled(),
                        (done, all) => FolderProgress?.Invoke(fi.Path, done, all));
                    cancelled = isCancelled();
                    if (!cancelled)
                    {
                        _db.Commit();
                        _db.SaveSnapshot(new FolderSnapshot
                        {
                            StoreId = store.StoreId,
                            FolderPath = fi.Path,
                            // 以「資料夾實際列舉的郵件數」為準（與下次 CountFolderItems 的 Items.Count 一致），
                            // 不用實際寫入索引的封數（部分郵件抽取失敗時會較少，導致每次都被判定為有變化）。
                            ItemCount = enumerated,
                            PstFileSize = FileSize(store.FilePath),
                            PstFileMtime = FileMtime(store.FilePath),
                            IndexedAt = DateTime.Now
                        });
                        StatusChanged?.Invoke(fi.Path, "完成：" + folderTotal + " 封");
                    }
                    else
                    {
                        _db.Rollback();
                        StatusChanged?.Invoke(fi.Path, "已取消（此資料夾未儲存，下次重跑）");
                    }
                }
                catch
                {
                    try { _db.Rollback(); } catch { }
                    throw;
                }
            }
            return total;
        }

        private static bool ShouldSkip(StoreInfo store, FolderSnapshot snap, long currentCount)
        {
            if (snap == null) return false;
            // 只用「該資料夾的郵件數」判斷是否變更。
            // 不再比對 PST 檔大小/修改時間：Outlook 每次開啟/關閉或收信都會改寫 PST 的
            // 修改時間，若納入判斷會讓所有資料夾都被視為「有變更」，每次啟動都全量重掃
            // （啟動時自動索引時尤其嚴重）。新增、刪除、搬移都會改變來源／目的資料夾的
            // 郵件數，因此以郵件數為準即可偵測。
            // 註：同數量但內容被就地修改（例如改主旨）偵測不到，需用「完整重建索引」。
            return snap.ItemCount == currentCount;
        }

        /// <summary>
        /// 移除「先前已索引、但本次不再勾選」的資料夾索引資料，
        /// 讓索引嚴格反映目前勾選的資料夾（含其子資料夾）。
        /// selectedPaths：本次要保留的資料夾（空集合 = 全部清空）。
        /// </summary>
        public void PurgeUnselected(StoreInfo store, HashSet<string> selectedPaths, Func<bool> isCancelled)
        {
            try
            {
                if (selectedPaths == null) selectedPaths = new HashSet<string>();
                foreach (string fp in _db.GetIndexedFolders(store.StoreId))
                {
                    if (isCancelled()) break;
                    bool keep = false;
                    foreach (string p in selectedPaths)
                    {
                        // 保留條件：p 為根目錄（空路徑，含全部子資料夾）、fp 等於 p、
                        // fp 是 p 的子資料夾、或 fp 是 p 的上層資料夾
                        if (p.Length == 0 || fp == p || fp.StartsWith(p + "/") || p.StartsWith(fp + "/"))
                        { keep = true; break; }
                    }
                    if (!keep)
                    {
                        _db.DeleteFolder(store.StoreId, fp);
                        StatusChanged?.Invoke(fp, "已從索引移除（取消勾選）");
                    }
                }
            }
            catch { }
        }

        private static string BuildSearchText(MailDoc doc)
        {
            return string.Join("\n",
                doc.Subject ?? "", doc.FromName ?? "", doc.FromEmail ?? "",
                doc.ToList ?? "", doc.CcList ?? "", doc.Body ?? "",
                doc.Attachments ?? "");
        }

        private static long FileSize(string path)
        {
            try { return string.IsNullOrEmpty(path) ? 0 : new FileInfo(path).Length; }
            catch { return 0; }
        }

        private static long FileMtime(string path)
        {
            try { return string.IsNullOrEmpty(path) ? 0 : new FileInfo(path).LastWriteTimeUtc.Ticks; }
            catch { return 0; }
        }
    }
}
