const { app, core, action, constants } = require("photoshop");
const { localFileSystem, formats } = require("uxp").storage;

let cacheFolder = null;
let currentFolderEntry = null;
let allComponents = [];

async function initCache() {
  try {
    const dataFolder = await localFileSystem.getDataFolder();
    cacheFolder = await dataFolder.getEntry("thumb_cache").catch(async () => {
      return await dataFolder.createFolder("thumb_cache");
    });
  } catch (e) {
    console.error("缓存初始化失败", e);
  }
}

// 核心解析：提取缩略图、宽高、多画板检测
function parsePsdData(arrayBuffer) {
  const result = { blob: null, width: 0, height: 0, hasArtboards: false };
  try {
    const view = new DataView(arrayBuffer);
    result.height = view.getUint32(14);
    result.width = view.getUint32(18);

    // 检测是否含多画板 (搜索 'artb' 或 'artd' 标识符)
    const uint8 = new Uint8Array(arrayBuffer);
    for (let i = 0; i < uint8.length - 4; i++) {
      if (
        uint8[i] === 97 &&
        uint8[i + 1] === 114 &&
        uint8[i + 2] === 116 &&
        (uint8[i + 3] === 98 || uint8[i + 3] === 100)
      ) {
        result.hasArtboards = true;
        break;
      }
    }

    // 提取缩略图 (ID 1036)
    let offset = 26;
    offset += 4 + view.getUint32(offset);
    const end = offset + 4 + view.getUint32(offset);
    offset += 4;

    while (offset < end) {
      if (
        view.getUint8(offset) !== 56 ||
        view.getUint8(offset + 1) !== 66 ||
        view.getUint8(offset + 2) !== 73 ||
        view.getUint8(offset + 3) !== 77
      )
        break;
      offset += 4;
      const id = view.getUint16(offset);
      offset += 2;
      const nameLen = view.getUint8(offset);
      offset += 1 + nameLen;
      if ((nameLen + 1) % 2 !== 0) offset += 1;
      const dataSize = view.getUint32(offset);
      offset += 4;

      if (id === 1036) {
        const compressedSize = view.getUint32(offset + 20);
        const jpegData = new Uint8Array(
          arrayBuffer,
          offset + 28,
          compressedSize,
        );
        result.blob = new Blob([jpegData], { type: "image/jpeg" });
        break;
      }
      offset += dataSize;
      if (dataSize % 2 !== 0) offset += 1;
    }
  } catch (e) {
    console.error("解析错误", e);
  }
  return result;
}

// 执行置入 (拦截多画板、恢复原始尺寸)
async function placeComponent(compData) {
  if (compData.hasArtboards) {
    alert("该组件含多个画板，置入会异常。\n请在 PS 中导出为单一画布后重试。");
    return;
  }

  try {
    await core.executeAsModal(
      async () => {
        const doc = app.activeDocument;
        if (!doc) throw new Error("请先在 Photoshop 中打开一个文档");

        const token = localFileSystem.createSessionToken(compData.file);

        // 1. 置入到画布中心
        await action.batchPlay(
          [
            {
              _obj: "placeEvent",
              null: { _path: token, _kind: "local" },
              freeTransformCenterState: {
                _enum: "quadCenterState",
                _value: "QCSAverage",
              },
              offset: {
                _obj: "offset",
                horizontal: { _unit: "pixelsUnit", _value: 0 },
                vertical: { _unit: "pixelsUnit", _value: 0 },
              },
              _options: { dialogOptions: "dontDisplay" },
            },
          ],
          {},
        );

        // 2. 强制缩放回原始尺寸
        const layer = doc.activeLayer;
        const bounds = layer.bounds;
        if (bounds && bounds.length === 4) {
          const currentW = bounds[2]._value - bounds[0]._value;
          const currentH = bounds[3]._value - bounds[1]._value;

          if (currentW > 0 && currentH > 0 && compData.width > 0) {
            const scaleX = (compData.width / currentW) * 100;
            const scaleY = (compData.height / currentH) * 100;

            if (Math.abs(scaleX - 100) > 0.5 || Math.abs(scaleY - 100) > 0.5) {
              layer.scale(
                scaleX,
                scaleY,
                constants.AnchorPosition.MIDDLECENTER,
              );
            }
          }
        }
      },
      { commandName: "组件库：置入" },
    );
  } catch (e) {
    if (e.message.includes("文档")) alert(e.message);
    else console.error("置入出错:", e);
  }
}

document.addEventListener("DOMContentLoaded", async () => {
  const grid = document.getElementById("grid");
  const statusText = document.getElementById("statusText");
  const searchBox = document.getElementById("searchBox");
  const refreshBtn = document.getElementById("refreshBtn");
  const fileBtn = document.getElementById("fileBtn");
  const folderBtn = document.getElementById("folderBtn");
  const groupList = document.getElementById("groupList");

  const previewPopup = document.createElement("div");
  previewPopup.className = "preview-popup";
  const previewImg = document.createElement("img");
  previewPopup.appendChild(previewImg);
  document.body.appendChild(previewPopup);

  let currentGroup = "全部";
  await initCache();

  // 递归扫描子文件夹
  async function scanRecursive(folderEntry, relativePath = "") {
    let files = [];
    try {
      const entries = await folderEntry.getEntries();
      for (const entry of entries) {
        if (
          entry.isFile &&
          entry.name.toLowerCase().endsWith(".psd") &&
          !entry.name.startsWith("~")
        ) {
          files.push({ file: entry, group: relativePath || "未分组" });
        } else if (entry.isFolder && !entry.name.startsWith(".")) {
          const subPath = relativePath
            ? `${relativePath}/${entry.name}`
            : entry.name;
          const subFiles = await scanRecursive(entry, subPath);
          files = files.concat(subFiles);
        }
      }
    } catch (e) {
      console.error("扫描目录出错", e);
    }
    return files;
  }

  // 渲染左侧分组
  function renderSidebar() {
    groupList.innerHTML = "";
    const groups = new Set(allComponents.map((c) => c.group));
    const groupArray = ["全部", ...Array.from(groups).sort()];

    groupArray.forEach((g) => {
      const div = document.createElement("div");
      div.className = "group-item" + (currentGroup === g ? " active" : "");
      div.textContent = g;
      div.title = g;
      div.addEventListener("click", () => {
        currentGroup = g;
        renderSidebar();
        renderGrid();
      });
      groupList.appendChild(div);
    });
  }

  // 渲染右侧网格
  async function renderGrid() {
    grid.innerHTML = "";
    searchBox.value = "";

    let displayFiles = allComponents;
    if (currentGroup !== "全部") {
      displayFiles = allComponents.filter((c) => c.group === currentGroup);
    }

    if (displayFiles.length === 0) {
      grid.innerHTML = '<div class="empty-tip">该分组下没有组件</div>';
      statusText.textContent = "0 个组件";
      return;
    }

    statusText.textContent = `共 ${displayFiles.length} 个组件`;

    for (const item of displayFiles) {
      const file = item.file;
      const card = document.createElement("div");
      card.className = "card" + (item.hasArtboards ? " has-artboards" : "");

      const img = document.createElement("img");
      const name = document.createElement("div");
      name.className = "name";
      const displayName = file.name.replace(/\.psd$/i, "");
      name.textContent = displayName;
      name.title = displayName;

      card.appendChild(img);
      card.appendChild(name);
      grid.appendChild(card);

      // 交互
      let clickTimer = null;
      card.addEventListener("click", () => {
        if (clickTimer) {
          clearTimeout(clickTimer);
          clickTimer = null;
        } else {
          clickTimer = setTimeout(() => {
            clickTimer = null;
            placeComponent(item);
          }, 250);
        }
      });

      card.addEventListener("mouseenter", () => {
        if (img.src && img.src.startsWith("blob:")) {
          previewImg.src = img.src;
          previewPopup.style.display = "block";
        }
      });
      card.addEventListener("mousemove", (e) => {
        let x = e.clientX + 15,
          y = e.clientY + 15;
        if (x + 250 > window.innerWidth) x = e.clientX - 260;
        previewPopup.style.left = x + "px";
        previewPopup.style.top = y + "px";
      });
      card.addEventListener("mouseleave", () => {
        previewPopup.style.display = "none";
      });

      // 读取/缓存图片
      try {
        const meta = await file.getMetadata();
        const modifiedTime = meta.dateModified
          ? new Date(meta.dateModified).getTime()
          : 0;
        const fingerprint = `${encodeURIComponent(file.name)}_${meta.size}_${modifiedTime}`;
        const cacheName = fingerprint + ".jpg";
        let cacheFile = await cacheFolder.getEntry(cacheName).catch(() => null);

        if (cacheFile) {
          const cacheData = await cacheFile.read({ format: formats.binary });
          const blob = new Blob([cacheData], { type: "image/jpeg" });
          img.src = URL.createObjectURL(blob);
        } else {
          const arrayBuffer = await file.read({ format: formats.binary });
          const parsed = parsePsdData(arrayBuffer);

          if (parsed.blob) {
            img.src = URL.createObjectURL(parsed.blob);
            const newCacheFile = await cacheFolder.createFile(cacheName, {
              overwrite: true,
            });
            const buffer = await parsed.blob.arrayBuffer();
            await newCacheFile.write(buffer, { format: formats.binary });
          } else {
            img.style.backgroundColor = "#444";
          }
        }
      } catch (err) {
        img.style.backgroundColor = "#ff4444";
      }
    }
  }

  searchBox.addEventListener("input", (e) => {
    const keyword = e.target.value.toLowerCase().trim();
    const cards = grid.querySelectorAll(".card");
    let visibleCount = 0;
    cards.forEach((card) => {
      const text = card.querySelector(".name").textContent.toLowerCase();
      if (text.includes(keyword)) {
        card.style.display = "flex";
        visibleCount++;
      } else {
        card.style.display = "none";
      }
    });
    statusText.textContent = `搜索结果: ${visibleCount} 个组件`;
  });

  async function scanFolder(folderEntry) {
    if (!folderEntry) return;
    currentFolderEntry = folderEntry;
    statusText.textContent = `扫描中...`;
    grid.innerHTML =
      '<div class="empty-tip">正在递归遍历文件夹，请稍候...</div>';

    try {
      allComponents = await scanRecursive(folderEntry);

      statusText.textContent = `解析组件信息...`;
      for (let item of allComponents) {
        try {
          const buf = await item.file.read({ format: formats.binary });
          const parsed = parsePsdData(buf);
          item.width = parsed.width;
          item.height = parsed.height;
          item.hasArtboards = parsed.hasArtboards;
        } catch (e) {}
      }

      currentGroup = "全部";
      renderSidebar();
      await renderGrid();
    } catch (e) {
      statusText.textContent = "读取目录失败";
      grid.innerHTML = '<div class="empty-tip">扫描出错，请重试</div>';
    }
  }

  folderBtn.addEventListener("click", async () => {
    try {
      const folder = await localFileSystem.getFolder();
      if (!folder) return;
      const token = await localFileSystem.createPersistentToken(folder);
      localStorage.setItem("lastFolderToken", token);
      await scanFolder(folder);
    } catch (e) {
      statusText.textContent = "读取目录失败";
    }
  });

  refreshBtn.addEventListener("click", async () => {
    if (currentFolderEntry) await scanFolder(currentFolderEntry);
  });

  fileBtn.addEventListener("click", async () => {
    try {
      const file = await localFileSystem.getFileForOpening({ types: ["psd"] });
      if (!file) return;

      const buf = await file.read({ format: formats.binary });
      const parsed = parsePsdData(buf);

      allComponents = [
        {
          file: file,
          group: "未分组",
          width: parsed.width,
          height: parsed.height,
          hasArtboards: parsed.hasArtboards,
        },
      ];
      currentGroup = "全部";
      renderSidebar();
      await renderGrid();
    } catch (e) {}
  });

  const lastToken = localStorage.getItem("lastFolderToken");
  if (lastToken) {
    try {
      const folder =
        await localFileSystem.getEntryForPersistentToken(lastToken);
      if (folder) await scanFolder(folder);
    } catch (e) {}
  }
});
