# Program

把编译后的 Release 产物放到这个目录，然后运行 `register-office-addin.bat` 即可完成注册。

## 需要的文件

### Word / PowerPoint (VSTO)
- `WordAi.vsto` + `WordAi.dll` + 相关依赖
- `PowerPointAi.vsto` + `PowerPointAi.dll` + 相关依赖

构建方式：
```
msbuild WordAi/WordAi.vbproj /p:Configuration=Release
msbuild PowerPointAi/PowerPointAi.vbproj /p:Configuration=Release
```
产物在各自的 `bin\Release\` 下，连同所有依赖 DLL 一起复制到本目录。

### Excel (ExcelDna)
- `ExcelAi-AddIn.dna`
- `ExcelAi.dll`（或打包后的 `ExcelAi-AddIn-packed.xll`）

### 共享库
- `ShareRibbon.dll` 及其依赖（Newtonsoft.Json、System.Data.SQLite、Markdig 等）

## 完整构建（从仓库根目录）

```powershell
# 还原 NuGet 包
msbuild AiHelper.sln -t:Restore

# 构建四个项目（Release）
powershell -File .\scripts\build-code-projects.ps1 -Configuration Release

# 把四个项目的 bin\Release\ 下所有产物合并到本目录
# 然后从本目录运行 register-office-addin.bat
```
