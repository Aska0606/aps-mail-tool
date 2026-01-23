"""
生成 PyInstaller 版本資訊文件
執行此腳本會生成 version_info.txt 文件
"""
import os

version_info_content = """# UTF-8
#
# 版本資訊文件，用於 PyInstaller 打包時添加版本資訊
# 這有助於減少防毒軟體的誤報
#
VSVersionInfo(
  ffi=FixedFileInfo(
    filevers=(0, 5, 0, 0),
    prodvers=(0, 5, 0, 0),
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo(
      [
      StringTable(
        u'040904B0',
        [StringStruct(u'CompanyName', u'Gemteks'),
        StringStruct(u'FileDescription', u'APS郵件工具 - 自動化郵件處理系統'),
        StringStruct(u'FileVersion', u'0.5.0.0'),
        StringStruct(u'InternalName', u'APS郵件工具'),
        StringStruct(u'LegalCopyright', u'Copyright (C) 2026 Gemteks'),
        StringStruct(u'OriginalFilename', u'APS郵件工具.exe'),
        StringStruct(u'ProductName', u'APS郵件工具'),
        StringStruct(u'ProductVersion', u'0.5.0.0')]
      )
    ]),
    VarFileInfo([VarStruct(u'Translation', [1033, 1200])])
  ]
)
"""

if __name__ == "__main__":
    script_dir = os.path.dirname(os.path.abspath(__file__))
    version_file = os.path.join(script_dir, "version_info.txt")
    
    with open(version_file, 'w', encoding='utf-8') as f:
        f.write(version_info_content)
    
    print(f"版本資訊文件已生成: {version_file}")
    print("現在可以使用 build_exe.bat 進行打包")

