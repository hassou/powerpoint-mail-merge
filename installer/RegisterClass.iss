; Included by MailMerge.iss once for each class and for each place Office may read.
#define Base "Software\Classes\CLSID\" + Clsid
Root: {#Root}; Subkey: "{#Base}"; ValueType: string; ValueData: "{#ClassName}"; Flags: uninsdeletekey; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\ProgId"; ValueType: string; ValueData: "{#ProgId}"; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\Implemented Categories\{#DotNetCategory}"; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\InprocServer32"; ValueType: string; ValueData: "mscoree.dll"; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "{#ClassName}"; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "PowerPointMailMerge.Desktop, Version={#AppVersion}.0, Culture=neutral, PublicKeyToken=null"; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"; Check: {#When}
Root: {#Root}; Subkey: "{#Base}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"; Check: {#When}
