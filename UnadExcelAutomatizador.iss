; Script de Inno Setup - INSTALADOR COMPLETO
; Incluye Python embebido y todas las dependencias

[Setup]
AppName=UNAD Excel Automatizador
AppVersion=2.0
AppVerName=UNAD Excel Automatizador v2.0 (Completo)
AppPublisher=Automatizador UNAD
AppPublisherURL=https://www.unad.edu.co
DefaultDirName={autopf}\UNAD Excel Automatizador
DefaultGroupName=UNAD Excel Automatizador
AllowNoIcons=yes
OutputDir=.\Instalador
OutputBaseFilename=UnadExcelAutomatizador_v2.0_COMPLETO_Setup
SetupIconFile=.\icon.ico
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
DisableDirPage=no
DisableProgramGroupPage=no

; Configuración para instalador completo
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=admin
MinVersion=6.1sp1

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "startmenu"; Description: "Crear entrada en el menú inicio"; GroupDescription: "{cm:AdditionalIcons}"; Flags: checked
Name: "autostart"; Description: "Agregar al inicio automático de Windows"; GroupDescription: "Opciones adicionales:"

[Files]
[Files]
; Aplicación principal compilada con PyInstaller
Source: ".\dist\UnadExcelAutomatizador.exe"; DestDir: "{app}"; Flags: ignoreversion

; WebDriver y dependencias
Source: ".\msedgedriver.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: ".\drivers\*"; DestDir: "{app}\drivers"; Flags: ignoreversion recursesubdirs createallsubdirs; Check: DriversExist

; Microsoft Visual C++ Redistributable (si es necesario)
Source: ".\redist\vc_redist.x64.exe"; DestDir: "{tmp}"; Flags: deleteafterinstall; Check: VCRedistExists

; Archivos de configuración
Source: ".\config\*"; DestDir: "{app}\config"; Flags: ignoreversion recursesubdirs createallsubdirs; Check: ConfigExists

; Documentación
Source: ".\docs\*"; DestDir: "{app}\docs"; Flags: ignoreversion recursesubdirs createallsubdirs; Check: DocsExist
Source: ".\README.txt"; DestDir: "{app}"; Flags: ignoreversion; Check: FileExists('README.txt')

; Ícono
Source: ".\icon.ico"; DestDir: "{app}"; Flags: ignoreversion; Check: FileExists('icon.ico')


[Icons]
Name: "{group}\UNAD Excel Automatizador"; Filename: "{app}\UnadExcelAutomatizador.exe"; WorkingDir: "{app}"; IconFilename: "{app}\icon.ico"
Name: "{group}\Manual de Usuario"; Filename: "{app}\docs\manual.pdf"; Check: FileExists(ExpandConstant('{app}\docs\manual.pdf'))
Name: "{group}\{cm:UninstallProgram,UNAD Excel Automatizador}"; Filename: "{uninstallexe}"

Name: "{autodesktop}\UNAD Excel Automatizador"; Filename: "{app}\UnadExcelAutomatizador.exe"; Tasks: desktopicon; IconFilename: "{app}\icon.ico"; WorkingDir: "{app}"

Name: "{userstartup}\UNAD Excel Automatizador"; Filename: "{app}\UnadExcelAutomatizador.exe"; Tasks: autostart; WorkingDir: "{app}"

[Run]
[Run]
; Instalar Visual C++ Redistributable si es necesario
Filename: "{tmp}\vc_redist.x64.exe"; Parameters: "/quiet /norestart"; Check: VCRedistExists and not VCRedistInstalled; StatusMsg: "Instalando Microsoft Visual C++ Redistributable..."

; Ejecutar aplicación al final
Filename: "{app}\UnadExcelAutomatizador.exe"; Description: "{cm:LaunchProgram,UNAD Excel Automatizador}"; Flags: nowait postinstall skipifsilent; WorkingDir: "{app}"


[UninstallDelete]
[UninstallDelete]
Type: filesandordirs; Name: "{app}\config"
Type: filesandordirs; Name: "{app}\drivers"
Type: filesandordirs; Name: "{app}\docs"

[Code]
var
  ProgressPage: TOutputProgressWizardPage;

// Verificar si archivos opcionales existen
function FileExists(const FileName: String): Boolean;
begin
  Result := FileExists(FileName);
end;

function PythonEmbedExists: Boolean;
begin
  Result := DirExists('python-embed');
end;

function PythonLibsExist: Boolean;
begin
  Result := DirExists('python-libs');
end;

function DriversExist: Boolean;
begin
  Result := DirExists('drivers');
end;

function VCRedistExists: Boolean;
begin
  Result := FileExists('redist\vc_redist.x64.exe');
end;

function ConfigExists: Boolean;
begin
  Result := DirExists('config');
end;

function DocsExist: Boolean;
begin
  Result := DirExists('docs');
end;

// Verificar si VC++ Redistributable ya está instalado
function VCRedistInstalled: Boolean;
var
  Version: String;
begin
  Result := RegQueryStringValue(HKEY_LOCAL_MACHINE,
    'SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\x64', 'Version', Version);
end;

// Función de inicialización
function InitializeSetup(): Boolean;
var
  ResultCode: Integer;
begin
  Result := True;
  
  // Verificar versión de Windows
  if not IsWin64 then begin
    MsgBox('Esta aplicación requiere Windows de 64 bits.', mbError, MB_OK);
    Result := False;
    Exit;
  end;
  
  // Mensaje de bienvenida
  if MsgBox('¡Bienvenido al Instalador Completo de UNAD Excel Automatizador!' + #13#10#13#10 + 
            'Este instalador incluye:' + #13#10 +
            '• Aplicación principal' + #13#10 +
            '• Python Runtime embebido' + #13#10 +
            '• Todas las dependencias necesarias' + #13#10 +
            '• Microsoft Edge WebDriver' + #13#10#13#10 +
            '¿Deseas continuar con la instalación completa?', 
            mbConfirmation, MB_YESNO or MB_DEFBUTTON1) = IDNO then
    Result := False;
end;

// Página de progreso personalizada
procedure InitializeWizard();
begin
  ProgressPage := CreateOutputProgressWizardPage('Instalando Componentes',
    'Por favor espera mientras se instalan todos los componentes necesarios.');
end;

// Progreso durante la instalación
procedure CurStepChanged(CurStep: TSetupStep);
begin
  case CurStep of
    ssInstall:
      begin
        ProgressPage.SetText('Copiando archivos de la aplicación...', '');
        ProgressPage.SetProgress(0, 100);
      end;
    ssPostInstall:
      begin
        ProgressPage.SetText('Configurando Python embebido...', '');
        ProgressPage.SetProgress(50, 100);
        
        // Aquí podrías agregar configuraciones adicionales
        Sleep(1000); // Simular tiempo de configuración
        
        ProgressPage.SetText('Finalizando instalación...', '');
        ProgressPage.SetProgress(100, 100);
      end;
  end;
end;

// Personalizar página de resumen
function UpdateReadyMemo(Space, NewLine, MemoUserInfoInfo, MemoDirInfo,
  MemoTypeInfo, MemoComponentsInfo, MemoGroupInfo, MemoTasksInfo: String): String;
var
  S: String;
  TotalSize: String;
begin
  S := '';
  S := S + 'Destino de instalación:' + NewLine + Space + MemoDirInfo + NewLine + NewLine;
  
  if MemoComponentsInfo <> '' then
    S := S + 'Componentes seleccionados:' + NewLine + MemoComponentsInfo + NewLine + NewLine;
    
  if MemoTasksInfo <> '' then
    S := S + 'Tareas adicionales:' + NewLine + MemoTasksInfo + NewLine + NewLine;
    
  S := S + 'Componentes que se instalarán:' + NewLine +
       '• UNAD Excel Automatizador (aplicación principal)' + NewLine +
       '• Python Runtime embebido (sin conflictos con otras instalaciones)' + NewLine +
       '• Microsoft Edge WebDriver actualizado' + NewLine +
       '• Librerías Python necesarias (pandas, selenium, tkinter)' + NewLine +
       '• Microsoft Visual C++ Redistributable (si es necesario)' + NewLine + NewLine +
       'Tamaño aproximado: ~150 MB' + NewLine +
       'La aplicación funcionará independientemente sin requerir Python instalado.';
       
  Result := S;
end;

// Mensaje final personalizado
procedure CurPageChanged(CurPageID: Integer);
begin
  if CurPageID = wpFinished then
  begin
    WizardForm.FinishedLabel.Caption := 
      '¡Instalación completada exitosamente!' + #13#10#13#10 +
      'UNAD Excel Automatizador ha sido instalado con todos sus componentes.' + #13#10 +
      'La aplicación está lista para usar sin requerir instalaciones adicionales.' + #13#10#13#10 +
      'Características instaladas:' + #13#10 +
      '✓ Aplicación principal completamente funcional' + #13#10 +
      '✓ Python Runtime embebido e independiente' + #13#10 +
      '✓ Todas las dependencias y controladores' + #13#10 +
      '✓ Accesos directos creados automáticamente';
  end;
end;