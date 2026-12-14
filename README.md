# GeneraMapa

> Utilidad de consola en C# que transforma planillas de catastro en archivos de mapa.

## Descripción

Utilidad de consola en **C# / .NET Framework** que lee una planilla Excel de catastro mediante Excel Interop, procesa el rango de filas y columnas indicado y genera a partir de ella un archivo de salida para su uso posterior como mapa.

El flujo tiene dos etapas: `Procesa_Excel` recorre la hoja y vuelca los datos a un archivo temporal, y `Procesa_Archivo_Temporal` construye la salida final a partir de ese intermedio.

## Stack

- C# / .NET Framework
- Microsoft Office Interop (Excel)
- Windows Forms
- Visual Studio

## Requisitos

- Windows con Microsoft Excel instalado (requerido por Interop)
- Visual Studio 2013 o superior
- .NET Framework

## Instalación y uso

```bash
# Abrir GeneraMapa.sln en Visual Studio y compilar
# Ejecutable resultante:
GeneraMapa\bin\Debug\GeneraMapa.exe
```

## Estructura del proyecto

```
GeneraMapa/
    Properties/
    App.config
    GeneraMapa.csproj
    GeneraMapa.csproj.user
    Program.cs
GeneraMapa.sln
GeneraMapa.v11.suo
```

## Notas

- El repositorio versiona artefactos de compilación (`bin/`, `obj/`, `.suo`, `.vs/`); conviene excluirlos con un `.gitignore` de Visual Studio.
- La dependencia de Excel Interop obliga a ejecutar la herramienta en Windows con Office instalado.
