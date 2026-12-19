global using System.ComponentModel;
global using ModelContextProtocol;

// Word 的互操作类型里有 Task、Range、System、Font 等和 .NET 同名的类型，统一写成 Word.Xxx
global using Word = Microsoft.Office.Interop.Word;
global using MsoTriState = Microsoft.Office.Core.MsoTriState;
