@{
   rootModule            = 'fileNet-IDM'
   moduleVersion         = '2026.12.01'

   author                = 'René Nyffenegger'
   description           = 'A PowerShell module for FileNet COM objects'
   guid                  = '46696c65-4e65-7449-444d-0123456789ab'
   processorArchitecture = 'x86'

   functionsToExport  = @(
     'new-fileNetLib',
     'connect-fileNet',
     'disconnect-fileNet',
     'get-fileNetDocument',
     'export-fileNetDocument',
     'export-fileNetDocumentById',
     'new-fileNetDocument',
     'import-filesIntoFilenetDocument',
     'copy-fileNetDocument'
   )
}
