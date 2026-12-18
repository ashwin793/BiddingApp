BiddingApp - .NET Core 8 MVC scaffold
------------------------------------------------
How to run:
1. Open the folder in Visual Studio 2022/2023 or VS Code.
2. Restore NuGet packages (EPPlus).
3. Build and run.

Notes:
- Players.xlsx is in the project's content root and will be read/updated at runtime.
- Images are under wwwroot/images. Replace placeholder.png with real images and update ImagePath in Players.xlsx (e.g. images/player1.jpg).
- Team dropdown has 6 teams as requested. You can customize in Views/Player/Play.cshtml.
- This scaffold uses EPPlus for Excel read/write. EPPlus requires LicenseContext set to NonCommercial for development.

