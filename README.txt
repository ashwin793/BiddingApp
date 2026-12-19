BiddingApp - .NET Core 8 MVC scaffold
------------------------------------------------
How to run:
1. Open the folder in Visual Studio 2022/2023 or VS Code.
2. Restore NuGet packages (EPPlus).
3. Build and run.

Notes:
- Start Bidding opens a random pending player from the full roster. Sold and Unsold continue across all grades until no players are pending.
- For a separate grade-specific round, open /Player/Categories directly.
- Players.xlsx is in the project's content root and will be read/updated at runtime.
- Images are under wwwroot/images. Replace placeholder.png with real images and update ImagePath in Players.xlsx (e.g. images/player1.jpg).
- The Teams sheet in Players.xlsx starts with Team 1 through Team 8 and 20,000 points each.
- Edit the team names in A2:A9 before bidding. If you rename a team after a sale, also update its name in the Players sheet's Team column.
- Edit TotalPoints in B2:B9 to change a team's starting allocation. Save and close Excel before bidding. The next request reads the new values.
- Each sale records the team and points in Players. The app counts Sold players across all grades and updates PlayersBought, PointsSpent and RemainingPoints in Teams. Leave columns C:E to the app.
- The scoreboard shows player counts and remaining points for all eight teams. Auction progress covers all grades, including players marked Unsold.
- The top announcement and gold column identify the last successful sale in this browser session. Press the full-screen button to keep the board visible between players.
- Run the integration tests with dotnet test tests/BiddingApp.Tests.csproj. They use temporary workbooks.
- This scaffold uses EPPlus for Excel read/write. EPPlus requires LicenseContext set to NonCommercial for development.

