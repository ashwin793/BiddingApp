BiddingApp - .NET Core 8 MVC scaffold
------------------------------------------------
How to run:
1. Open the folder in Visual Studio 2022/2023 or VS Code.
2. Restore NuGet packages (EPPlus).
3. Build and run.

Notes:
- Start Bidding draws randomly from all pending players. Unsold players return automatically once everyone in the current round has had a turn. Each new round includes only the remaining unsold players. The auction ends when every player is sold.
- On the first Unsold save, the app adds UnsoldCount to the Players sheet if needed. Leave this column to the app so it can resume after a restart. Existing Unsold rows with no count join round 2. Setting a player back to Pending starts them in round 1.
- For a separate grade-specific round, open /Player/Categories directly.
- Players.xlsx is in the project's content root and will be read/updated at runtime.
- Images are under wwwroot/images. Replace placeholder.png with real images and update ImagePath in Players.xlsx (e.g. images/player1.jpg).
- Each of the eight teams starts with one free player and can buy up to 12 more, for 13 players total. The workbook allocates 20,000 points per team for all purchases combined.
- Starting players are counted on the scoreboard. Keep them out of the Players sheet, which contains the auction pool only.
- Edit the team names in A2:A9 before bidding. If you rename a team after a sale, also update its name in the Players sheet's Team column.
- Edit TotalPoints in B2:B9 to change a team's starting allocation. Save and close Excel before bidding. The next request reads the new values.
- On the first saved result, the app adds StartingPlayers (1), MaxPurchases (12) and TotalPlayers to Teams if missing. Edit StartingPlayers or MaxPurchases to change a team's setup. TotalPlayers includes the starting players and completed purchases.
- Each sale records the team and points in Players. The app counts Sold players across all grades and updates PlayersBought, PointsSpent, RemainingPoints and TotalPlayers in Teams. Leave these report columns to the app.
- Full teams are disabled in the dropdown. If all teams fill up while players remain, bidding pauses until a slot is available. The default limits allow 96 auction purchases across the eight teams.
- The scoreboard shows player counts and remaining points for all eight teams. Auction progress shows sales out of the entire roster. Pending players are waiting for their first turn. In later rounds, "to bid" counts players still waiting for a decision in that round, including the player on screen.
- The top announcement and gold column identify the last successful sale in this browser session. Press the full-screen button to keep the board visible between players.
- Run the integration tests with dotnet test tests/BiddingApp.Tests.csproj. They use temporary workbooks.
- This scaffold uses EPPlus for Excel read/write. EPPlus requires LicenseContext set to NonCommercial for development.

