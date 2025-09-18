using TextSummarizerService;

string path = @"C:\\Users\\nkumar04\\Downloads\\test1.txt";
var summarizer = new Summarizer();  


Console.WriteLine("\nChoose Summary Type:");
Console.WriteLine("1. Abstractive");
Console.WriteLine("2. Extractive");
int choice = int.Parse(Console.ReadLine() ?? "1");

Console.WriteLine("Enter your query");
string query = Console.ReadLine();

Console.WriteLine("Enter sentence count");
int sentanceCount = Convert.ToInt32(Console.ReadLine());

ResponseType summaryType = (ResponseType)choice;

try
{
  var response = summarizer.GetSummary(path, sentanceCount, query, summaryType).Result;
    //Console.WriteLine("************************* Summary *************************");
    //Console.WriteLine(response.ExtractiveSummary);
    //Console.WriteLine("************************* Summary (With Ranking) *************************");
    //foreach (var (sentence, score) in response.RankedExtractiveSummary)
    //{
    //    Console.WriteLine($"{sentence} - {score:F3}");
    //}
    Console.WriteLine("************************* Conceptual Summary *************************");
    string inputText = Summarizer.ReadFileAsTextStream(path);
    while (true)
    {
        Console.WriteLine("\nEnter your question based on the file content (or type 'exit' to quit):");
        string userQuestion = Console.ReadLine();

        if (string.Equals(userQuestion, "exit", StringComparison.OrdinalIgnoreCase))
        {
            Console.WriteLine("Exiting the question loop. Goodbye!");
            break;
        }
        var temp = summarizer.GetConceptualSummary();
        Console.WriteLine(temp);

    }

    Console.ReadKey();

}
catch (Exception e)
{

    Console.WriteLine($"Error reading file: {e.Message}");
}

