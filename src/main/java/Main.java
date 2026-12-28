import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.microsoft.aad.msal4j.DeviceCodeFlowParameters;
import com.microsoft.aad.msal4j.IAuthenticationResult;
import com.microsoft.aad.msal4j.ITokenCacheAccessAspect;
import com.microsoft.aad.msal4j.ITokenCacheAccessContext;
import com.microsoft.aad.msal4j.PublicClientApplication;

import java.net.URI;
import java.net.URLEncoder;
import java.net.http.*;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.charset.StandardCharsets;
import java.time.Duration;
import java.util.*;

public class Main {
    private static final ObjectMapper JSON = new ObjectMapper();
    private static final HttpClient HTTP = HttpClient.newBuilder().connectTimeout(Duration.ofSeconds(15)).build();
    private static final String GRAPH = "https://graph.microsoft.com/v1.0/me";
    private static final String MODEL = System.getProperty("ollama.model", "gemma3:12b");
    private static final Path TOKEN_CACHE = Path.of(System.getProperty("user.home"), ".outlookcleanup", "msal-cache.json");

    public static void main(String[] args) throws Exception {
        String clientId = System.getenv("MS_CLIENT_ID");
        if (clientId == null || clientId.isBlank()) throw new IllegalStateException("MS_CLIENT_ID was not available to this process. Set it in the same IntelliJ Run Configuration used to launch Main.");
        // consumers authority allows personal Microsoft accounts such as Outlook.com and Hotmail.
        Files.createDirectories(TOKEN_CACHE.getParent());
        PublicClientApplication app = PublicClientApplication.builder(clientId)
                .authority("https://login.microsoftonline.com/consumers")
                .setTokenCacheAccessAspect(new ITokenCacheAccessAspect() {
                    @Override public void beforeCacheAccess(ITokenCacheAccessContext context) {
                        if (Files.isRegularFile(TOKEN_CACHE)) {
                            try {
                                context.tokenCache().deserialize(Files.readString(TOKEN_CACHE)); }
                            catch (Exception e) {
                                throw new IllegalStateException("Could not read MSAL token cache", e);
                            }
                        }
                    }
                    @Override public void afterCacheAccess(ITokenCacheAccessContext context) {
                        if (context.hasCacheChanged()) {
                            try {
                                Files.writeString(TOKEN_CACHE, context.tokenCache().serialize());
                            }
                            catch (Exception e) {
                                throw new IllegalStateException("Could not save MSAL token cache", e);
                            }
                        }
                    }
                }).build();
        DeviceCodeFlowParameters params = DeviceCodeFlowParameters.builder(Set.of("https://graph.microsoft.com/Mail.ReadWrite"), code -> System.out.println(code.message())).build();
        final IAuthenticationResult auth;
        try {
            auth = app.acquireToken(params).join();
        } catch (java.util.concurrent.CompletionException e) {
            Throwable cause = e.getCause();
            if (cause instanceof com.microsoft.aad.msal4j.MsalServiceException msal &&
                    msal.getMessage() != null && msal.getMessage().contains("AADSTS700016")) {
                throw new IllegalStateException("MS_CLIENT_ID is set and was sent to Microsoft, but Microsoft did not find that app in the personal-account directory. Check that the value in this IntelliJ Run Configuration is the app's Application (client) ID (not its object or directory ID), and that the app registration's Supported account types includes personal Microsoft accounts. Also confirm the app registration is still present in the tenant where it was created. The client ID is not printed to avoid exposing configuration values.", cause);
            }
            throw e;
        }
        Scanner input = new Scanner(System.in);
        System.out.println("Search Outlook mail (examples: lebara, from:someone@example.com, subject:invoice, received<2025-01-01). Press Enter on an empty query to quit.");
        while (true) {
            System.out.print("Query: ");
            String query = input.nextLine().trim();
            if (query.isEmpty()) {
                System.out.println("Goodbye.");
                return;
            }
            try {
                processQuery(auth.accessToken(), query, input);
            } catch (Exception e) {
                System.err.println("Query failed: " + e.getMessage());
            }
        }
    }

    private static void processQuery(String accessToken, String query, Scanner input) throws Exception {
        boolean plainText = !query.contains(":");
        String filter = plainText ? "" : graphFilter(query);
        String url = GRAPH + "/messages?$top=100&$select=id,subject,receivedDateTime,from" +
                (plainText ? "&$search=" + encode("\"" + query + "\"") : "&$orderby=" + encode("receivedDateTime desc") +
                        (filter.isEmpty() ? "" : "&$filter=" + encode(filter)));
        JsonNode items = request(accessToken, "GET", url, null).path("value");

        if (!items.isArray() || items.isEmpty()) {
            System.out.println("No messages found."); return;
        }

        List<JsonNode> displayed = new ArrayList<>(); List<String> categories = new ArrayList<>();
        for (JsonNode m : items) {
            String subject = m.path("subject").asText("");
            String category;
            try {
                category = classifySubject(subject);
            } catch (Exception e) {
                category = "Unclassified";
            }
            if (Set.of("Promotional", "Purchase", "Service Update", "Personal", "Work", "Other").contains(category)) {
                displayed.add(m); categories.add(category);
                System.out.printf("%d) [%s] %s | %s | %s%n", displayed.size(), category, m.path("receivedDateTime").asText(""),
                        m.path("from").path("emailAddress").path("address").asText(""), subject);
            }
        }

        if (displayed.isEmpty()) {
            System.out.println("No messages were classified; nothing to select.");
            return;
        }

        System.out.println("Categories found: " + categories.stream().distinct().toList());

        System.out.print("Enter category names to move to Deleted Items (comma-separated), or Enter to keep all: ");

        String selection = input.nextLine().trim();

        if (selection.isEmpty()) return;

        Set<String> chosen = new HashSet<>(); for (String s : selection.split(",")) chosen.add(s.trim().toLowerCase(Locale.ROOT));

        Set<String> allowed = Set.of("promotional", "purchase", "service update", "personal", "work", "other");

        if (!allowed.containsAll(chosen)) {
            System.out.println("Unknown category.");
            return;
        }

        List<Integer> selected = new ArrayList<>();

        for (int i=0;i<categories.size();i++) if (chosen.contains(categories.get(i).toLowerCase(Locale.ROOT))) selected.add(i);

        if (selected.isEmpty()) {
            System.out.println("No messages matched those categories.");
            return;
        }

        System.out.print("This moves " + selected.size() + " message(s) to Deleted Items. Type DELETE to confirm: ");

        if (!input.nextLine().equals("DELETE")) {
            System.out.println("Cancelled.");
            return;
        }

        for (int i : selected) {
            JsonNode original = displayed.get(i);
            String id = original.path("id").asText();
            try {
                JsonNode moved = request(accessToken, "POST", GRAPH + "/messages/" + encodePath(id) + "/move", "{\"destinationId\":\"deleteditems\"}");
                String movedId = moved.path("id").asText("");

                if (movedId.isBlank()) throw new IllegalStateException("Graph returned success without a moved message ID.");

                System.out.println("Moved message " + (i + 1) + " to Deleted Items: " + original.path("subject").asText("(no subject)"));
            } catch (Exception e) {
                System.err.println("Could not move message " + (i + 1) + " (" + original.path("subject").asText("no subject") + "): " + e.getMessage());
            }
        }
    }

    private static String graphFilter(String q) {
        List<String> parts = new ArrayList<>();
        for (String term : q.split("\\s+")) {
            int colon = term.indexOf(':'); if (colon < 1) continue;
            String key=term.substring(0,colon).toLowerCase(Locale.ROOT), val=term.substring(colon+1).replace("'", "''");
            switch (key) {
                case "from" -> parts.add("from/emailAddress/address eq '"+val+"'");
                case "subject" -> parts.add("contains(subject,'"+val+"')");
                case "older_than" -> { }
                case "received" -> { if (val.startsWith("<")) parts.add("receivedDateTime lt "+val.substring(1)+"T00:00:00Z"); else if (val.startsWith(">")) parts.add("receivedDateTime gt "+val.substring(1)+"T00:00:00Z"); }
            }
        }
        return String.join(" and ", parts);
    }
    private static String encode(String s) { return URLEncoder.encode(s, StandardCharsets.UTF_8); }
    private static String encodePath(String s) { return java.net.URLEncoder.encode(s, StandardCharsets.UTF_8).replace("+", "%20"); }
    private static JsonNode request(String token, String method, String url, String body) throws Exception {
        HttpRequest.Builder b=HttpRequest.newBuilder(URI.create(url)).header("Authorization","Bearer "+token).header("Content-Type","application/json");

        b.method(method, body==null?HttpRequest.BodyPublishers.noBody():HttpRequest.BodyPublishers.ofString(body));

        HttpResponse<String> r=HTTP.send(b.build(),HttpResponse.BodyHandlers.ofString());

        if (r.statusCode()/100!=2) throw new IllegalStateException("Microsoft Graph HTTP "+r.statusCode()+": "+r.body());

        return r.body().isBlank()?JSON.createObjectNode():JSON.readTree(r.body());
    }
    static String classifySubject(String subject) throws Exception {
        String prompt = "Classify this email subject into exactly one category: Promotional, Purchase, Service Update, Personal, Work, or Other. Return only JSON with a category field. Subject: "
                + (subject==null ? "" : subject);

        String body = JSON.writeValueAsString(
                Map.of("model", MODEL,"messages",
                        List.of(Map.of("role","user","content",prompt)),
                        "stream",false,"format",
                        Map.of("type","object","properties", Map.of("category", Map.of("type","string","enum",
                                        List.of("Promotional","Purchase","Service Update","Personal","Work","Other"))),"required",
                                List.of("category"))));
        HttpRequest req = HttpRequest.newBuilder(
                URI.create("http://localhost:11434/api/chat"))
                .timeout(Duration.ofMinutes(5)).header("Content-Type","application/json")
                .POST(HttpRequest.BodyPublishers.ofString(body))
                .build();
        JsonNode response = JSON.readTree(HTTP.send(req,HttpResponse.BodyHandlers.ofString()).body());

        return JSON.readTree(response.path("message").path("content").asText()).path("category").asText();
    }
}
