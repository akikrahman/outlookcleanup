import com.google.api.services.gmail.model.Message;
import com.google.api.services.gmail.model.MessagePart;
import com.google.api.services.gmail.model.MessagePartHeader;
import org.junit.jupiter.api.Test;

import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

class MainTest {
    @Test
    void parsesValidMessageNumbersAsZeroBasedIndexes() {
        assertArrayEquals(new int[]{0, 2}, Main.parseSelection("1, 3", 3));
    }

    @Test
    void blankSelectionMeansKeepAll() {
        assertArrayEquals(new int[0], Main.parseSelection("  ", 4));
    }

    @Test
    void rejectsInvalidOrDuplicateMessageNumbers() {
        assertThrows(IllegalArgumentException.class, () -> Main.parseSelection("0", 2));
        assertThrows(IllegalArgumentException.class, () -> Main.parseSelection("3", 2));
        assertThrows(IllegalArgumentException.class, () -> Main.parseSelection("x", 2));
        assertThrows(IllegalArgumentException.class, () -> Main.parseSelection("1,1", 2));
    }

    @Test
    void findsHeaderIgnoringCaseAndHandlesMissingHeader() {
        Message message = new Message().setPayload(new MessagePart().setHeaders(List.of(
                new MessagePartHeader().setName("Subject").setValue("Hello"))));
        assertEquals("Hello", Main.header(message, "subject"));
        assertEquals("", Main.header(message, "From"));
        assertEquals("", Main.header(new Message(), "Subject"));
    }
}
