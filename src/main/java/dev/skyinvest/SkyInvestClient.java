package dev.skyinvest;

import com.google.gson.Gson;
import com.google.gson.GsonBuilder;
import com.google.gson.JsonObject;
import dev.skyinvest.mixin.AbstractContainerScreenAccessor;
import net.fabricmc.api.ClientModInitializer;
import net.fabricmc.fabric.api.client.event.lifecycle.v1.ClientTickEvents;
import net.fabricmc.fabric.api.client.keybinding.v1.KeyBindingHelper;
import net.minecraft.client.KeyMapping;
import net.minecraft.client.Minecraft;
import net.minecraft.client.gui.screens.inventory.AbstractContainerScreen;
import net.minecraft.core.registries.BuiltInRegistries;
import net.minecraft.world.item.ItemStack;
import net.minecraft.world.inventory.Slot;
import org.lwjgl.glfw.GLFW;

import java.io.IOException;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.Instant;
import java.util.UUID;

public final class SkyInvestClient implements ClientModInitializer {
    private static final Gson GSON = new GsonBuilder().setPrettyPrinting().create();
    private static final Path CONFIG_DIR = Path.of("config", "skyinvest");
    private static final Path SETTINGS = CONFIG_DIR.resolve("settings.properties");
    private static final Path LOCAL_LOG = CONFIG_DIR.resolve("events.jsonl");
    private static final HttpClient HTTP = HttpClient.newHttpClient();

    private static KeyMapping captureKey;

    @Override
    public void onInitializeClient() {
        try {
            Files.createDirectories(CONFIG_DIR);
            if (!Files.exists(SETTINGS)) {
                Files.writeString(SETTINGS,
                    "# Paste your deployed Google Apps Script web-app URL below.\n" +
                    "web_app_url=\n" +
                    "# Use the same secret configured in Apps Script Script Properties.\n" +
                    "shared_secret=\n",
                    StandardCharsets.UTF_8);
            }
        } catch (IOException e) {
            System.err.println("[SkyInvest] Could not initialise config: " + e.getMessage());
        }

        captureKey = KeyBindingHelper.registerKeyBinding(new KeyMapping(
            "key.skyinvest.capture",
            GLFW.GLFW_KEY_F8,
            "category.skyinvest"
        ));

        ClientTickEvents.END_CLIENT_TICK.register(client -> {
            while (captureKey.consumeClick()) {
                captureHoveredItem(client);
            }
        });
    }

    private static void captureHoveredItem(Minecraft client) {
        if (!(client.screen instanceof AbstractContainerScreen<?> screen)) {
            client.gui.setOverlayMessage(
                net.minecraft.network.chat.Component.literal("SkyInvest: open an inventory/Bazaar screen and hover an item first."),
                false
            );
            return;
        }

        Slot slot = ((AbstractContainerScreenAccessor) screen).skyinvest$getHoveredSlot();
        if (slot == null || !slot.hasItem()) {
            client.gui.setOverlayMessage(
                net.minecraft.network.chat.Component.literal("SkyInvest: no item under cursor."),
                false
            );
            return;
        }

        ItemStack stack = slot.getItem();
        JsonObject event = new JsonObject();
        event.addProperty("eventId", UUID.randomUUID().toString());
        event.addProperty("timestamp", Instant.now().toString());
        event.addProperty("eventType", "CAPTURED_ITEM");
        event.addProperty("itemName", stack.getHoverName().getString());
        event.addProperty("itemId", BuiltInRegistries.ITEM.getKey(stack.getItem()).toString());
        event.addProperty("stackCount", stack.getCount());
        event.addProperty("quantity", stack.getCount());
        event.addProperty("unitPrice", "");
        event.addProperty("filledQuantity", "");
        event.addProperty("orderStatus", "NEEDS_DETAILS");
        event.addProperty("source", "F8_HOVER_CAPTURE");
        event.addProperty("notes", "Captured from hovered container slot. Enter actual order quantity/price and confirm transaction type in the sheet.");

        appendLocal(event);
        sendToSheets(event, client);

        client.gui.setOverlayMessage(
            net.minecraft.network.chat.Component.literal("SkyInvest: captured " + stack.getHoverName().getString() + " (details required in sheet)."),
            false
        );
    }

    private static void appendLocal(JsonObject event) {
        try {
            Files.createDirectories(CONFIG_DIR);
            Files.writeString(LOCAL_LOG, GSON.toJson(event) + System.lineSeparator(),
                StandardCharsets.UTF_8,
                java.nio.file.StandardOpenOption.CREATE,
                java.nio.file.StandardOpenOption.APPEND);
        } catch (IOException e) {
            System.err.println("[SkyInvest] Local log write failed: " + e.getMessage());
        }
    }

    private static void sendToSheets(JsonObject event, Minecraft client) {
        try {
            java.util.Properties props = new java.util.Properties();
            try (var in = Files.newInputStream(SETTINGS)) {
                props.load(in);
            }
            String url = props.getProperty("web_app_url", "").trim();
            String secret = props.getProperty("shared_secret", "").trim();
            if (url.isEmpty()) {
                System.out.println("[SkyInvest] No Apps Script URL configured; saved locally.");
                return;
            }

            event.addProperty("sharedSecret", secret);
            HttpRequest request = HttpRequest.newBuilder(URI.create(url))
                .header("Content-Type", "application/json")
                .POST(HttpRequest.BodyPublishers.ofString(GSON.toJson(event)))
                .build();

            HTTP.sendAsync(request, HttpResponse.BodyHandlers.ofString())
                .thenAccept(response -> {
                    if (response.statusCode() >= 200 && response.statusCode() < 300) {
                        System.out.println("[SkyInvest] Sheets sync response: " + response.body());
                    } else {
                        System.err.println("[SkyInvest] Sheets sync failed: HTTP " + response.statusCode() + " " + response.body());
                    }
                })
                .exceptionally(error -> {
                    System.err.println("[SkyInvest] Sheets sync error: " + error.getMessage());
                    return null;
                });
        } catch (Exception e) {
            System.err.println("[SkyInvest] Could not send event to Sheets: " + e.getMessage());
        }
    }
}
