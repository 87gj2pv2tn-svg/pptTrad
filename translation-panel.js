document.addEventListener("DOMContentLoaded", function () {
    const button = document.getElementById("translateBtn");
    const statusBox = document.getElementById("status");
    const langSelect = document.getElementById("language-select");

    button.addEventListener("click", async () => {
        statusBox.textContent = "Traduction en cours…";

        const targetLang = langSelect.value;

        await PowerPoint.run(async (context) => {

            const slide = context.presentation.getSelectedSlides().getItemAt(0);
            const shapes = slide.shapes;
            shapes.load("textFrame, name");

            await context.sync();

            let originalText = "";
            shapes.items.forEach(shape => {
                try {
                    if (shape.textFrame && shape.textFrame.text && shape.name !== "TRAD_PANEL") {
                        originalText += shape.textFrame.text + "\n";
                    }
                } catch (e) {}
            });

            const translatedText = await translateText(originalText, targetLang);

            const panelShape = shapes.getItem("TRAD_PANEL");
            panelShape.textFrame.text = translatedText;

            await context.sync();
        });

        statusBox.textContent = "Traduction terminée ✔";
    });
});

async function translateText(text, lang) {
    const response = await fetch("https://api-free.deepl.com/v2/translate", {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: `auth_key=VOTRE_CLE_DEEPL&text=${encodeURIComponent(text)}&target_lang=${lang}`
    });

    const data = await response.json();
    return data.translations[0].text;
}
