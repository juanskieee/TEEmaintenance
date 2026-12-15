(function () {
    "use strict";
    var toggles = document.querySelectorAll(".account-password-toggle");
    for (var i = 0; i < toggles.length; i++) {
        var button = toggles[i];
        var input = button.parentNode.querySelector("input");
        if (input) button.setAttribute("aria-controls", input.id);

        button.addEventListener("click", function () {
            var field = this.parentNode.querySelector("input");
            if (!field) return;
            var visible = field.type === "password";
            field.type = visible ? "text" : "password";
            this.setAttribute("aria-pressed", visible ? "true" : "false");
            var label = visible ? "Hide password" : "Show password";
            this.setAttribute("aria-label", label);
            this.title = label;
            var icon = this.querySelector(".glyphicon");
            if (icon) icon.className = "glyphicon " + (visible ? "glyphicon-eye-open" : "glyphicon-eye-close");
        });
    }
}());
