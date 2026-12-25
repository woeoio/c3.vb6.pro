#pragma once

#include <string>
#include <unordered_map>
#include <vector>

// Driver pre-scan table: class -> WithEvents field -> source class info.
// Needed when one class assigns another class's WithEvents field from outside
// (e.g. cHttpServer: `Set oCallback.Socket = New cTlsReMaster`), so the cgen
// Set visitor can wire that instance's event sink to the receiver class's
// `Field_Event` handlers (generated in the receiver class's own module).
struct WithEventsFieldInfo {
    std::string sourceClass;               // event source class name
    std::vector<std::string> sourceEvents;  // all Public Event names of source class
    std::vector<std::string> handledEvents; // subset that has a Field_Event handler
};

using ClassWithEventsFieldMap =
    std::unordered_map<std::string, std::unordered_map<std::string, WithEventsFieldInfo>>;