/**
 * The organization's base currency symbol (#284), loaded once per connection when `enabled` (a
 * Money value is shown); undefined until then, or when it can't be read.
 */
import { useEffect, useState } from "react";
import { loadBaseCurrencySymbol } from "../../features/fetchxml/api/pptbClient";

export function useBaseCurrencySymbol(enabled = true): string | undefined {
	const [symbol, setSymbol] = useState<string | undefined>(undefined);
	useEffect(() => {
		if (!enabled) return;
		let current = true;
		void loadBaseCurrencySymbol().then((loaded) => {
			if (current) setSymbol(loaded);
		});
		return () => {
			current = false;
		};
	}, [enabled]);
	return symbol;
}
