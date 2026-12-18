/**
 * The organization's base currency symbol (#284), loaded once per connection; undefined until it
 * has loaded or when it can't be read.
 */
import { useEffect, useState } from "react";
import { loadBaseCurrencySymbol } from "../../features/fetchxml/api/pptbClient";

export function useBaseCurrencySymbol(): string | undefined {
	const [symbol, setSymbol] = useState<string | undefined>(undefined);
	useEffect(() => {
		let current = true;
		void loadBaseCurrencySymbol().then((loaded) => {
			if (current) setSymbol(loaded);
		});
		return () => {
			current = false;
		};
	}, []);
	return symbol;
}
